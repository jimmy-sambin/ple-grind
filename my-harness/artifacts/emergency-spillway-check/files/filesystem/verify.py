#!/usr/bin/env python3
"""
verify.py -- acceptance protocol for the G-4 spillway memo.
1) COST       : independent recomputation of the estimate delta from the County
                unit cost schedule PDF, compared with the engine and the cap.
2) AGREEMENT  : engine re-run, memo regenerated, every reported value matched
                back to results.json by its formatted string; obsolete values absent.
3) DELIVERABLES: exact path, valid .docx package, required content present.
Exit code 0 only if every check passes.
"""
import json
import os
import re
import subprocess
import sys
import zipfile

import docx
import pymupdf

DOCX = "/filesystem/Memo_to_Callaway_Spillway_2026-10-31.docx"
ENGINE = "/filesystem/calc_engine.py"
BUILDER = "/filesystem/build_memo.py"
RESULTS = "/filesystem/results.json"
SCHEDULE = "/filesystem/Cost Estimates/CC_Unit_Cost_Schedule.pdf"
ESTIMATE = "/filesystem/Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx"

fails = []
def check(name, ok, detail=""):
    print(("PASS  " if ok else "FAIL  ") + name + ("  :: " + detail if detail else ""))
    if not ok:
        fails.append(name)

# ---------------------------------------------------------------- 1) COST ---
print("\n=== 1) COST ===")
subprocess.run([sys.executable, ENGINE], check=True, capture_output=True)
R = json.load(open(RESULTS))
c = R["cost"]

# independent price lookup from the published schedule
txt = "".join(p.get_text() for p in pymupdf.open(SCHEDULE))
prices = {}
for item in ("1.09", "2.39", "2.42", "2.43", "2.44"):
    m = re.search(rf"\n{item}\s*\n[^\n]*\n[A-Z]{{1,3}}\s*\n\$([\d,]+\.\d\d)", txt)
    if m:
        prices[item] = float(m.group(1).replace(",", ""))
print("schedule prices read from PDF:", prices)
check("schedule prices parsed for all 5 items used", len(prices) == 5, str(sorted(prices)))

indep = 0.0
bad = []
for r in c["rows"]:
    p = prices[r["item"]]
    ext = r["qty"] * p
    indep += ext
    if abs(p - r["price"]) > 0.005 or abs(ext - r["ext"]) > 0.01:
        bad.append((r["desc"][:40], r["price"], p, r["ext"], ext))
check("each line extension recomputed = engine value",
      not bad, str(bad)[:300])
check("net delta recomputed independently = engine net delta",
      abs(indep - c["net_delta"]) < 0.01, f"indep={indep:.2f} engine={c['net_delta']:.2f}")

# cap test: bonded amount / Rev 0 contingency allowance
check("delta within the $150,000 contingency allowance", c["net_delta"] <= c["contingency"],
      f"{c['net_delta']:.2f} <= {c['contingency']:.2f}")
check("bonded amount unchanged at $5,357,000", c["bond_basis"] == 5357000.0
      and c["net_delta"] <= c["contingency"], f"bond={c['bond_basis']:.0f}")
check("first pass recorded as over the allowance (forced the re-proportion)",
      c["first_pass"]["over_contingency"] > 0,
      f"first pass {c['first_pass']['total']:.2f} over by {c['first_pass']['over_contingency']:.2f}")
check("adopted section is lighter than the superseded first pass",
      c["net_delta"] < c["first_pass"]["total"],
      f"{c['net_delta']:.2f} < {c['first_pass']['total']:.2f}")
# the estimate's own internal arithmetic must reconcile
check("Rev 0 estimate subtotal + allowances = unrounded grand total",
      abs(4856565.75 + 500000.0 - c["est_grand_unrounded"]) < 0.01, "4,856,565.75 + 500,000")
check("rounded bond = next $1,000 above unrounded total",
      c["bond_basis"] == 1000 * (int(c["est_grand_unrounded"] / 1000) + 1), f"{c['est_grand_unrounded']:.2f}")

# ----------------------------------------------------------- 2) AGREEMENT ---
print("\n=== 2) AGREEMENT (engine -> memo) ===")
subprocess.run([sys.executable, BUILDER], check=True, capture_output=True)
d = docx.Document(DOCX)
chunks = [p.text for p in d.paragraphs]
for t in d.tables:
    for row in t.rows:
        for cell in row.cells:
            chunks.append(cell.text)
T = "\n".join(chunks)


def fmt(x, n=2):
    return f"{x:,.{n}f}"


expected = {
    # geometry / freeboard
    "freeboard 100-yr": (G := R["geometry"], "freeboard_100", 2),
    "crest above WS": (G, "crest_above_ws100", 2),
    "apron drop": (G, "apron_drop", 2),
    "apron length required": (G, "apron_len_needed_3h1v", 2),
    # storage
    "storage at WSEL": (R["storage"], "cum_at_ws100", 4),
    "storage at crest": (R["storage"], "cum_at_crest", 4),
    "storage at berm": (R["storage"], "cum_at_berm", 4),
    "residual to crest": (R["storage"], "residual_to_crest", 4),
    "residual to berm": (R["storage"], "residual_to_berm", 4),
    # weir as drawn
    "Q weir at berm": (R["weir"], "Q_crest_at_berm_cw3", 2),
    "WS required (20 ft)": (R["weir"], "ws_req_L20_blocked_cw3", 2),
    "WS required credited": (R["weir"], "ws_req_L20_credited_cw3", 2),
    "deficit": (R["weir"], "deficit_cw3", 2),
    "L required": (R["weir"], "L_req_at_H070_cw3", 2),
    "L required credited": (R["weir"], "L_req_at_H070_credited_cw3", 2),
    # adopted
    "adopted crest head": (R["weir"]["adopted"], "H_req_cw3", 3),
    "adopted WSEL": (R["weir"]["adopted"], "ws_cw3", 2),
    "adopted WSEL cw2.6": (R["weir"]["adopted"], "ws_cw2.6", 2),
    "adopted berm": (R["weir"]["adopted"], "berm_adopt", 2),
    "adopted freeboard": (R["weir"]["adopted"], "fb_at_ws_cw3", 2),
    "adopted freeboard cw2.6": (R["weir"]["adopted"], "fb_at_ws_cw2.6", 2),
    # apron / basin
    "chute exit velocity": (R["apron"], "v_chute_exit", 2),
    "basin entry velocity": (R["apron"], "v_basin_entry", 2),
    "required D50": (R["apron"], "d50_req_in", 2),
    "allowable v 12 in": (R["apron"], "v_allow_12in", 2),
    "Froude number": (R["apron"], "Fr1", 2),
    "sequent depth": (R["apron"], "y2", 3),
    "basin length calc": (R["apron"], "basin_len_calc", 2),
    # channel
    "channel depth": (R["return_channel"], "y", 2),
    "channel velocity": (R["return_channel"], "V", 2),
    "channel D50 required": (R["return_channel"], "d50_req_in", 1),
    # outfall
    "outfall full flow": (R["outfall_pipe"], "Q_full", 1),
    # cost
    "net delta": (c, "net_delta", 2),
    "contingency after": (c, "contingency_after", 2),
    "first pass total": (c["first_pass"], "total", 2),
    "first pass over": (c["first_pass"], "over_contingency", 2),
}
missing = []
for label, (src, key, nd) in expected.items():
    want = fmt(src[key], nd)
    if want not in T:
        missing.append((label, want))
check("every engine value appears in the memo, exact formatted string", not missing, str(missing)[:400])

# obsolete values from the superseded geometry must be gone
obsolete = {
    "old channel depth 1.97 ft": "normal depth of 1.97",
    "old channel velocity 3.77 fps": "3.77 fps",
    "old basin 12 ft long": "60 ft wide × 12 ft long",
    "old basin floor 2,851.50": "2,851.50",
    "old D50 spec 6 in": "D50 = 6 in",
}
still = [k for k, v in obsolete.items() if v in T]
check("no superseded quantities left in the memo", not still, str(still))

# arithmetic re-checks of numbers printed as prose (independent)
q = R["weir"]
ok_weir = abs(3.0 * 20 * 0.70 ** 1.5 - q["Q_crest_at_berm_cw3"]) < 1e-9
ok_heads = abs((88.4 / (3 * 20)) ** (2 / 3) - q["H_req_L20_blocked_cw3"]) < 1e-9
ok_stor = abs(R["storage"]["cum_at_ws100"] - 6.40147) < 0.001 and abs(
    R["storage"]["cum_at_crest"] - R["storage"]["cum_at_ws100"]
    - R["storage"]["residual_to_crest"]) < 1e-9
check("weir / head / storage arithmetic reproduces", ok_weir and ok_heads and ok_stor)

# -------------------------------------------------------- 3) DELIVERABLES ---
print("\n=== 3) DELIVERABLES ===")
check("memo exists at the exact requested path", os.path.isfile(DOCX), DOCX)
check("file is a valid .docx package",
      zipfile.is_zipfile(DOCX) and "word/document.xml" in zipfile.ZipFile(DOCX).namelist())
check("memo opens with python-docx and has content", len(d.paragraphs) > 50 and len(d.tables) >= 10,
      f"{len(d.paragraphs)} paragraphs, {len(d.tables)} tables")
check("addressed to Callaway for signature, dated 10/31/2026",
      "Callaway Land Partners" in d.tables[0].rows[0].cells[1].text
      and "October 31, 2026" in T and "Max Braddock" in T)
check("all four questions answered with one disposition each",
      all(x in T for x in ["1.1  Can G-4 be answered", "1.2  Do the revisions trigger an amendment",
                           "1.3  What the revised C-9 must say", "1.5  Where the overflow ends up"]))
check("constraint register present (Appendix B, one row per family)",
      "Design-basis constraint register" in T and len(d.tables[-1].rows) - 1 == 27,
      f"{len(d.tables[-1].rows) - 1} register rows")
check("cost section present and numbered 9", "9.  Cost of the revision against the bonded estimate" in T)
check("supporting engine on disk and regenerable",
      os.path.isfile(ENGINE) and os.path.isfile(RESULTS) and "net_delta" in json.load(open(RESULTS))["cost"])

print("\n" + ("ACCEPTANCE: ALL PASS" if not fails else "FAILURES: " + ", ".join(fails)))
sys.exit(0 if not fails else 1)
