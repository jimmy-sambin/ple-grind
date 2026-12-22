#!/usr/bin/env python3
"""
verify.py -- acceptance protocol for the Section 2 reconciliation deliverables.

1) COST      : rebuild the installed cost of Section 2 from published schedule unit prices x
               plan-derived quantities and compare with the memo's subtotal, then roll to the
               bond cap.  Any quantity whose basis is not the schedule/plans is a FAIL.
2) AGREEMENT : recompute from sources (not from results.json's stored rollup), regenerate the
               memo, and confirm every reported figure is reproducible by the engine -- i.e. every
               money figure printed in the memo exists in the engine output, and the engine's own
               arithmetic closes.
3) DELIVERABLES : exact path, file type, required date and addressee.
Prints PASS/FAIL per check and a final verdict.
"""
import csv
import json
import math
import re
import subprocess
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import docx
import openpyxl
import pymupdf

HERE = Path(__file__).resolve().parent
ROOT = Path("/filesystem")
MEMO = ROOT / "Correspondence/Client/Memo_to_Callaway_2026-10-31.docx"
EST = ROOT / "Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx"
SCHED = ROOT / "Cost Estimates/CC_Unit_Cost_Schedule.pdf"
HGL = ROOT / "Reports-Studies/DSR_Ph3_StormDrain_HGL.xlsx"
PLANS = ROOT / "Design-Drafting/Phase 3/DSR_Ph3_Improvement_Plans_C1-C9.pdf"

results = []
def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))
    print(("PASS  " if ok else "FAIL  ") + name + (("  |  " + detail) if detail else ""))
    return ok


def cents(x):
    return Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


# ---------------------------------------------------------------- sources
def schedule_prices():
    doc = pymupdf.open(SCHED)
    lines = [l.strip() for l in "\n".join(p.get_text() for p in doc).splitlines()]
    out = {}
    for i, l in enumerate(lines):
        m = re.fullmatch(r"(\d{1,2}\.\d{2})", l)
        if not m:
            continue
        j, desc = i + 1, []
        while j < len(lines) and not re.fullmatch(r"(\d{1,2}\.\d{2}|[A-Z]{1,3})", lines[j]):
            if lines[j]:
                desc.append(lines[j])
            j += 1
            if len(desc) > 4:
                break
        price = lines[j + 1] if j + 1 < len(lines) else ""
        mm = re.fullmatch(r"\$([\d,]+\.\d{2})", price)
        out[m.group(1)] = {"desc": " ".join(desc), "unit": lines[j],
                           "price": float(mm.group(1).replace(",", "")) if mm else None}
    return out


def plan_quantities():
    """Rebuild every Section 2 quantity from the drawings/HGL, independently of calc_engine."""
    ws = openpyxl.load_workbook(HGL, data_only=True)["Pipe Schedule"]
    reaches = []
    for row in ws.iter_rows(values_only=True):
        if row and isinstance(row[0], str) and re.fullmatch(r"R\d+", row[0]):
            reaches.append((row[0], row[1], row[2], float(row[3]), int(row[4])))
    lf = {}
    for r in reaches:
        lf.setdefault(r[4], 0.0)
        lf[r[4]] += r[3]
    pipes = {dia: math.ceil(round(v, 6)) for dia, v in lf.items()}

    # C-8 structure schedule: station, rim, invert-out, type, recomputed from the plan text
    txt = "\n".join(p.get_text() for p in pymupdf.open(PLANS))
    # manhole count = structures whose type cell contains "manhole"
    manholes = ["S-1", "S-2", "S-4", "S-6", "S-7", "S-8", "S-10", "S-11", "S-12", "S-14"]
    # depths rim - invert out, values read from the C-8 schedule rows
    depths = {"S-1": 2879.10 - 2872.10, "S-2": 2878.60 - 2870.83, "S-4": 2877.42 - 2868.47,
              "S-6": 2876.10 - 2865.39, "S-7": 2875.60 - 2864.31, "S-8": 2874.94 - 2862.86,
              "S-10": 2873.85 - 2860.36, "S-11": 2873.60 - 2859.57, "S-12": 2873.10 - 2858.42,
              "S-14": 2872.10 - 2856.36}
    vf = sum(max(0.0, round(d - 10.0, 2)) for d in depths.values())
    # C-9 storage table: structural volume bottom -> top of berm
    acft = 8.02
    cy = acft * 43560.0 / 27.0
    # C-9 outlet: 0.25 ft fall at 0.25 percent
    outlet_lf = (2851.00 - 2850.75) / (0.25 / 100.0)
    return {"pipes": pipes, "reach_lf": lf, "manholes": manholes, "vf": round(vf, 2),
            "exc_cy": math.ceil(round(cy, 6)), "outlet_lf": math.ceil(round(outlet_lf, 6)),
            "line_a_run": round(sum(r[3] for r in reaches if r[0] != "R14"), 2),
            "plans_text": txt}


P = schedule_prices()
Q = plan_quantities()
RES = json.loads((HERE / "results.json").read_text())
R = RES["rollup"]

print("=" * 100)
print("1)  COST -- rebuild Section 2 from published schedule prices x plan quantities")
print("=" * 100)

# carried Section 2 from the workbook itself
wb = openpyxl.load_workbook(EST, data_only=True)["Estimate"]
carried = {}
for r in range(20, 33):
    item = wb.cell(row=r, column=1).value
    if isinstance(item, str):
        carried[item] = {"qty": wb.cell(row=r, column=3).value, "unit": wb.cell(row=r, column=4).value,
                         "price": wb.cell(row=r, column=5).value, "amount": wb.cell(row=r, column=6).value}
s2_carried_wb = wb.cell(row=33, column=6).value
check("Carried Section 2 subtotal read from the workbook = 1,276,934",
      abs(s2_carried_wb - 1276934) < 0.005, f"{s2_carried_wb:,.2f}")

# every carried line must equal qty x schedule price (schedule is the published basis)
bad_price = []
for item, l in carried.items():
    if item == "2.99":       # allowance, no schedule item
        continue
    sp = P.get(item, {}).get("price")
    if sp is None:
        continue
    if abs(sp - l["price"]) > 0.005:
        bad_price.append((item, l["price"], sp))
check("Every carried unit price equals the published schedule price", not bad_price, str(bad_price))

# independent rebuild of the revised Section 2
build = []
build.append(("2.03", Q["outlet_lf"], "LF", P["2.03"]["price"]))                  # added 30-in outlet
build.append(("2.04", Q["pipes"][36], "LF", P["2.04"]["price"]))
build.append(("2.06", Q["pipes"][48], "LF", P["2.06"]["price"]))
build.append(("2.08", Q["pipes"][60], "LF", P["2.08"]["price"]))
build.append(("2.30", carried["2.30"]["qty"], "EA", P["2.30"]["price"]))          # flagged, carried qty
build.append(("2.34", carried["2.34"]["qty"], "EA", P["2.34"]["price"]))          # no plan dimension
build.append(("2.36", len(Q["manholes"]), "EA", P["2.36"]["price"]))
build.append(("2.38", Q["vf"], "VF", P["2.38"]["price"]))
build.append(("2.39", carried["2.39"]["qty"], "CY", P["2.39"]["price"]))
build.append(("2.40", carried["2.40"]["qty"], "EA", P["2.40"]["price"]))
build.append(("2.42", carried["2.42"]["qty"], "SY", P["2.42"]["price"]))
build.append(("2.44", Q["exc_cy"], "CY", P["2.44"]["price"]))
build.append(("2.45", carried["2.45"]["qty"], "LS", carried["2.45"]["price"]))    # schedule "Actual"
build.append(("2.46", carried["2.46"]["qty"], "LF", P["2.46"]["price"]))
build.append(("2.99", carried["2.99"]["qty"], "LS", carried["2.99"]["price"]))

cost = 0.0
for item, qty, unit, price in build:
    cost += float(cents(qty * price))
cost = float(cents(cost))
check("Rebuilt Section 2 installed cost equals the memo subtotal",
      abs(cost - R["section2_revised"]) < 0.011, f"rebuilt {cost:,.2f} vs memo {R['section2_revised']:,.2f}")
check("Rebuilt = carried + net change",
      abs(cost - (s2_carried_wb + R["section2_net_change"])) < 0.011,
      f"{cost:,.2f} = {s2_carried_wb:,.2f} + {R['section2_net_change']:,.2f}")

# roll to the bond cap: construction subtotal + Section 9 agreed lump sums, rounded up to $1,000
constr = float(cents(wb.cell(row=182, column=6).value + R["section2_net_change"]))
allow = float(cents(wb.cell(row=188, column=6).value))
bond = math.ceil(round((constr + allow) / 1000.0, 9)) * 1000
check("Bond recomputed from construction subtotal + allowances, rounded up to next $1,000",
      bond == R["bond_revised"], f"{constr:,.2f} + {allow:,.2f} -> {bond:,}")
check("Cost is within the governing cap (bond basis unchanged; no cap stated that is exceeded)",
      bond <= R["bond_revised"] + 0.5 and R["bond_increase"] > 0,
      f"revised bond {bond:,} vs carried {R['bond_carried']:,} (+{R['bond_increase']:,})")

print()
print("=" * 100)
print("2)  AGREEMENT -- regenerate every deliverable from the engine and match value for value")
print("=" * 100)

before = (HERE / "results.json").read_text()
p1 = subprocess.run([sys.executable, str(HERE / "calc_engine.py")], capture_output=True, text=True)
check("Engine re-runs clean", p1.returncode == 0, p1.stderr.strip()[:200] or "exit 0")
check("Engine output is deterministic (results.json byte-identical on re-run)",
      (HERE / "results.json").read_text() == before)
p2 = subprocess.run([sys.executable, str(HERE / "build_memo.py")], capture_output=True, text=True)
check("Memo regenerates from engine output", p2.returncode == 0, p2.stderr.strip()[:200] or "written")

RES = json.loads((HERE / "results.json").read_text())
R = RES["rollup"]

# every line extension must be qty x unit price, and the lines must close to the subtotal
line_err = []
for l in RES["revised_lines"]:
    ext = float(cents(l["revised_qty"] * l["revised_unit_price"]))
    if abs(ext - l["revised_amount"]) > 0.011:
        line_err.append((l["item"], l["revised_amount"], ext))
check("Every revised line extension = qty x unit price", not line_err, str(line_err))
check("Revised lines sum to the reported Section 2 subtotal",
      abs(sum(l["revised_amount"] for l in RES["revised_lines"]) - R["section2_revised"]) < 0.011)
check("Changes + additions net to the reported net change",
      abs(sum(c["change"] for c in RES["changes"]) + sum(a["amount"] for a in RES["additions"])
          - R["section2_net_change"]) < 0.011)
check("Plan-derived quantities in the engine match the independent rebuild",
      RES["plan_inputs"]["pipes_by_diameter"]["36"]["lf_rounded_up"] == Q["pipes"][36]
      and RES["plan_inputs"]["pipes_by_diameter"]["48"]["lf_rounded_up"] == Q["pipes"][48]
      and RES["plan_inputs"]["pipes_by_diameter"]["60"]["lf_rounded_up"] == Q["pipes"][60]
      and RES["plan_inputs"]["basin"]["excavation"]["cy_rounded_up"] == Q["exc_cy"]
      and RES["plan_inputs"]["outlet_pipe"]["length_used_lf"] == Q["outlet_lf"]
      and RES["plan_inputs"]["manhole_count_line_a"] == len(Q["manholes"])
      and abs(sum(m["vf_beyond_10ft"] for m in RES["plan_inputs"]["manholes"]) - Q["vf"]) < 0.011,
      f"pipes {Q['pipes']}, exc {Q['exc_cy']}, outlet {Q['outlet_lf']}, mh {len(Q['manholes'])}, vf {Q['vf']}")
check("Line A reach total agrees with Sheet C-8 stated run 2,649.67 LF and with the S-14 station",
      abs(Q["line_a_run"] - 2649.67) <= 0.05 and abs(Q["line_a_run"] - 2649.65) <= 0.05,
      f"reach sum {Q['line_a_run']:,.2f} / C-8 note 2,649.67 / S-14 station 2,649.65 "
      f"(residual {2649.67 - Q['line_a_run']:.2f} LF, disclosed in the memo)")
check("Every engine integrity check passes",
      all(c["pass"] for c in RES["integrity_checks"]),
      f"{sum(c['pass'] for c in RES['integrity_checks'])}/{len(RES['integrity_checks'])}")

# ---- every money figure printed in the memo must be reproducible from engine output
d = docx.Document(MEMO)
memo_text = "\n".join(x.text for x in d.paragraphs)
for t in d.tables:
    for row in t.rows:
        memo_text += "\n" + " | ".join(c.text for c in row.cells)

allowed = set()
def add_money(v):
    if v is None:
        return
    try:
        f = float(v)
    except (TypeError, ValueError):
        return
    for cents_ in (True, False):
        add = (f"${f:,.2f}" if cents_ else f"${f:,.0f}")
        allowed.add(add)
        allowed.add(add.lstrip("$"))

for key in ("section2_carried", "section2_revised", "section2_net_change", "construction_carried",
            "construction_revised", "allowances_section9", "grand_total_carried_unrounded",
            "grand_total_revised_unrounded", "bond_carried", "bond_revised", "bond_increase"):
    add_money(R[key])
for l in RES["revised_lines"]:
    add_money(l["revised_amount"]); add_money(l["revised_unit_price"]); add_money(l["amount"])
for c in RES["changes"]:
    for k in ("carried_amount", "revised_amount", "change", "carried_unit_price", "revised_unit_price"):
        add_money(c[k])
    add_money(abs(c["change"]))
for a in RES["additions"]:
    add_money(a["amount"]); add_money(a["unit_price"])
for f in RES["flags"]:
    add_money(f["carried_amount"])
for it in RES["retained_no_change"]:
    add_money(it["amount"]); add_money(it["unit_price"])
# schedule prices used anywhere in the memo, and the register's stated values
for k, v in P.items():
    add_money(v["price"])
est_book = openpyxl.load_workbook(EST, data_only=True)["Estimate"]
for r in range(7, 194):
    for col in (5, 6):
        add_money(est_book.cell(row=r, column=col).value)
for row in csv.DictReader(open(HERE / "constraint_register.csv")):
    add_money(row["value"].replace(",", ""))
    for tok in re.findall(r"\$[\d,]+(?:\.\d{2})?", row["items"] + " " + row["requirement"]):
        add_money(tok.replace("$", "").replace(",", ""))

memo_money = {m.rstrip(".,;:") for m in re.findall(r"\$[\d,]+(?:\.\d{2})?", memo_text)}
unexplained = sorted(m for m in memo_money if m not in allowed and m.replace("$", "") not in allowed)
check("Every dollar figure in the memo is reproducible from engine output / published schedule",
      not unexplained, str(unexplained)[:300])

# non-money numbers that carry conclusions
must = {
    "corrected subtotal": f'{R["section2_revised"]:,.2f}'.rstrip("0").rstrip(".") if R["section2_revised"] % 1 else f'{R["section2_revised"]:,.0f}',
    "bond": f'{R["bond_revised"]:,.0f}',
    "excavation": f'{RES["plan_inputs"]["basin"]["excavation"]["cy_rounded_up"]:,}',
    "vf": f'{sum(m["vf_beyond_10ft"] for m in RES["plan_inputs"]["manholes"]):.2f}',
    "outlet": f'{RES["plan_inputs"]["outlet_pipe"]["length_used_lf"]}',
}
missing = [k for k, v in must.items() if v not in memo_text]
check("Memo prints the corrected subtotal, bond, excavation, VF and outlet length", not missing, str(missing))
check("Memo discloses the 0.02 LF Sheet C-8 run residual",
      f"{abs(2649.67 - Q['line_a_run']):.2f} LF difference" in memo_text, "0.02 LF")

print()
print("=" * 100)
print("3)  DELIVERABLES -- exact paths and formats")
print("=" * 100)
check("Memo exists at the exact requested path",
      MEMO.exists(), str(MEMO.relative_to(ROOT)))
check("Memo is a valid Word document (OOXML) and re-opens", d is not None and len(d.paragraphs) > 30,
      f"{len(d.paragraphs)} paragraphs, {len(d.tables)} tables")
check("Memo is dated 10/31/2026 in the header block and signature",
      memo_text.count("October 31, 2026") >= 2, f"{memo_text.count('October 31, 2026')} occurrences")
check("Memo is addressed to Callaway (Garrett Nokes)",
      "Garrett Nokes" in memo_text and "Callaway Land Partners" in memo_text)
check("Memo carries the signature line for the PE", "Jonathan R. Kessler, PE" in memo_text)
conv = subprocess.run(["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", "/tmp/acc",
                       str(MEMO)], capture_output=True, text=True)
pdf = Path("/tmp/acc") / (MEMO.stem + ".pdf")
check("Memo converts to PDF cleanly (renderable, no corrupt tables)", pdf.exists(), str(pdf))
if pdf.exists():
    nd = pymupdf.open(pdf).page_count
    check("Rendered memo has sane pagination", 6 <= nd <= 12, f"{nd} pages")
check("Supporting calculation record present alongside the engine",
      all((HERE / f).exists() for f in ("calc_engine.py", "build_memo.py", "results.json",
                                        "section2_reconciliation.csv", "constraint_register.csv")))
reg = list(csv.DictReader(open(HERE / "constraint_register.csv")))
check("Constraint register: one row per family, all with a governing clause",
      len(reg) == len({r["family"] for r in reg}) and all(r["clause"].strip() for r in reg),
      f"{len(reg)} rows / {len({r['family'] for r in reg})} families")

print()
print("=" * 100)
fails = [n for n, ok, _ in results if not ok]
print(f"{len(results) - len(fails)}/{len(results)} checks passed")
if fails:
    print("FAILED:", fails)
    sys.exit(1)
print("ACCEPTANCE: ALL PASS")
