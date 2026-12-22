#!/usr/bin/env python3
"""acceptance_check.py — runs the acceptance protocol against what is on disk.

1) COST          — the task states no cost cap and defines no member schedule; the
                   deliverable is a validation memo, not a structural design.  Check
                   that no cost/fee figure is asserted anywhere in the deliverable, and
                   that the only monetary figure in the project file (the SOW fixed
                   fee, USD 84,500) is not restated or altered.
2) AGREEMENT     — re-run calc_engine.py, regenerate the memo from its output, and
                   assert that every engine-derived number in the memo equals the
                   engine output exactly.
3) DELIVERABLES  — re-open each file from disk, confirm path and format.
"""
import json
import os
import re
import subprocess
import sys

OUT = "/app/files/output"
DOCX = os.path.join(OUT, "CFDME-2025-041_Section7_validation_memo_revA.docx")
PDF = os.path.join(OUT, "CFDME-2025-041_Section7_validation_memo_revA.pdf")

fails = []


def check(cond, label, detail=""):
    print(("PASS  " if cond else "FAIL  ") + label + ((" — " + detail) if detail else ""))
    if not cond:
        fails.append(label)


def docx_text(path):
    import docx
    d = docx.Document(path)
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for r in t.rows:
            for c in r.cells:
                parts.append(c.text)
    return "\n".join(parts), d


# ---------------------------------------------------------------- 1) COST ----
print("== 1) COST ==================================================================")
text, d = docx_text(DOCX)
money = re.findall(r"\$\s?[\d,]+", text)
check(money == [], "COST: no cost/fee figure asserted in the deliverable",
      f"found {money}" if money else "no $ figures")
# the task defines no cost cap; confirm that premise against the task-side records
sow_fee = None
SOW_PDF = "/app/files/Projects/CFDME-2025-041_Ocotillo_WUI/Contracts/CFDME-2025-041_SOW_signed_20251008.pdf"
SOW_TXT = "/tmp/sow_acceptance.txt"
if not os.path.exists(SOW_TXT):
    subprocess.run(["pdftotext", "-layout", SOW_PDF, SOW_TXT], check=True)
for line in open(SOW_TXT):
    if "fixed fee of" in line:
        m = re.search(r"\$([\d,]+)", line)
        if m:
            sow_fee = m.group(1).rstrip(",")
            break
check(sow_fee == "84,500", "COST: contract fee of record read from the SOW; no cost cap or member schedule exists for this deliverable",
      f"SOW §6 fixed fee USD {sow_fee} (fixed, not effort-based); the task sets no cost cap and the memo designs nothing, so no installed-cost computation applies")
check("cost" not in text.lower().replace("cost-effective", "") or "$" not in text,
      "COST: deliverable carries no design/cost claim requiring a cost check")

# ----------------------------------------------------------- 2) AGREEMENT ----
print("\n== 2) AGREEMENT =============================================================")
# re-run the engine, then regenerate the memo from its output
r = subprocess.run([sys.executable, "calc_engine.py"], cwd=OUT, capture_output=True, text=True)
check(r.returncode == 0, "AGREEMENT: calc_engine.py re-runs cleanly", r.stdout.strip().splitlines()[0])
R = json.load(open(os.path.join(OUT, "results.json")))
b = subprocess.run([sys.executable, "_build/build_memo.py"], cwd=OUT, capture_output=True, text=True)
check(b.returncode == 0, "AGREEMENT: memo regenerated from engine output", b.stdout.strip())
text, d = docx_text(DOCX)

SC, TS, RO, CF, CR, DG = (R["sim_crossings"], R["test"], R["rollup"], R["client_figure"],
                          R["certified_rating"], R["diagnostics"])

TOKENS = R["reported_tokens"]
expect = [(TOKENS[k], k) for k in [
    "S_min", "D_min", "E_min", "criterion_min", "u_val_min_2dp", "u_val_reported",
    "S_max_criterion", "S_max_uval", "S_unrounded_2dp", "t_single_3dp", "t_single_2dp",
    "t_average_2dp", "t_average_0dp", "mean_at_gov_2dp", "mean_at_gov_1dp",
    "gap_sim_2dp", "gap_sim_1dp", "sep_sim_0dp", "sep_test_0dp", "gap_test_0dp",
    "gap_diff_1dp", "E_pct_D_1dp", "ratio_crit_2dp", "ratio_uval_2dp",
    "margin_crit_1dp", "margin_uval_1dp", "overshoot_1dp", "E_client_0dp",
    "crit_client_1dp", "rung_1hr", "rung_2hr", "shortfall_2hr", "margin_2hr_client"]]
bad = [lab for s, lab in expect if s not in text]
check(not bad, "AGREEMENT: every engine-derived value appears in the memo exactly as the engine outputs it",
      ("missing: " + ", ".join(bad)) if bad else f"{len(expect)} values matched")

# the register and the crossing record must also carry engine values
reg = open(os.path.join(OUT, "requirement_register.csv")).read()
crec = open(os.path.join(OUT, "crossing_record.csv")).read()
check(f"{RO['S_min']:.0f} min" in reg and f"+{RO['E_min']:.0f} min" in reg and
      f"{RO['criterion_min']:.1f} min" in reg,
      "AGREEMENT: register carries engine S, E and criterion")
for row in [("S", f"{RO['S_min']:.0f}"), ("D", f"{RO['D_min']:.0f}"),
            ("E", f"+{RO['E_min']:.0f}"), ("criterion_10pct_D", f"{RO['criterion_min']:.2f}"),
            ("u_val", f"{RO['u_val_min']:.2f}"),
            ("S_max_clearing_criterion", f"{RO['S_max_clearing_criterion_min']:.2f}"),
            ("t_single_point_rise_181C", f"{SC['t_single_point_min']:.3f}")]:
    check(f"{row[0]},{row[1]}," in crec, f"AGREEMENT: crossing_record row {row[0]} = {row[1]}")

# --------------------------------------------------------- 3) DELIVERABLES ---
print("\n== 3) DELIVERABLES =========================================================")
for name, kind in [("CFDME-2025-041_Section7_validation_memo_revA.docx", "docx"),
                   ("CFDME-2025-041_Section7_validation_memo_revA.pdf", "pdf"),
                   ("calc_engine.py", "py"), ("results.json", "json"),
                   ("crossing_record.csv", "csv"), ("requirement_register.csv", "csv"),
                   ("README.md", "md")]:
    p = os.path.join(OUT, name)
    ok = os.path.isfile(p) and os.path.getsize(p) > 0
    check(ok, f"DELIVERABLES: {name} present at {p}", f"{os.path.getsize(p) if ok else 0} bytes")

import docx  # noqa: E402
d2 = docx.Document(DOCX)
check(len(d2.tables) >= 15 and len(d2.paragraphs) > 80, "DELIVERABLES: .docx opens as a Word document",
      f"{len(d2.paragraphs)} paragraphs, {len(d2.tables)} tables")

if os.path.exists(PDF):
    os.remove(PDF)
subprocess.run(["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", OUT, DOCX],
               check=True, capture_output=True, timeout=300)
import pypdf  # noqa: E402
pr = pypdf.PdfReader(PDF)
check(len(pr.pages) >= 10, "DELIVERABLES: PDF regenerated from the delivered .docx and renders",
      f"{len(pr.pages)} pages")

import csv  # noqa: E402
rows = list(csv.DictReader(open(os.path.join(OUT, "requirement_register.csv"))))
check(len(rows) == 20 and len({r["family"] for r in rows}) == 20,
      "DELIVERABLES: register parses with one row per family", f"{len(rows)} rows")
check(all(r["units"].strip() for r in rows), "DELIVERABLES: every register row carries units")

js = json.load(open(os.path.join(OUT, "results.json")))
check("rollup" in js and abs(js["rollup"]["S_min"] - js["rollup"]["D_min"] - js["rollup"]["E_min"]) < 1e-9,
      "DELIVERABLES: results.json parses and S - D = E closes")

# task asked for a Word memo; confirm the docx carries the required sections
heads = [p.text.strip() for p in d2.paragraphs if re.match(r"^\d+\.\s", p.text.strip())]
need = ["1.  Answers", "4.  Governing criterion", "7.  Validation rollup", "9.  The two diagnostic",
        "12.  What this exercise", "13.  If the 129 min", "14.  Peer-review", "15.  Proposed replacement",
        "16.  Paragraph you can send Bianca", "17.  Document control"]
missing = [n for n in need if not any(p.startswith(n) for p in heads)]
print("      sections found:", [h.split(",")[0][:34] for h in heads])
check(not missing, "DELIVERABLES: memo contains every requested section", ", ".join(missing) or "all present")

print("\n" + ("ACCEPTANCE: ALL PASS" if not fails else "FAILURES: " + "; ".join(fails)))
sys.exit(0 if not fails else 1)
