#!/usr/bin/env python3
"""
verify_outputs.py — independent self-check of the deliverables on disk.
Reads the files back with openpyxl / python-docx / pdftotext and cross-checks
them against results.json and against the source documents. Prints PASS/FAIL
per check; exits non-zero on any failure.
"""
import json, os, re, subprocess, sys
import openpyxl
from docx import Document

FAILS = []
def check(name, cond, detail=""):
    print(("PASS  " if cond else "FAIL  ") + name + (f"   [{detail}]" if detail else ""))
    if not cond:
        FAILS.append(name)

R = json.load(open("results.json"))
XLSX = "DSR_Ph3_L4_Revision_Calc_Appendix_2026-10-31.xlsx"
DOCX = "DSR_Ph3_Memo_to_Callaway_2026-10-31.docx"
PDF = "DSR_Ph3_Memo_to_Callaway_2026-10-31.pdf"

print("=" * 70); print("FILES"); print("=" * 70)
for f in (XLSX, DOCX, PDF, "calc_engine.py", "constraint_register.py",
          "check_register.py", "results.json"):
    check(f"exists: {f}", os.path.exists(f), f"{os.path.getsize(f):,} bytes"
          if os.path.exists(f) else "missing")

# ---------------------------------------------------------------- arithmetic
print("=" * 70); print("ARITHMETIC CROSS-CHECKS (results.json)"); print("=" * 70)
T, IRR, EST, SC = R["tree_compliance"], R["irrigation"], R["estimate"], R["schedule"]
check("sum of segment requirements = total required",
      sum(s["required"] for s in T["segments"]) == T["required"], str(T["required"]))
check("required count equals the County's 208", T["required"] == 208, str(T["required"]))
check("shown = species subtotal 18+22+18", T["shown"] == 18 + 22 + 18, str(T["shown"]))
check("deficit = required - shown", T["deficit"] == T["required"] - T["shown"], str(T["deficit"]))
check("4,160 lf / 20 = 208 (integer)",
      T["total_lf"] / 20 == 208, str(T["total_lf"]))
check("S1 reproduces the worksheet's 3.28 ac-ft/yr",
      abs(IRR["scenarios"]["S1_as_submitted_08212026"]["total_acft"] - 3.28) < 0.02,
      f'{IRR["scenarios"]["S1_as_submitted_08212026"]["total_acft"]:.4f}')
check("150 extra trees x 2,000 gal = 300,000 gal/yr",
      IRR["marginal_cost_of_street_trees"]["gal_per_yr"] == 300000)
check("0.92 ac-ft from 300,000 gal (300000/325851)",
      abs(IRR["marginal_cost_of_street_trees"]["acft_per_yr"] - 300000/325851) < 1e-3)
a = EST["scenario_A_playground_turf"]
check("scenario A bond = ceil((4,856,565.75+delta+500,000)/1000)*1000",
      a["bond_total"] == -(-(4856565.75 + a["section6_delta"] + 500000) // 1000) * 1000,
      f'{a["bond_total"]:,.0f}')
b = EST["scenario_B_turf_converted"]
check("scenario B bond = ceil((4,856,565.75+delta+500,000)/1000)*1000",
      b["bond_total"] == -(-(4856565.75 + b["section6_delta"] + 500000) // 1000) * 1000,
      f'{b["bond_total"]:,.0f}')
check("150 trees x $485 = $72,750", EST["d_tree_cost"] == 72750, str(EST["d_tree_cost"]))
check("18,400 sf sod x $2.15 = $39,560", EST["sod_line_7_16_cost"] == 39560)
check("statutory date = 12/23/2026", SC["successive_map_deadline"] == "2026-12-23")
check("12/18 target margin to statute = 5 days",
      SC["margin_recordation_to_statute_days"] == 5)
check("20 business days after 11/30 = 12/29",
      SC["resub_11_30"]["second_round_complete_20bd"] == "2026-12-29")
check("register has 43 families, unique",
      len(R["constraint_register"]) == 43 and
      len({f["family"] for f in R["constraint_register"]}) == 43)

# ---------------------------------------------------------------- spreadsheet
print("=" * 70); print("APPENDIX WORKBOOK"); print("=" * 70)
wb = openpyxl.load_workbook(XLSX, data_only=True)
check("8 tabs present", len(wb.sheetnames) == 8, ", ".join(wb.sheetnames))
formula_cells = [c.coordinate for ws in wb.worksheets for row in ws.iter_rows()
                 for c in row if isinstance(c.value, str) and c.value.startswith("=")]
check("no formula cells (values only)", not formula_cells, f"{len(formula_cells)} found")
ws = wb["7 Constraint register"]
reg = [r for r in ws.iter_rows(min_row=4, values_only=True)
       if r[0] and not str(r[0]).startswith("Note") and "NOTES" not in str(r[0])]
check("register tab holds 43 data rows", len(reg) == 43, str(len(reg)))
check("every register row has document + requirement + value",
      all(r[1] and r[3] and r[4] for r in reg))
ws = wb["2 Tree compliance"]
vals = [r for r in ws.iter_rows(values_only=True)]
tot = [r for r in vals if r[0] == "TOTAL PHASE 3"]
check("tab 2 total row reads 4,160 / 208 / 58 / 150",
      tot and tot[0][1:5] == (4160, 208, 58, 150), str(tot[0][1:5]) if tot else "none")
ws = wb["4 Bond impact"]
scen = {r[0][:1] if isinstance(r[0], str) else None: r for r in ws.iter_rows(values_only=True)}
check("bond tab carries both scenarios and rev 0",
      any(isinstance(r[0], str) and r[0].startswith("A -") for r in ws.iter_rows(values_only=True))
      and any(isinstance(r[0], str) and r[0].startswith("B -") for r in ws.iter_rows(values_only=True)))
ws = wb["5 Schedule clock"]
flat = " | ".join(str(c) for r in ws.iter_rows(values_only=True) for c in r if c)
check("schedule tab quotes 12/23/2026 and 12/29", "2026-12-23" in flat and "2026-12-29" in flat)

# ---------------------------------------------------------------- memo
print("=" * 70); print("MEMO (docx)"); print("=" * 70)
doc = Document(DOCX)
text = "\n".join(p.text for p in doc.paragraphs)
tbl_text = "\n".join(c.text for t in doc.tables for row in t.rows for c in row.cells)
all_text = text + "\n" + tbl_text
check("dated October 31, 2026", "October 31, 2026" in all_text)
check("addressed to Callaway / Garrett Nokes", "Callaway Land Partners" in all_text
      and "Garrett Nokes" in all_text)
check("has a signature block", "Max Braddock" in all_text and "Project Manager" in all_text)
for phrase, label in [
        ("150 trees", "150-tree shortfall"),
        ("208", "208 required"),
        ("4,160", "4,160 lf frontage"),
        ("$5,357,000", "current bond basis"),
        ("$5,432,000", "scenario A bond"),
        ("12/23/2026", "statutory date"),
        ("WRC-2024-07", "SNWA bulletin cite"),
        ("30.64.030(k)", "tree standard cite"),
        ("30.64.030(j)", "turf standard cite"),
        ("Condition 14", "design review condition"),
        ("11/30/2026", "11/30 date"),
        ("09/30/2026", "CCWRD expiry"),
        ("Book 175", "recording reference")]:
    check(f"memo mentions {label}", phrase in all_text)
check("no unreplaced placeholders",
      not re.search(r"\{[a-z_]+\}|TODO|XXX|\[\[", all_text))
check("memo tables present (>=5)", len(doc.tables) >= 5, f"{len(doc.tables)} tables")

# ---------------------------------------------------------------- pdf
print("=" * 70); print("MEMO (pdf)"); print("=" * 70)
info = subprocess.run(["pdfinfo", PDF], capture_output=True, text=True).stdout
pages = int(re.search(r"Pages:\s+(\d+)", info).group(1))
check("pdf renders, 3-8 pages", 3 <= pages <= 8, f"{pages} pages")
pdf_txt = subprocess.run(["pdftotext", "-layout", PDF, "-"], capture_output=True,
                         text=True).stdout
check("pdf text carries the bottom line", "we can commit" in pdf_txt.lower())
check("pdf carries both bond figures",
      "$5,432,000" in pdf_txt and "$5,413,000" in pdf_txt)
check("pdf not corrupted (word count > 2,000)", len(pdf_txt.split()) > 2000,
      f"{len(pdf_txt.split())} words")

print("=" * 70)
print(f"{len(FAILS)} failure(s)" if FAILS else "ALL CHECKS PASSED")
for f in FAILS:
    print("  -", f)
sys.exit(1 if FAILS else 0)
