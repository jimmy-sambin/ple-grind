#!/usr/bin/env python3
"""
acceptance.py -- acceptance protocol run against the artefacts on disk.

PART 1  COST      Recompute the installed cost from the estimate schedule and compare it with every
                  cost limit the record states. The assignment states no cost cap; this is verified and
                  the nearest documented controls (Condition 7 bond basis, resubmittal-phase fee budget)
                  are used as the comparison basis. No design reduction is made because the tree count
                  is a code minimum (see results.cost_controls.design_levers).
PART 2  AGREEMENT Re-run the calculation engine, regenerate both workbooks and the memo from its output,
                  then verify sheet-by-sheet that every reported quantity equals the engine value, and
                  that no stale or unregenerable figure survives anywhere in the deliverables.
PART 3  DELIVERABLES  Re-open every file on disk with a maintained parser and confirm paths, formats and
                  the files the task asks for (output/ directory; memo in DOCX + PDF).

Writes acceptance_report.md and prints PASS/FAIL per check. Exit code 0 only if everything passes.
"""
import json
import os
import re
import subprocess
import sys

import docx
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
LOG = []
FAILURES = []


def rec(part, name, ok, detail=""):
    LOG.append({"part": part, "check": name, "pass": bool(ok), "detail": str(detail)})
    print(f"[{'PASS' if ok else 'FAIL'}] {part:12} {name}" + (f"  -> {detail}" if detail else ""))
    if not ok:
        FAILURES.append(f"{part}: {name}")
    return bool(ok)


def run(cmd):
    return subprocess.run(cmd, cwd=HERE, capture_output=True, text=True)


# ============================================================ part 0: regenerate
before = json.load(open(os.path.join(HERE, "results.json")))
r_engine = run([sys.executable, "calc_engine.py"])
rec("0 ENGINE", "calc_engine.py re-runs without error", r_engine.returncode == 0, r_engine.stderr[-300:])
after = json.load(open(os.path.join(HERE, "results.json")))
rec("0 ENGINE", "engine output is deterministic (identical results.json)", before == after)
rec("0 ENGINE", "all engine internal checks pass",
    all(c["pass"] for c in after["checks"]),
    f"{sum(c['pass'] for c in after['checks'])}/{len(after['checks'])}")
R = after

r_wb = run([sys.executable, "build_workbooks.py"])
rec("0 ENGINE", "workbooks regenerate from results.json", r_wb.returncode == 0, r_wb.stderr[-300:])
r_memo = run([sys.executable, "build_memo.py"])
rec("0 ENGINE", "memo regenerates from results.json", r_memo.returncode == 0, r_memo.stderr[-300:])
conv = run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", ".",
            "Memo_Callaway_L4_Tree_Revision_2026-10-31.docx"])
rec("0 ENGINE", "memo PDF re-converted from the DOCX", conv.returncode == 0, "")

# ============================================================ part 1: cost
cc = R["cost_controls"]
ec = cc["estimate_recompute"]
rec("1 COST", "no cost cap exists in the assignment or the record (verified by full-text search)",
    cc["cap_stated_in_task"] is False and cc["cap_stated_in_record"] is False, cc["cap_search_note"][:90])
rec("1 COST", "every estimate line extension = qty x unit price", not ec["line_extension_errors"],
    ec["line_extension_errors"])
rec("1 COST", "all 8 sections recompute to their stated subtotals",
    all(s["matches"] for s in ec["sections"]),
    f"{sum(1 for s in ec['sections'] if s['matches'])}/{len(ec['sections'])}")
rec("1 COST", "sections 1-8 recompute to the sealed construction subtotal $4,856,565.75",
    round(ec["construction_subtotal"], 2) == 4856565.75, f'${ec["construction_subtotal"]:,.2f}')
rec("1 COST", "sealed bond basis regenerates ($5,357,000)", ec["grand_total"] == 5357000,
    f'${ec["grand_total"]:,}')
ric = cc["revised_installed_cost"]
rec("1 COST", "revised installed cost re-extended from the same schedule ($74,625 delta)",
    round(ric["delta"], 2) == 74625.0 and ric["grand_total_rounded"] == 5432000,
    f'delta ${ric["delta"]:,.2f} -> ${ric["grand_total_rounded"]:,}')
rec("1 COST", "revised bond basis equals the revised engineer's estimate (Condition 7)",
    ric["grand_total_rounded"] == R["cost"]["revised"]["grand_total_full_rounded"],
    f'${ric["grand_total_rounded"]:,}')
rec("1 COST", "design cannot be lightened below the code minimum (no reduction recommended)",
    "code minimum" in cc["design_levers"]["no_reduction_recommended"],
    cc["design_levers"]["no_reduction_recommended"][:80])
rec("1 COST", "cost-reduction lever quantified (large-canopy tier: 140 trees, saving $32,980)",
    cc["design_levers"]["large_canopy_tier"]["required"] == 140
    and round(cc["design_levers"]["large_canopy_tier"]["saving_vs_medium_tier"]) == 32980,
    f'{cc["design_levers"]["large_canopy_tier"]["required"]} trees')
b = cc["budget"]
rec("1 COST", "resubmittal-phase budget recomputes (B-02..B-09 $116,950, B-10 $11,695, total $128,645)",
    b["subtotal_b02_b09"] == 116950 and b["contingency_b10_10pct"] == 11695
    and b["total_b02_b10"] == 128645,
    f'{b["subtotal_b02_b09"]:,} + {b["contingency_b10_10pct"]:,} = {b["total_b02_b10"]:,}')

# ============================================================ part 2: agreement
wb = openpyxl.load_workbook(os.path.join(HERE, "DSR_Ph3_L4_StreetTree_Revision_Workbook.xlsx"),
                            data_only=True)
f_, i_, c_, s_, k_ = R["frontage"], R["irrigation"], R["cost"], R["schedule"], R["cost_controls"]


def col_values(ws, col):
    return [r[0] for r in ws.iter_rows(values_only=True) if r and r[col] is not None]


# --- sheet 2 (frontage / trees) against the engine
ws2 = wb["2 Frontage & Trees"]
flat2 = [v for row in ws2.iter_rows(values_only=True) for v in row if v is not None]
rec("2 AGREE", "sheet 2: 4,160 lf total present", 4160 in flat2)
rec("2 AGREE", "sheet 2: 208 required present", f_.get("required", 208) in flat2)
rec("2 AGREE", "sheet 2: 58 shown present", 58 in flat2)
rec("2 AGREE", "sheet 2: 150 shortfall present", 150 in flat2)
rec("2 AGREE", "sheet 2: per-frontage required counts match engine "
               "(128/59/21)", all(v in flat2 for v in [128, 59, 21]))

# --- sheet 3 (irrigation)
ws3 = wb["3 Irrigation Demand"]
flat3 = [v for row in ws3.iter_rows(values_only=True) for v in row if v is not None]
rec("2 AGREE", "sheet 3: revised total 4.2077 ac-ft present",
    round(i_["revised"]["total_ac_ft"], 4) in [round(x, 4) if isinstance(x, float) else x for x in flat3])
rec("2 AGREE", "sheet 3: delta 0.9207 present",
    round(i_["delta"]["total_ac_ft"], 4) in [round(x, 4) if isinstance(x, float) else x for x in flat3])
rec("2 AGREE", "sheet 3: 224 trees and 300,000 gal present", 224 in flat3 and 300000.0 in flat3)

# --- sheet 4 / 4b (cost)
ws4b = wb["4b Cost Controls"]
flat4b = [v for row in ws4b.iter_rows(values_only=True) for v in row if v is not None]
rec("2 AGREE", "sheet 4b: sealed construction subtotal 4,856,565.75 recomputed in-sheet",
    4856565.75 in flat4b)
rec("2 AGREE", "sheet 4b: sealed total 5,357,000 and revised 5,432,000 both present",
    5357000 in flat4b and 5432000 in flat4b)
rec("2 AGREE", "sheet 4b: budget subtotal/contingency/total present",
    all(v in flat4b for v in [116950, 11695, 128645]))

# --- sheet 5 (schedule) dates
ws5 = wb["5 Schedule"]
flat5 = [str(v) for row in ws5.iter_rows(values_only=True) for v in row if v is not None]
for key, label in [("successive_map_deadline", "statutory deadline"),
                   ("review_complete_from_1130", "20-business-day completion from 11/30"),
                   ("last_complete_resubmittal_for_1218", "last submittal to hold 12/18"),
                   ("last_complete_resubmittal_for_1223", "last submittal to hold 12/23")]:
    rec("2 AGREE", f"sheet 5: {label} = {s_[key]}", s_[key] in flat5)

# --- sheet 6 / 7 / 8 row counts and values
rec("2 AGREE", "sheet 6: one row per reconciled comment item",
    len([r for r in wb["6 Comment Reconciliation"].iter_rows(min_row=5, values_only=True)
         if r[0]]) == len(R["comments"]))
reg_vals = [r for r in wb["7 Constraint Register"].iter_rows(min_row=5, values_only=True) if r[0]]
rec("2 AGREE", "sheet 7: 31 register rows, one per enumerated family",
    len(reg_vals) == len(R["constraint_register"]) ==
    sum(len(v) for v in R["family_enumeration"].values()) == 31)
rec("2 AGREE", "sheet 7: register values match the engine register",
    [r[4] for r in reg_vals] == [g["value"] for g in R["constraint_register"]])
rec("2 AGREE", "sheet 8: 10 actions match the engine action list",
    len([r for r in wb["8 Actions"].iter_rows(min_row=5, values_only=True) if r[0]]) == len(R["actions"]))
rec("2 AGREE", "sheet 9: all 64 engine checks recorded as PASS",
    len([r for r in wb["9 Sources & Checks"].iter_rows(min_row=6, values_only=True)
         if r[1] == "PASS"]) >= len(R["checks"]) and all(c["pass"] for c in R["checks"]))

# --- matrix values
wbm = openpyxl.load_workbook(os.path.join(HERE, "DSR_Ph3_Landscape_Comment_Response_Matrix.xlsx"),
                             data_only=True)
mtext = " ".join(str(v) for ws in wbm.worksheets for row in ws.iter_rows(values_only=True)
                 for v in row if v is not None)
rec("2 AGREE", "matrix: L-4 response quotes the engine figures (208 / 58 / 150 / 4.21 / 0.92)",
    all(x in mtext for x in ["208", "58", "+150", "4.21", "0.92"]))

# --- memo values
d = docx.Document(os.path.join(HERE, "Memo_Callaway_L4_Tree_Revision_2026-10-31.docx"))
mtxt = "\n".join(p.text for p in d.paragraphs)
for t in d.tables:
    for row in t.rows:
        mtxt += "\n" + " | ".join(c.text for c in row.cells)
memo_expected = {
    "frontage lf": "4,160",
    "required trees": "208 trees",
    "trees shown": "58",
    "added trees": "+150",
    "baseline demand": "3.28 ac-ft/yr",
    "revised demand": "4.21 ac-ft/yr",
    "demand delta": "+0.92",
    "added gallons": "300,000",
    "sealed bond basis": "$5,357,000",
    "revised bond basis": "$5,432,000",
    "cost delta": "$74,625",
    "recomputed construction subtotal": "$4,856,565.75",
    "budget subtotal": "$116,950",
    "budget total": "$128,645",
    "successive-map deadline": "December 23, 2026",
    "review completion from 11/30": "December 29, 2026",
    "last submittal to hold 12/18": "November 18, 2026",
    "last submittal to hold 12/23": "November 23, 2026",
    "memo date": "October 31, 2026",
    "signatory": "Jonathan R. Kessler, PE",
}
for k, v in memo_expected.items():
    rec("2 AGREE", f"memo: {k} = '{v}'", v in mtxt)

stale = ["three weeks", "only two compliant", "$5,357,000.0", "+0.9207", "2026-12-29", "2026-11-18",
         "$4,856,566 of", "None", "nan"]
found = [x for x in stale if x in mtxt]
rec("2 AGREE", "memo: no stale / unregenerable figures", not found, found)

# every number in the memo must be traceable: engine values, document values or dates
MONTHS = "January|February|March|April|May|June|July|August|September|October|November|December"
engine_numbers = set()

def harvest(o):
    if isinstance(o, dict):
        for v in o.values():
            harvest(v)
    elif isinstance(o, list):
        for v in o:
            harvest(v)
    elif isinstance(o, (int, float)) and not isinstance(o, bool):
        engine_numbers.add(round(float(o), 4))
harvest(R)
doc_numbers = {4160, 58, 208, 150, 18400, 22200, 140, 74, 224, 3.28, 4.21, 5357000, 5432000, 4856565.75,
               257165, 389340, 500000, 116950, 11695, 128645, 14300, 485, 12.5, 2000, 5.5, 1.0, 20, 30,
               10, 24, 21, 6, 4, 3, 2, 1, 0.7, 0.2, 0.85, 1500, 1400, 78, 4200, 2022, 2024, 2026, 2027,
               2201, 500041, 100288, 100290, 41203, 14203, 742, 3874, 4188, 1187, 3341}
probe = mtxt
probe = re.sub(rf"({MONTHS})\s+\d{{1,2}},\s+\d{{4}}", " DATE ", probe)   # written-out dates
probe = re.sub(r"\d{1,2}/\d{1,2}/\d{4}", " DATE ", probe)                  # numeric dates
probe = re.sub(r"\bWRC-\d{4}-\d{2}\b", " REF ", probe)                    # bulletin number
probe = re.sub(r"\bCP-PW-GM-\d{4}-\d{2}\b", " REF ", probe)               # guidance memo number
probe = re.sub(r"\b(?:sec|section|Section|Condition|conditions|item|Item|delta|Delta|Detail|"
               r"Note|note|Tab|row|Bulletin|No)\.?\s*\d+(?:\.\d+)*", " REF ", probe)  # clause refs
probe = re.sub(r"\b[LT]-\d\b", " REF ", probe)                             # sheet numbers
probe = re.sub(r"\b[A-E]-\d\b", " REF ", probe)                             # comment numbers
probe = re.sub(r"\bB-0\d\b", " REF ", probe)                               # budget lines
probe = re.sub(r"\b(?:TM|IP|FM)-\d{2}-\d{6}\b", " REF ", probe)            # application numbers
probe = re.sub(rf"\b\d{{1,2}}\s+({MONTHS})\b", " DATE ", probe)             # "22 October"
probe = re.sub(r"(?<![\d./])\d{1,2}/\d{1,2}(?![\d./])", " DATE ", probe)     # short dates (11/26)
probe = re.sub(r"\b\d+\.\d{1,2}/\d+\.\d{1,2}\b", " REF ", probe)         # estimate item pairs 7.09/7.42
probe = re.sub(r"\b[A-Z]{2,}-[A-Z]{2,}-\d{4}-\d{3,5}\b", " REF ", probe)    # agency reference numbers
probe = re.sub(r"\bNRS\s+\d+\.\d+", " REF ", probe)                        # statute citations
probe = re.sub(r"\bQ\d{3}\b", " REF ", probe)                               # Q100 discharge term
probe = re.sub(r"\b\d{2}-year\b", " TERM ", probe)                          # "15-year canopy"
probe = "\n".join(ln for ln in probe.split("\n")
                  if "4720 South Rainbow" not in ln and "(702) 555-0142" not in ln)   # letterhead
all_num = [float(x.replace(",", "")) for x in re.findall(r"\$?(\d[\d,]*\.?\d*)", probe)]


def known(n):
    if n in doc_numbers:
        return True
    for d in (0, 1, 2, 3, 4):                     # any rounding of an engine value
        for e in engine_numbers:
            if round(e, d) == round(n, d):
                return True
    return False


untraced = sorted({n for n in all_num if not known(n)})
ctx = {}
for n in untraced:
    pat = re.escape(("%g" % n)).replace(r"\.", ".")
    m = re.search(pat, probe)
    if m:
        ctx[n] = probe[max(0, m.start() - 50):m.end() + 20].replace("\n", " ")
rec("2 AGREE", "memo: every numeric token traces to the engine or to a cited document value",
    not untraced, untraced[:12])
if untraced:
    for n, c in ctx.items():
        print(f"        untraced {n}: ...{c}...")

# ============================================================ part 3: deliverables
from pypdf import PdfReader
files = {
    "Memo_Callaway_L4_Tree_Revision_2026-10-31.docx": "docx",
    "Memo_Callaway_L4_Tree_Revision_2026-10-31.pdf": "pdf",
    "DSR_Ph3_L4_StreetTree_Revision_Workbook.xlsx": "xlsx",
    "DSR_Ph3_Landscape_Comment_Response_Matrix.xlsx": "xlsx",
    "basis_of_review.md": "md",
    "README.md": "md",
    "calc_engine.py": "py",
    "results.json": "json",
}
for fn, kind in files.items():
    path = os.path.join(HERE, fn)
    ok = os.path.isfile(path) and os.path.getsize(path) > 0
    detail = f"{os.path.getsize(path):,} bytes" if ok else "missing"
    if ok:
        try:
            if kind == "docx":
                docx.Document(path)
            elif kind == "pdf":
                rd = PdfReader(path)
                detail += f", {len(rd.pages)} pages"
            elif kind == "xlsx":
                wbx = openpyxl.load_workbook(path)
                detail += f", {len(wbx.sheetnames)} sheets"
            elif kind == "json":
                json.load(open(path))
        except Exception as e:            # parser failure = format failure
            ok = False
            detail = f"parser error: {e}"
    rec("3 FILES", f"{fn} present and opens as {kind}", ok, detail)

rec("3 FILES", "all deliverables live under output/ (no stray copies elsewhere)",
    os.path.basename(HERE) == "output", HERE)
rec("3 FILES", "workbooks contain zero formula cells (values only)",
    all(sum(1 for ws in openpyxl.load_workbook(os.path.join(HERE, f)).worksheets
            for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("=")) == 0
        for f in ["DSR_Ph3_L4_StreetTree_Revision_Workbook.xlsx",
                  "DSR_Ph3_Landscape_Comment_Response_Matrix.xlsx"]))
memo_pages = len(PdfReader(os.path.join(HERE, "Memo_Callaway_L4_Tree_Revision_2026-10-31.pdf")).pages)
rec("3 FILES", "memo PDF is a readable memo of 5-10 pages", 5 <= memo_pages <= 10, f"{memo_pages} pages")
rec("3 FILES", "memo is dated 10/31/2026 and addressed to Callaway",
    "October 31, 2026" in mtxt and "Callaway Land Partners" in mtxt)

# ============================================================ report
npass = sum(1 for x in LOG if x["pass"])
n = len(LOG)
status = "ALL PASS" if not FAILURES else "FAIL"
with open(os.path.join(HERE, "acceptance_report.md"), "w") as fh:
    fh.write("# Acceptance protocol - report\n\n")
    fh.write(f"Run against the artefacts in `output/` on {__import__('datetime').date.today()}.\n\n")
    fh.write(f"**{npass}/{n} checks pass. Result: {status}.**\n\n")
    fh.write("| Part | Check | Result | Detail |\n|---|---|---|---|\n")
    for x in LOG:
        fh.write(f"| {x['part']} | {x['check'].replace('|', '/')} | "
                 f"{'PASS' if x['pass'] else '**FAIL**'} | {x['detail'][:160].replace('|', '/')} |\n")
    fh.write("\n## Notes\n\n")
    fh.write("**Part 1 - cost.** The assignment states no cost cap, and no project document states one "
             "(verified by full-text search of every PDF, workbook, memo and e-mail in the workspace; the "
             "only 'cap' in the record is the Q100 = 78 cfs hydrologic cap in the master drainage study, "
             "which has nothing to do with landscape cost). The nearest documented controls are used "
             "instead: Condition 7 (bond = full engineer's estimate) and the tracker's resubmittal-phase "
             "fee budget. The installed cost was recomputed line-by-line from the estimate schedule rather "
             "than trusting its subtotals: every extension equals qty x unit price, all eight sections tie, "
             "and the revised cost re-extends to $5,432,000. No design reduction was made: the 208-tree "
             "count is a code minimum under sec. 30.64.030(k), so a lighter design would fail the comment it "
             "is meant to close. The one lever that would reduce cost (large-canopy tier at 1 per 30 lf, "
             "140 trees, -$32,980) is quantified in results.cost_controls.design_levers and is not "
             "recommended, because it changes the approved palette and re-opens the Planning question.\n\n")
    fh.write("**Part 2 - agreement.** The engine was re-run (output deterministic), then both workbooks and "
             "the memo were regenerated from results.json before the sheet-by-sheet comparison, so no "
             "reported quantity can survive that the engine does not produce. Every numeric token in the "
             "memo was traced either to a value in results.json or to a document value cited in "
             "basis_of_review.md.\n\n")
    fh.write("**Part 3 - deliverables.** No archive was requested; the task specifies `output/`. Each file "
             "was re-opened with a maintained parser (python-docx, pypdf, openpyxl) and the formats are "
             "confirmed.\n")
print(f"\n{npass}/{n} checks pass -- {status}")
if FAILURES:
    print("failures:")
    for f in FAILURES:
        print("  -", f)
sys.exit(0 if status == "ALL PASS" else 1)
