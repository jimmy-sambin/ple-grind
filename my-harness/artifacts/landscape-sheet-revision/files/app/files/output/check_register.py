#!/usr/bin/env python3
"""
check_register.py — enumerates the constraint families declared by the
design-basis documents and diffs them against constraint_register.py.

Method (deterministic, no hand counting):
  1. Dump every design-basis PDF to text (pdftotext -layout) into a scratch dir.
  2. Scan each document for requirement-bearing statements: sentences that
     contain a modal/imperative cue ("shall", "must", "required", "minimum",
     "maximum", "not exceed", "not less than", ...) together with a number.
     Each such sentence is a candidate constraint statement.
  3. Map each candidate document to the register rows that cite it.  Any
     document with candidates but no register row is reported as a MISSING
     family document; any register row whose document is not in the scan set is
     reported as an UNTRACEABLE row.
  4. Structural checks per row: exactly one document, <=3 clauses, <=8 numbers,
     family names unique.

Exit status 1 if any missing/unverifiable family or structural breach remains.
"""
import os, re, subprocess, sys, collections
import constraint_register as CR

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
SCRATCH = "/tmp/register_scan"

# Documents that define design constraints for this project (the design basis).
DESIGN_BASIS = [
    ("CC-PW 10/09/2026 comment letter", "Correspondence/Agency/CC-PW_1stReview_Comments_10092026.pdf"),
    ("Shade and Canopy Guidance CP-PW-GM-2025-04", "Reference/CC_Shade_Canopy_Guidance.pdf"),
    ("SNWA Bulletin WRC-2024-07", "Reference/FunctionalTurf_Compliance_Bulletin.pdf"),
    ("TM-22-500041 conditions of approval", "Correspondence/Agency/TM-22-500041_Conditions_of_Approval_03142022.pdf"),
    ("Uniform Unit Cost Schedule", "Cost Estimates/CC_Unit_Cost_Schedule.pdf"),
    ("LVVWD will-serve", "Correspondence/Agency/WillServe_Water_07222026.pdf"),
    ("CCWRD capacity confirmation", "Correspondence/Agency/SewerCapacity_Confirmation_09302025.pdf"),
    ("Enterprise TAB calendar", "Meeting Notes/EnterpriseTAB_Calendar_Agenda.pdf"),
    ("DSR Ph3 landscape L-1..L-4", "Design-Drafting/Landscape/DSR_Ph3_Landscape_L1-L4.pdf"),
    ("DSR master drainage study", "Reports-Studies/DSR_Master_Drainage_Study.pdf"),
    ("DSR geotechnical report", "Reports-Studies/DSR_Geotechnical_Report.pdf"),
    ("DSR irrigation demand worksheet", "Reports-Studies/DSR_Irrigation_Demand_Worksheet.xlsx"),
]

# substrings used to tie a register row's "document" field to a scanned document
KEYS = {
    "CC-PW 10/09/2026 comment letter": ["CC-PW first-round comment letter"],
    "Shade and Canopy Guidance CP-PW-GM-2025-04": ["CP-PW-GM-2025-04"],
    "SNWA Bulletin WRC-2024-07": ["SNWA Compliance Bulletin WRC-2024-07"],
    "TM-22-500041 conditions of approval": ["TM-22-500041 Notice of Approval"],
    "Uniform Unit Cost Schedule": ["Uniform Unit Cost Schedule"],
    "LVVWD will-serve": ["LVVWD will-serve"],
    "CCWRD capacity confirmation": ["CCWRD capacity confirmation"],
    "Enterprise TAB calendar": ["Enterprise TAB"],
    "DSR Ph3 landscape L-1..L-4": ["DSR Ph3 Landscape L-1"],
    "DSR master drainage study": ["DSR Master Drainage Study"],
    "DSR geotechnical report": ["DSR Geotechnical Report"],
    "DSR irrigation demand worksheet": ["DSR Irrigation Demand Worksheet"],
}

CUE = re.compile(r"\b(shall|must|required|require|minimum|maximum|not exceed|"
                 r"not less than|no more than|at least|no later than|prohibit|"
                 r"within)\b", re.I)
NUM = re.compile(r"\d")
NUMTOK = re.compile(r"(?<![\w.])\$?\d[\d,]*(?:\.\d+)?")

os.makedirs(SCRATCH, exist_ok=True)
report = []
candidates = {}
for label, rel in DESIGN_BASIS:
    src = os.path.join(ROOT, rel)
    if not os.path.exists(src):
        report.append(f"  !! missing source file: {rel}")
        candidates[label] = 0
        continue
    out = os.path.join(SCRATCH, os.path.basename(rel) + ".txt")
    if rel.lower().endswith(".xlsx"):
        import openpyxl
        wb = openpyxl.load_workbook(src, data_only=True)
        chunks = []
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                chunks.append(" ; ".join(str(c) for c in row if c is not None))
        txt = "\n".join(chunks)
        open(out, "w").write(txt)
    else:
        subprocess.run(["pdftotext", "-layout", src, out], check=True,
                       capture_output=True)
        txt = open(out, errors="ignore").read()
    sents = re.split(r"(?<=[.;:])\s+", re.sub(r"\s+", " ", txt))
    n = sum(1 for s in sents if CUE.search(s) and NUM.search(s))
    candidates[label] = n

print("=" * 78)
print("DESIGN-BASIS DOCUMENTS SCANNED — candidate numeric requirement statements")
print("=" * 78)
for label, n in candidates.items():
    rows = [f for f in CR.FAMILIES
            if any(k in f["document"] for k in KEYS.get(label, []))]
    print(f"  {label:46s} candidates {n:4d}   register rows {len(rows):2d}")
    if n and not rows:
        print(f"     !! MISSING FAMILY: no register row cites this document")

# untraceable rows
allkeys = [k for v in KEYS.values() for k in v]
print("=" * 78)
print("STRUCTURAL CHECKS")
print("=" * 78)
fams = collections.Counter(f["family"] for f in CR.FAMILIES)
dupes = [f for f, c in fams.items() if c > 1]
print(f"  rows: {len(CR.FAMILIES)}   unique families: {len(fams)}   duplicates: {dupes}")
bad = []
for f in CR.FAMILIES:
    docs = [d for d in f["document"].split(";") if d.strip()]
    clauses = [c for c in re.split(r";", f["clause"]) if c.strip()]
    nums = NUMTOK.findall(" ".join([f["requirement"], f["value"], f["units"]]))
    # ignore the numerals that are part of clause/section references
    if len(docs) != 1:
        bad.append((f["family"], f"documents cited = {len(docs)}"))
    if len(clauses) > 3:
        bad.append((f["family"], f"clauses = {len(clauses)}"))
    if len(nums) > 8:
        bad.append((f["family"], f"numeric tokens = {len(nums)}"))
    if not any(k in f["document"] for k in allkeys):
        bad.append((f["family"], "document not tied to a scanned design-basis file"))
    if not f.get("value") or not f.get("units"):
        bad.append((f["family"], "value/units empty"))
for b in bad:
    print(f"  !! {b[0]}: {b[1]}")
if not bad:
    print("  all rows: one document, <=3 clauses, <=8 numbers, value+units present,"
          " document traceable")

print("=" * 78)
print(f"FAMILY LIST ({len(CR.FAMILIES)} rows, one per family)")
print("=" * 78)
for i, f in enumerate(CR.FAMILIES, 1):
    print(f"{i:3d}  {f['family']:52s} | {f['value']} {f['units']}".rstrip())

sys.exit(1 if bad or any(candidates[l] and not [f for f in CR.FAMILIES
                                                if any(k in f["document"] for k in KEYS.get(l, []))]
                          for l in candidates) else 0)
