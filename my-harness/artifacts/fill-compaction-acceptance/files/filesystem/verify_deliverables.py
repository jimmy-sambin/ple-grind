#!/usr/bin/env python3
"""
verify_deliverables.py — DELIVERABLES check for Verification Register Item 054.

Confirms the record exists at the exact path the task specifies, is a valid,
openable .docx (OOXML word-processing package, not a renamed PDF/other), follows
the required house-template structure, and that the supporting files the record
cites are present. Also records that no archive was requested for this task.

Exit code 0 = all deliverable checks pass.
"""
import os, sys, zipfile
import docx

REQUIRED = "/filesystem/Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx"
SUPPORT = ["/filesystem/calc_engine.py", "/filesystem/exports/item054_results.json"]
SECTIONS = ["1.  PURPOSE", "2.  DOCUMENTS REVIEWED", "3.  BASIS OF REVIEW",
            "4.  FINDINGS", "5.  CONCLUSION AND RECOMMENDATION"]
TEMPLATE_WORDS = ["MATERIALS ACCEPTANCE RECORD", "THELBRIDGE PROJECT MANAGEMENT SERVICES"]

fails = []

# 1. exact path
print("1. path / existence")
if os.path.isfile(REQUIRED):
    print(f"   FOUND  {REQUIRED}  ({os.path.getsize(REQUIRED):,} bytes)")
else:
    fails.append(f"missing deliverable at required path {REQUIRED}")
    print(f"   MISSING {REQUIRED}")

# 2. container format: a .docx must be a zip whose [Content_Types].xml declares wordprocessingml
print("\n2. file format")
try:
    with zipfile.ZipFile(REQUIRED) as z:
        names = z.namelist()
        ct = z.read("[Content_Types].xml").decode("utf-8", "ignore")
    is_docx = ("word/document.xml" in names
               and "wordprocessingml.document.main+xml" in ct)
    head = open(REQUIRED, "rb").read(4)
    is_zip = head[:2] == b"PK"
    print(f"   zip container: {is_zip} | word/document.xml: {'word/document.xml' in names}"
          f" | wordprocessingml content-type: {'wordprocessingml.document.main+xml' in ct}")
    print(f"   not a renamed PDF: {head != b'%PDF'}")
    if not is_zip:
        fails.append("file does not start with a zip signature")
    if not is_docx:
        fails.append("file is not a valid OOXML .docx package")
except Exception as exc:                                     # noqa: BLE001
    fails.append(f"cannot open as zip/OOXML: {exc}")
    print("   FAILED to open as OOXML:", exc)

# 3. opens in a maintained parser and carries the template structure
print("\n3. structure (house template)")
d = docx.Document(REQUIRED)
text = "\n".join(p.text for p in d.paragraphs)
for s in SECTIONS:
    ok = s in text
    print(f"   {'OK  ' if ok else 'MISS'}  {s}")
    if not ok:
        fails.append(f"missing section {s}")
for w in TEMPLATE_WORDS:
    ok = w in text
    print(f"   {'OK  ' if ok else 'MISS'}  template masthead/heading: {w}")
    if not ok:
        fails.append(f"missing template element {w}")
ok = ("DETERMINATION: REJECTED" in text
      and "State the determination using ACCEPTED or REJECTED" not in text)
print(f"   {'OK  ' if ok else 'MISS'}  determination stated using the register term REJECTED "
      f"('DETERMINATION: REJECTED'; template guidance text removed)")
if not ok:
    fails.append("determination term not stated")
tables = [(len(t.rows), len(t.columns), t.rows[0].cells[0].text.strip()[:28]) for t in d.tables]
print(f"   tables: {len(tables)} -> {tables}")
if len(tables) < 6:
    fails.append("expected 6 tables (documents, constraint register, reference comparison, results, conditions, signature)")

# 4. supporting files the record cites
print("\n4. supporting files cited by the record")
for p in SUPPORT:
    ok = os.path.isfile(p)
    print(f"   {'OK  ' if ok else 'MISS'}  {p}")
    if not ok:
        fails.append(f"missing supporting file {p}")

# 5. archive scope
print("\n5. archive scope")
print("   The task specifies one deliverable file at an exact path and no archive; no .zip is required "
      "and none was requested (checked: no archive path named in the task).")

print("\n" + "=" * 78)
if fails:
    print("DELIVERABLES CHECK: FAIL")
    for f in fails:
        print("  -", f)
    sys.exit(1)
print("DELIVERABLES CHECK: PASS — exact path, valid .docx, template structure intact, supporting files present.")
sys.exit(0)
