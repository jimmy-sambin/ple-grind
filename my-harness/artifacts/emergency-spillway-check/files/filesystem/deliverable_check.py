#!/usr/bin/env python3
"""
deliverable_check.py -- DELIVERABLES test.

Confirms the exact path, the exact file format and the internal integrity of the
deliverable the task asks for, plus the presence of every supporting file the memo
says is delivered.
"""
import os, sys, zipfile, subprocess, glob
from docx import Document

TARGET = "/filesystem/Memo_to_Callaway_Spillway_2026-10-31.docx"
fails = []


def check(cond, msg):
    print(("PASS  " if cond else "FAIL  ") + msg)
    if not cond:
        fails.append(msg)


# --- exact path / filename, case sensitive
check(os.path.isfile(TARGET), f"exact path exists: {TARGET}")
listing = os.listdir("/filesystem")
check("Memo_to_Callaway_Spillway_2026-10-31.docx" in listing, "exact case-sensitive filename in the directory listing")
check(os.path.getsize(TARGET) > 50000, f"file size {os.path.getsize(TARGET):,} bytes")

# --- format: OOXML package with the parts a .docx must have
check(zipfile.is_zipfile(TARGET), "file is a valid ZIP container")
with zipfile.ZipFile(TARGET) as z:
    names = z.namelist()
    for part in ("[Content_Types].xml", "word/document.xml", "word/styles.xml", "_rels/.rels"):
        check(part in names, f"OOXML part present: {part}")
    media = [n for n in names if n.startswith("word/media/")]
    check(len(media) == 2, f"two embedded figures in the package: {media}")
    check(z.testzip() is None, "ZIP integrity (no corrupt members)")

# --- content: opens as a document and carries the required elements
doc = Document(TARGET)
txt = "\n".join(p.text for p in doc.paragraphs)
tabtxt = "\n".join(c.text for t in doc.tables for r in t.rows for c in r.cells)
allt = txt + "\n" + tabtxt
check("MEMORANDUM" in txt, "document opens as a Word document with the MEMORANDUM head")
check("October 31, 2026" in allt and "2026-10-31" in TARGET, "date 10/31/2026 in the body and in the filename")
check("Callaway Land Partners" in allt, "addressed to Callaway Land Partners")
check(len(doc.inline_shapes) == 2, "two figures anchored in the document")
check(len(doc.tables) >= 15, f"table count {len(doc.tables)}")
for q in ("1.  PURPOSE AND BOTTOM LINE", "2.  WHAT THE COMMENT ASKS", "3.  DOES THE SPILLWAY",
          "4.  DOES THE REVISION TRIGGER", "5.  WHAT THE SPILLWAY DETAIL", "6.  WHERE THE OVERFLOW",
          "7.  ACTIONS", "8.  LIMITATIONS",
          "APPENDIX A", "APPENDIX B", "APPENDIX C", "APPENDIX D"):
    check(q in txt, f"required section present: {q}")

# --- renders (headless conversion)
pdf = "/tmp/dc/Memo_to_Callaway_Spillway_2026-10-31.pdf"
os.makedirs("/tmp/dc", exist_ok=True)
subprocess.run(["libreoffice", "--headless", "--convert-to", "pdf", TARGET, "--outdir", "/tmp/dc"],
               capture_output=True, timeout=300)
check(os.path.isfile(pdf), "renders to PDF under LibreOffice (no repair prompt)")
if os.path.isfile(pdf):
    import pymupdf
    d = pymupdf.open(pdf)
    check(d.page_count >= 15, f"rendered page count {d.page_count}")
    check(d.is_pdf, "output is a valid PDF")

# --- supporting files named in Appendix D are on disk
support = ["calc_engine.py", "results.json", "calc_report.txt", "fig_gen.py",
           "fig1_spillway_section.png", "fig2_spillway_capacity.png", "build_memo.py",
           "register_families.txt"]
for f in support:
    check(os.path.isfile(os.path.join("/filesystem", f)), f"supporting file delivered: {f}")

print("\nMANIFEST")
print("-" * 78)
for f in ["Memo_to_Callaway_Spillway_2026-10-31.docx"] + support + ["verify.py", "audit_numbers.py",
                                                                   "deliverable_check.py"]:
    p = os.path.join("/filesystem", f)
    if os.path.isfile(p):
        print(f"  {os.path.getsize(p):>10,}  {p}")
print("-" * 78)
print("\nRESULT:", "PASS" if not fails else f"FAIL ({len(fails)} items)")
sys.exit(0 if not fails else 1)
