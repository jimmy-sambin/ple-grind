#!/usr/bin/env python3
"""
deliverable_check.py — DELIVERABLES acceptance check.

Confirms the artifact the task asks for exists at the exact path, in the exact
format, is a structurally valid OOXML package, and that everything the note
cites as its calculation record is present on disk.
"""
import os
import sys
import zipfile
import docx

REQUIRED = "/filesystem/CFDME-2025-041_resolution_note_revA.docx"
SUPPORT = ["/filesystem/work/calc_engine.py",
           "/filesystem/work/results.json",
           "/filesystem/work/build_note.py",
           "/filesystem/work/qa_check.py",
           "/filesystem/work/verify_values.py"]
results = []


def check(name, ok, detail=""):
    results.append((ok, name, detail))
    print(f"{'PASS' if ok else 'FAIL'}  {name}" + (f"  —  {detail}" if detail else ""))


# 1. exact path and format
check("deliverable exists at the requested path", os.path.isfile(REQUIRED), REQUIRED)
check("extension is .docx", REQUIRED.lower().endswith(".docx"),
      f"{os.path.getsize(REQUIRED):,} bytes")

# 2. OOXML package integrity (a .docx IS a zip archive)
ok_zip = zipfile.is_zipfile(REQUIRED)
check("file is a valid OOXML zip container", ok_zip)
if ok_zip:
    with zipfile.ZipFile(REQUIRED) as z:
        bad = z.testzip()
        names = z.namelist()
        check("zip integrity (no corrupt member)", bad is None, f"corrupt member: {bad}")
        for part in ("[Content_Types].xml", "_rels/.rels", "word/document.xml",
                     "word/styles.xml", "word/settings.xml"):
            check(f"package contains {part}", part in names)
        check("no stray PDF/legacy parts", not any(n.lower().endswith(
            (".pdf", ".doc", ".rtf")) for n in names), f"{len(names)} members")

# 3. opens as a Word document
d = docx.Document(REQUIRED)
check("re-opens with python-docx",
      len(d.tables) > 0 and len(d.paragraphs) > 0,
      f"{len(d.paragraphs)} paragraphs, {len(d.tables)} tables, "
      f"{len(d.sections)} section(s)")
heads = [p.text for p in d.paragraphs if p.style.name.startswith("Heading")]
expected = [("1.  Bottom line", "1."), ("2.  The result the report rests on, and the index behind it", "2."),
            ("2.1", "2.1"), ("3.", "3."), ("4.", "4."), ("5.", "5."), ("6.", "6."),
            ("7.", "7."), ("Annex A", "Annex A"), ("Annex B", "Annex B"), ("Annex C", "Annex C")]
ok_heads = (len(heads) == len(expected)
            and all(h.startswith(e[1]) for h, e in zip(heads, expected)))
check("section skeleton complete and in order (7 sections, 1 subsection, 3 annexes)",
      ok_heads,
      " | ".join(h.split("  ")[0][:28] for h in heads))

# 4. no unresolved fields / placeholders in the body text
body = "\n".join([p.text for p in d.paragraphs] +
                 [c.text for t in d.tables for r in t.rows for c in r.cells])
placeholders = [s for s in ("TODO", "TBD", "XXX", "PLACEHOLDER", "lorem", "{", "}")
                if s in body]
check("no placeholders left in the document", not placeholders, str(placeholders))

# 5. everything the note cites as its calculation record is on disk
for p in SUPPORT:
    check(f"support file present: {os.path.basename(p)}", os.path.isfile(p), p)

# 6. the note names its own file (footer) and the project
check("footer carries the deliverable filename",
      REQUIRED.split("/")[-1] in d.sections[0].footer.paragraphs[0].text)
check("document identifies project CFDME-2025-041", "CFDME-2025-041" in body)

fails = [r for r in results if not r[0]]
print(f"\n{len(results) - len(fails)}/{len(results)} deliverable checks passed")
sys.exit(1 if fails else 0)
