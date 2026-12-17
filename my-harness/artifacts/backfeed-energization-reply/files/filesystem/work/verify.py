#!/usr/bin/env python3
"""verify.py -- re-open the deliverables from disk and check them against
results.json (the single source of truth produced by calc_engine.py)."""
import json
import re
import subprocess
import docx

R = json.load(open("/filesystem/work/results.json"))
D = "/filesystem/Halbray_Backfeed_Reply.docx"
ok = True


def check(name, cond, detail=""):
    global ok
    print(f"[{'PASS' if cond else 'FAIL'}] {name}" + (f"  {detail}" if detail else ""))
    if not cond:
        ok = False


d = docx.Document(D)
body = "\n".join(p.text for p in d.paragraphs)
cells_txt = []
for t in d.tables:
    for row in t.rows:
        for c in row.cells:
            cells_txt.append(c.text)
alltext = body + "\n" + "\n".join(cells_txt)

check("letter opens and has body text", len(d.paragraphs) > 30, f"{len(d.paragraphs)} paragraphs")
check("two tables (register + records reviewed)", len(d.tables) == 2,
      f"{[len(t.rows) for t in d.tables]}")

reg_t = d.tables[0]
check("register table holds one header + one row per family",
      len(reg_t.rows) == len(R["register"]) + 1, f"{len(reg_t.rows) - 1} rows vs {len(R['register'])} families")

# every register row reproduced in the document, cell by cell
missing = []
for i, r in enumerate(R["register"], start=1):
    row = reg_t.rows[i]
    fam_cell = row.cells[0].text
    if r["family"].split(",")[0][:25] not in fam_cell:
        missing.append((i, "family", fam_cell[:40]))
    if r["value"][:18] not in row.cells[3].text:
        missing.append((i, "value", row.cells[3].text[:40]))
    if r["units"] not in row.cells[4].text:
        missing.append((i, "units", row.cells[4].text))
    if r["clause"].split(";")[0].strip() not in row.cells[1].text:
        missing.append((i, "clause", row.cells[1].text[:40]))
check("every register row reproduced in the letter", not missing, str(missing[:4]))

# exactly one row per family in the document
fams = [c.text.split("\n")[0] for c in reg_t.columns[0].cells[1:]]
check("families appear exactly once in the register",
      len(fams) == len(set(fams)) == len(R["register"]), f"{len(set(fams))} distinct")

# the open row is the only one carrying OPEN
open_rows = [i for i in range(1, len(reg_t.rows)) if "OPEN" in reg_t.rows[i].cells[5].text]
check("exactly one row marked OPEN", len(open_rows) == 1, f"table row(s) {open_rows}")
open_fam = reg_t.rows[open_rows[0]].cells[0].text
check("the OPEN row is the authority-having-jurisdiction family",
      "jurisdiction" in open_fam.lower() or "Township" in reg_t.rows[open_rows[0]].cells[1].text,
      open_fam[:60])

# key statements and citations
must = {
    "answer is stated plainly": "We cannot confirm 07/29/2025 today",
    "AHJ permit condition quoted": "no permitted work shall be energized before final approval",
    "permit number cited": "EP-25-0418",
    "required approval date stated": "07/28/2025",
    "requested date stated": "07/29/2025",
    "inspection date stated": "07/24/2025",
    "ISA cited": "ISA-Halbray-Field-Site-3",
    "TCS-02 cited": "TCS-02",
    "DPS-07 cited": "DPS-07",
    "ENG-PRC-014 cited": "ENG-PRC-014",
    "CEL edition cited": "CEL-2025-Q2",
    "no-parallel condition stated": "does not operate in parallel",
    "who must act - permit holder": "Tamsworth",
    "who must act - township": "Kelloway Township",
    "nameplate stated": "2,300 kW",
}
for name, needle in must.items():
    check(name, needle in alltext, needle)

bad = [w for w in ["TBD", "TODO", "XXX", "lorem", "placeholder", "[insert"] if w.lower() in alltext.lower()]
check("no placeholder text", not bad, str(bad))

# numbers in the letter that must agree with the results file
bd = R["dates"]["business_days_ahj_inspection_to_requested"]
check("business-day count in letter matches the computation",
      re.search(rf"{bd} business days", alltext) is not None, f"{bd}")
check("register count in letter matches", f"{len(R['register'])} constraint families" in alltext)
check("closed-family count in letter matches",
      f"{len(R['register']) - 1} are closed" in alltext or
      f"{len(R['register']) - 1} of the" in alltext or "Twenty-four of the twenty-five" in alltext)

print()
print("deliverable:", D)
print("register rows:", len(R["register"]), "| open rows:",
      len([r for r in R["register"] if r["state"].startswith("OPEN")]))
print("RESULT:", "ALL CHECKS PASS" if ok else "FAILURES PRESENT")
