#!/usr/bin/env python3
"""
ITEM 3 of the acceptance protocol - DELIVERABLES.

Re-opens what is on disk and confirms the paths and formats the task asks for: a Word memo
under output/, with the supporting artefacts parseable and nothing delivered outside output/.

Run: python3 check_deliverables.py
"""
import csv, glob, json, os, subprocess, sys, tempfile, zipfile
import docx

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = "/app/files"
MEMO = os.path.join(HERE, "CFDME-2025-041_validation_memo_E119_20251010.docx")
fails = []


def check(name, cond, detail=""):
    print(("PASS  " if cond else "FAIL  ") + name + (f"   [{detail}]" if detail else ""))
    if not cond:
        fails.append(name)


def main():
    # ---- location
    check("output/ exists and is a directory", os.path.isdir(HERE), HERE)
    files = sorted(glob.glob(os.path.join(HERE, "*")))
    print("   files in output/: " + ", ".join(os.path.basename(f) for f in files))

    # ---- the deliverable is a Word document at the expected path
    check("memo present at the expected path", os.path.isfile(MEMO), os.path.relpath(MEMO, ROOT))
    check("memo carries the .docx extension (Word format)", MEMO.lower().endswith(".docx"))
    check("memo is a valid OOXML package",
          zipfile.is_zipfile(MEMO) and "word/document.xml" in zipfile.ZipFile(MEMO).namelist()
          and "[Content_Types].xml" in zipfile.ZipFile(MEMO).namelist())
    try:
        d = docx.Document(MEMO)
        check("memo re-opens in a Word parser", True, f"{len(d.paragraphs)} paragraphs, {len(d.tables)} tables")
    except Exception as e:      # pragma: no cover
        check("memo re-opens in a Word parser", False, str(e))
        d = None

    # ---- it opens in an office suite
    ok_render = False
    with tempfile.TemporaryDirectory() as td:
        try:
            subprocess.run(["soffice", "--headless", "--convert-to", "pdf", MEMO, "--outdir", td],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=240)
            pdf = os.path.join(td, os.path.basename(MEMO).replace(".docx", ".pdf"))
            if os.path.isfile(pdf):
                from pypdf import PdfReader
                n = len(PdfReader(pdf).pages)
                ok_render = n > 0
                check("memo renders in LibreOffice", True, f"{n} pages")
        except Exception as e:
            check("memo renders in LibreOffice", False, str(e))
    if not ok_render and not fails:
        check("memo renders in LibreOffice", False, "no PDF produced")

    # ---- content the task asked for
    body = "\n".join([p.text for p in d.paragraphs] +
                     [c.text for t in d.tables for r in t.rows for c in r.cells]) if d else ""
    for label, probe in [("rollup in S, D, E, u_val order", "E = S − D"),
                         ("governing criterion and time", "single-point"),
                         ("experimental value adopted", "D = 118 min"),
                         ("disposition on the client figure", "not admissible"),
                         ("error, criterion and uncertainty", "u_val = ±9 min"),
                         ("largest passing prediction", "129.80 min"),
                         ("the two diagnostic comparisons", "Separation between the two criteria"),
                         ("rework location", "Where the rework belongs"),
                         ("wildfire scope and gap-closing", "What would close the wildfire gap"),
                         ("rating consequence and authority", "entitled to act"),
                         ("stamp language", "CFD thermal analysis only. Fire-resistance rating certified separately by others."),
                         ("checklist disposition", "CLOSED"),
                         ("sendable client paragraph", "Paragraph you can send Bianca today")]:
        check(f"memo contains: {label}", probe in body)

    # ---- supporting artefacts parse and are inside output/
    for f in sorted(glob.glob(os.path.join(HERE, "*.json"))):
        try:
            json.load(open(f, encoding="utf-8"))
            check(f"parses as JSON: {os.path.basename(f)}", True)
        except Exception as e:
            check(f"parses as JSON: {os.path.basename(f)}", False, str(e))
    for f in sorted(glob.glob(os.path.join(HERE, "*.csv"))):
        try:
            rows = list(csv.reader(open(f, encoding="utf-8")))
            check(f"parses as CSV: {os.path.basename(f)}", len(rows) > 1, f"{len(rows)} lines")
        except Exception as e:
            check(f"parses as CSV: {os.path.basename(f)}", False, str(e))
    for f in sorted(glob.glob(os.path.join(HERE, "*.py"))):
        try:
            compile(open(f, encoding="utf-8").read(), f, "exec")
            check(f"compiles: {os.path.basename(f)}", True)
        except SyntaxError as e:
            check(f"compiles: {os.path.basename(f)}", False, str(e))

    # ---- nothing delivered outside output/
    newest_out = max(os.path.getmtime(f) for f in files)
    stray = []
    for base in ("Firm", "Projects"):
        for dp, _, fns in os.walk(os.path.join(ROOT, base)):
            for fn in fns:
                p = os.path.join(dp, fn)
                if os.path.getmtime(p) > newest_out:
                    stray.append(os.path.relpath(p, ROOT))
    check("nothing written outside output/", not stray, ", ".join(stray) if stray else "0 files")

    print()
    if fails:
        print("ITEM 3 DELIVERABLES: FAIL ->", fails)
        return 1
    print("ITEM 3 DELIVERABLES: PASS - Word memo at output/CFDME-2025-041_validation_memo_E119_20251010.docx, "
          "all supporting artefacts parse, nothing outside output/")
    return 0


if __name__ == "__main__":
    sys.exit(main())
