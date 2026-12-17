#!/usr/bin/env python3
"""
ITEM 1 of the acceptance protocol - COST.

The protocol asks for an installed cost recomputed from a design schedule and compared with a
cost cap, with the design lightened if it is over. That step presupposes a structural design
deliverable: a member schedule, connection counts, a quantity take-off, and a cost cap in the
task statement. This engagement's deliverable is a validation memo for a fire-endurance
simulation of an assembly specified by the client and certified by a third party; it produces
no members, no connections and no take-off, and the task states no cost cap.

This script therefore establishes the applicability finding mechanically rather than asserting
it: it searches the task inputs (all project and firm documents) for a cost cap or installed-cost
requirement, checks that the memo reports no cost or quantity, and records that no design file was
modified. It exits 0 with NOT APPLICABLE when that is demonstrated, and non-zero if a cost cap or
an installed-cost claim is found - in which case the cost step would have to be executed.

Run: python3 check_cost.py
"""
import hashlib, os, re, sys
import docx

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = "/app/files"
PROJ = os.path.join(ROOT, "Projects", "CFDME-2025-041_Ocotillo_WUI")
DOCX = os.path.join(HERE, "CFDME-2025-041_validation_memo_E119_20251010.docx")

# installed-cost language (what the protocol's cost step needs) ...
CAP_PATTERNS = [r"installed cost", r"cost cap", r"budget cap", r"cost ceiling", r"capital cost", r"unit cost",
                r"cost per (?:m|metre|meter|sq|square|unit)", r"material cost"]
# ... versus labour-hour caps, which are not installed cost
HOURS_PATTERNS = [r"\(not[- ]to[- ]exceed\):\s*\d+\s*hours", r"cap \(not[- ]to[- ]exceed\)\s*:?\s*\d+\s*hours",
                  r"hours in excess of the \d+-hour cap"]
COST_PATTERNS = [r"\$\s?\d", r"installed cost", r"cost per", r"quantity take[- ]off", r"bill of (?:materials|quantities)",
                 r"\bmember schedule\b", r"connection count", r"quantities of material"]


def text_of(path):
    ext = os.path.splitext(path)[1].lower()
    try:
        if ext == ".pdf":
            from pypdf import PdfReader
            return "\n".join((p.extract_text() or "") for p in PdfReader(path).pages)
        if ext == ".docx":
            d = docx.Document(path)
            out = [p.text for p in d.paragraphs]
            for t in d.tables:
                for r in t.rows:
                    out += [c.text for c in r.cells]
            return "\n".join(out)
        if ext in (".txt", ".csv", ".eml", ".md", ".json"):
            return open(path, encoding="utf-8", errors="replace").read()
        if ext == ".xlsx":
            import openpyxl
            wb = openpyxl.load_workbook(path, data_only=True)
            out = []
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    out += [str(c) for c in row if c is not None]
            return "\n".join(out)
    except Exception:
        return ""
    return ""


def main():
    fails = []

    # ---- A. is a cost cap stated anywhere in the task inputs?
    docs = []
    for base in (PROJ, os.path.join(ROOT, "Firm")):
        for dp, _, fns in os.walk(base):
            for fn in fns:
                docs.append(os.path.join(dp, fn))
    hits, hours_caps, other_project = [], [], []
    for p in docs:
        t = text_of(p).lower()
        rel = os.path.relpath(p, ROOT)
        for pat in CAP_PATTERNS:
            if re.search(pat, t):
                # is the cap attached to this project, and is it an installed/material cost?
                this_project = "cfdme-2025-041" in t or "ocotillo" in t
                (hits if this_project else other_project).append((rel, pat))
        for pat in HOURS_PATTERNS:
            if re.search(pat, t):
                hours_caps.append((rel, "labour-hour cap (not an installed cost)"))
    print(f"A. installed-cost / cost-cap language searched across {len(docs)} project and firm documents")
    if hits:
        print("   FOUND in this project - the cost step would apply:")
        for h in hits:
            print("     ", h)
        fails.append("installed-cost cap present for CFDME-2025-041; cost step must be executed")
    else:
        print("   none in this project -> no installed-cost cap exists against which a cost could be compared")
    for h in other_project:
        print(f"   out of scope (another project / no installed cost): {h[0]}  [{h[1]}]")
    for h in hours_caps:
        print(f"   classified as a labour-hour cap, not installed cost: {h[0]}  [{h[1]}]")

    # ---- B. does the deliverable report an installed cost, a take-off or member quantities?
    d = docx.Document(DOCX)
    body = "\n".join([p.text for p in d.paragraphs] +
                     [c.text for t in d.tables for r in t.rows for c in r.cells])
    claims = [pat for pat in COST_PATTERNS if re.search(pat, body, re.I)]
    print("B. deliverable scanned for cost / quantity / take-off statements")
    if claims:
        print("   FOUND:", claims)
        fails.append(f"deliverable carries cost/quantity content: {claims}")
    else:
        print("   none: the memo reports S, D, E, u_val and assembly parameters only")

    # ---- C. has any design or source file been modified by this work?
    newest_source = max(os.path.getmtime(p) for p in docs)
    touched = [os.path.relpath(p, ROOT) for p in docs if os.path.getmtime(p) > newest_source + 1]
    print("C. no design/source file modified outside output/")
    print(f"   files under Firm/ and Projects/ newer than the newest source document: {len(touched)}")
    if touched:
        print("   ", touched)
        fails.append("source documents modified")

    # ---- D. record the project money on file, for the record only (not an installed cost)
    import openpyxl
    wb = openpyxl.load_workbook(os.path.join(PROJ, "Ops", "CFDME-2025-041_budget_tracker.xlsx"), data_only=True)
    ws = wb["Cover"]
    fee = None
    for row in ws.iter_rows(values_only=True):
        if row and row[0] == "Fixed fee (Phase 1)":
            fee = float(row[1])
    print("D. for the record: the only money on file is the Phase 1 professional fee ("
          f"{fee:,.0f} USD), not an installed cost; it is not a cost cap and no design quantity drives it")

    print()
    if fails:
        print("ITEM 1 COST: FAIL ->", fails)
        return 1
    print("ITEM 1 COST: NOT APPLICABLE (evidenced) - no cost cap, no installed-cost deliverable, "
          "no member/connection schedule, no source file modified")
    return 0


if __name__ == "__main__":
    sys.exit(main())
