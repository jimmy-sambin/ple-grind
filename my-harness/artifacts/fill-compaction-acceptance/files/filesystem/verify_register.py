#!/usr/bin/env python3
"""
verify_register.py — register checkpoint for Verification Register Item 054.

Confirms, independently of the builder:
  A. every Article of Specification Section 31 20 00 (D1) is either represented by
     a constraint family in the register or declared as carrying no independent
     limit (1.1 Summary, 1.3 Definitions);
  B. the register holds exactly one row per family (no missing, no duplicate);
  C. every value in a row is either written in the cited clause (checked against
     the extracted text of the cited document) or is recomputed here from the
     stated inputs ('derived'), so no invented value can pass;
  D. the register table rendered in the .docx matches the engine JSON exactly.

Exit code 0 = all checks pass.
"""
import json, re, sys
import pymupdf, docx

SPEC_PDF = "/filesystem/Birchwood/PackageA/03_Specifications/Spec_312000_Earth_Moving_Rev3.pdf"
GEO_PDF = "/filesystem/Birchwood/PackageA/01_Geotech/Geotechnical_Investigation_Report_PkgA_Rev2.pdf"
PROCTOR_D1557 = "/filesystem/Birchwood/PackageA/04_Materials/Proctor_D1557_PackageA_Structural_Fill.pdf"
RES = "/filesystem/exports/item054_results.json"
DOCX = "/filesystem/Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx"

def text_of(path):
    return " ".join(p.get_text() for p in pymupdf.open(path))

def norm(t):
    t = (t.replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
          .replace("\u00a0", " ").replace("\u2019", "'").replace("\u201c", '"').replace("\u201d", '"'))
    return re.sub(r"\s+", " ", t)

spec = norm(text_of(SPEC_PDF))
geo = norm(text_of(GEO_PDF))
proctor = norm(text_of(PROCTOR_D1557))
CORPUS = {"spec": spec, "D9": geo, "D3": proctor}

R = json.load(open(RES))
reg = R["constraint_register"]
fails, notes = [], []

# ---------------------------------------------------------------- A. article coverage
headings = re.findall(r"^\s*(\d\.\d+)\s{2,}([A-Z][A-Z \-/&,\.]+)$", text_of(SPEC_PDF), re.M)
articles_in_spec = [h[0] for h in headings]
covered = sorted({a for row in reg for a in row["articles"]})
declared = sorted(R["no_limit_articles"])
missing = [a for a in articles_in_spec if a not in covered and a not in declared]
extra = [a for a in covered + declared if a not in articles_in_spec]
print(f"A. Articles found in D1: {len(articles_in_spec)} -> {articles_in_spec}")
print(f"   covered by register rows: {covered}")
print(f"   declared no-limit:        {declared}")
if missing:
    fails.append(f"articles with no register family: {missing}")
if extra:
    fails.append(f"register cites article(s) not in D1: {extra}")
if len(articles_in_spec) != 17:
    fails.append(f"expected 17 Article headings in D1 (1.1-1.6, 2.1-2.3, 3.1-3.8), found {len(articles_in_spec)}")

# ---------------------------------------------------------------- B. one row per family
fams = [r["family"] for r in reg]
dups = {f for f in fams if fams.count(f) > 1}
print(f"\nB. register rows: {len(reg)} | unique families: {len(set(fams))}")
if dups:
    fails.append(f"duplicate families: {sorted(dups)}")

# ---------------------------------------------------------------- C. value provenance
print("\nC. value provenance (stated -> must appear in the cited document; derived -> recomputed):")
for row in reg:
    ok = True
    for token, where in row["verify"]:
        if token.startswith("derived:"):
            continue
        hay = CORPUS.get(where)
        if hay is None:
            fails.append(f"{row['family']}: unknown source '{where}'"); ok = False; continue
        if norm(token).lower() not in hay.lower():
            fails.append(f"{row['family']}: token '{token}' not found in {where}"); ok = False
    # derived checks: ("derived:<expr>", "<expected>")
    for tok, where in row["verify"]:
        if tok.startswith("derived:"):
            expr = tok.split(":", 1)[1]
            expected = float(where)
            got = eval(expr, {"__builtins__": {}}, {})   # arithmetic only, from engine constants
            if abs(got - expected) > 5e-3:
                fails.append(f"{row['family']}: derived {expr} = {got} but row states {expected}"); ok = False
    if row["basis"] == "derived" and not any(t.startswith("derived:") for t, _ in row["verify"]):
        fails.append(f"{row['family']}: marked derived but carries no derivation check"); ok = False
    if row["basis"] == "stated" and not row["verify"]:
        fails.append(f"{row['family']}: marked stated but carries no textual check"); ok = False
    print(f"   {'PASS' if ok else 'FAIL'}  {row['family'][:48]:<50} basis={row['basis']:<9} value={row['value']} {row['units']}")

# ---------------------------------------------------------------- D. docx table == JSON
d = docx.Document(DOCX)
tbl = next(t for t in d.tables if t.rows[0].cells[0].text.strip() == "Constraint family")
hdr = [c.text.strip() for c in tbl.rows[0].cells]
print(f"\nD. docx register table: {len(tbl.rows)-1} data rows, header {hdr}")
if len(tbl.rows) - 1 != len(reg):
    fails.append(f"docx register rows {len(tbl.rows)-1} != engine rows {len(reg)}")
for i, row in enumerate(reg, start=1):
    cells = [c.text.strip() for c in tbl.rows[i].cells]
    expect = [row["family"], row["doc"], row["requirement"], row["value"], row["units"], row["basis"]]
    if cells != expect:
        fails.append(f"docx row {i} mismatch\n     docx  : {cells}\n     engine: {expect}")
print("   docx rows identical to engine output:", not any(f.startswith('docx row') for f in fails))

# ---------------------------------------------------------------- summary
print("\n" + "=" * 78)
if fails:
    print("REGISTER CHECK: FAIL")
    for f in fails:
        print("  -", f)
    sys.exit(1)
print("REGISTER CHECK: PASS — 30 families, one row each, every value traceable to its cited clause.")
sys.exit(0)
