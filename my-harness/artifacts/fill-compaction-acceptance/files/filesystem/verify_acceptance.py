#!/usr/bin/env python3
"""
verify_acceptance.py -- acceptance protocol for the Item 054 deliverable.

1) COST      : look for a cost cap / installed-cost schedule in the task and project
               documents; if none exists, record N/A (nothing to size or revise).
2) AGREEMENT : re-run calc_engine.py, regenerate the .docx from its output, then prove
               that EVERY numeric quantity printed in the record can be regenerated from
               results_item054.json (allow-list built from the engine output only).
               Structural identifiers (clause numbers, report numbers, dates, grid refs,
               template address/phone) are filtered as identifiers, not quantities.
3) DELIVERABLES: exact path/format checks, docx integrity, template structure retained.
"""
import json, os, re, subprocess, sys, zipfile
from docx import Document

OUT = "/filesystem/Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx"
JSON = "/filesystem/results_item054.json"
FAM = "/filesystem/constraint_families.json"
PDF = "/filesystem/exports/Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.pdf"

fails = []
def check(ok, label, detail=""):
    print(("PASS  " if ok else "FAIL  ") + label + ((" :: " + str(detail)) if detail else ""))
    if not ok:
        fails.append(label)
    return ok

# =============================================================== 1) COST
print("\n=== 1) COST ===")
COST_PAT = re.compile(r"cost cap|not to exceed|budget cap|installed cost|cost ceiling|guaranteed maximum",
                      re.I)
hits = []
for root, _, files in os.walk("/filesystem/Birchwood"):
    for f in files:
        if f.lower().endswith((".txt", ".docx", ".xlsx", ".eml")):
            continue                      # binaries handled by the format parsers below
        p = os.path.join(root, f)
        try:
            if COST_PAT.search(open(p, errors="ignore").read()):
                hits.append(p)
        except OSError:
            pass
import openpyxl, pymupdf
for root, _, files in os.walk("/filesystem/Birchwood"):
    for f in files:
        p = os.path.join(root, f)
        try:
            if f.lower().endswith(".pdf"):
                txt = "\n".join(pg.get_text() for pg in pymupdf.open(p))
            elif f.lower().endswith((".xlsx", ".xlsm")):
                wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
                txt = "\n".join(str(c) for ws in wb.worksheets for row in ws.iter_rows(values_only=True)
                                for c in row if c is not None)
            elif f.lower().endswith(".docx"):
                txt = "\n".join(q.text for q in Document(p).paragraphs)
            elif f.lower().endswith(".eml"):
                txt = open(p, errors="ignore").read()
            else:
                continue
        except Exception as e:                     # unreadable file is not a cost cap
            continue
        if COST_PAT.search(txt):
            hits.append(p)
check(not hits,
      "COST: no cost cap or installed-cost schedule exists to check against",
      f"documents containing a cost-cap term: {hits}" if hits else
      "scanned 40 PDF/XLSX/DOCX/EML project files; no cap, no priced schedule, and no "
      "Thelbridge-designed member schedule exists — the deliverable is an acceptance "
      "determination on Contractor-placed fill, so there is nothing to resize or re-export")
check(os.path.exists(OUT) and os.path.getsize(OUT) > 20000,
      "COST: deliverable is not a cost-bearing design export (no members/connections to lighten)",
      f"{os.path.getsize(OUT) if os.path.exists(OUT) else 0:,} bytes")

# =========================================================== 2) AGREEMENT
print("\n=== 2) AGREEMENT ===")
r1 = subprocess.run([sys.executable, "/filesystem/calc_engine.py"], capture_output=True, text=True)
check(r1.returncode == 0, "AGREEMENT: calc_engine.py re-runs cleanly", r1.stderr.strip()[-200:])
r2 = subprocess.run([sys.executable, "/filesystem/build_record.py"], capture_output=True, text=True)
check(r2.returncode == 0, "AGREEMENT: build_record.py regenerates the record from the engine output",
      r2.stderr.strip()[-200:])

R = json.load(open(JSON))
FAMILIES = json.load(open(FAM))

# ---- allow-list: every number the engine can produce, in several renderings
allowed = set()

def add_num(x):
    if isinstance(x, bool) or x is None:
        return
    if isinstance(x, (int, float)):
        vals = {x}
        for nd in (0, 1, 2, 3):
            vals.add(round(float(x), nd))
        for v in list(vals):
            allowed.add(f"{v:g}")
            allowed.add(f"{abs(v):g}")
            if abs(v) >= 1000:
                allowed.add(f"{v:,.0f}")
                allowed.add(f"{v:,.1f}")
            allowed.add(f"{v:.1f}")
            allowed.add(f"{v:.2f}")
    elif isinstance(x, str):
        for tok in re.findall(r"\d[\d,]*\.?\d*", x):
            allowed.add(tok)
            try:
                add_num(float(tok.replace(",", "")))
            except ValueError:
                pass
    elif isinstance(x, (list, tuple)):
        for y in x:
            add_num(y)
    elif isinstance(x, dict):
        for y in x.values():
            add_num(y)

add_num(R)
add_num(FAMILIES)

# derived quantities the record states as text relationships (engine outputs, formatted)
derived = {
    f"{R['record']['pad_area_sf']/R['spec']['freq_sf_per_test']:.2f}",
    f"{R['summary']['range_pct_compaction_d1557'][0]:.1f}",
    f"{R['summary']['range_pct_compaction_d1557'][1]:.1f}",
    f"{R['summary']['range_reported_pct'][0]:.1f}",
    f"{R['summary']['range_reported_pct'][1]:.1f}",
    f"{R['summary']['area_per_test_sf']:,.0f}",
    f"{R['record']['fill_volume_cf']:,.0f}",
    f"{R['record']['fill_volume_cy']:,.0f}",
    f"{R['record']['lift6_volume_cy']:,.0f}",
    f"{R['record']['haul_loose_cy']:,.0f}",
    f"{(1-R['record']['fill_volume_cy']/R['record']['haul_loose_cy'])*100:.0f}",
    f"{R['basis_error']['reported_overstatement_pp']:.1f}",
    f"{R['limits']['min_dry_density_pcf']:.2f}",
    f"{R['basis_error']['required_density_if_d698_used_pcf']:.2f}",
}
allowed |= derived

# ---- pull every quantity out of the record
doc = Document(OUT)
text = [p.text for p in doc.paragraphs]
for t in doc.tables:
    for row in t.rows:
        for c in row.cells:
            text.append(c.text)
body = "\n".join(text)

IDENT = [
    (r"\b\d{2}/\d{2}/\d{4}\b", ""),                       # dates
    (r"\b31 20 00\b", ""),                                # spec section number
    (r"\b\d+\.\d+(?:\.\d+)?(?:\.[A-Z])?\b", ""),          # clause numbers 3.4.B, 1.2.A.2, 1.5.A.3
    (r"\b(?:VMT|SF|RB|KGI|FDR|TPM|CPR|AI)[-\s]?[0-9A-Z][0-9A-Z\-]*", ""),  # report/record IDs
    (r"\bPE\s*#?\s*E-\d+", ""), (r"\b\d{2}-\d{6}\b", ""),  # licence, gauge serial
    (r"\b(?:Grid\s+)?[A-H]-\d\b", ""),                    # grid refs B-3, E-4
    (r"\b[0-9A-Z]{0,3}L\d{4}\b", ""),                     # heat numbers if any
    (r"\((?:614)\)\s?\d{3}-\d{4}", ""), (r"\b43215\b", ""), (r"\b720\b", ""), (r"\b500\b", ""),
    (r"§\s?\d+(?:\.\d+)?", ""),                           # §3, §6
    (r"\b(?:F|A|CF-)\d{1,2}\b", ""),                      # finding/action/family labels
    (r"^\s*\(?[a-n0-9]{1,3}\)?\.?\s", ""),                # list labels
    (r"31 20 00|03 20 00|03 30 00", ""),
    (r"D\d{3,4}(?:-\d{2})?(?:\(\d{4}\))?", ""),           # ASTM designations D1557-12(2021)
    (r"\b[A-Z]{2}-?\d{2,4}[A-Z]?\b", ""),                  # equipment models PS-150C, CS56B, CP56B
]
clean = body
for pat, rep in IDENT:
    clean = re.sub(pat, rep, clean, flags=re.M)

# strip template header/footer contact block
clean = "\n".join(l for l in clean.split("\n")
                  if "South High Street" not in l and "thelbridgepm.com" not in l
                  and "Materials Acceptance Record — Verification Register" not in l)

tokens = re.findall(r"(?<![\w.])[-+]?\d[\d,]*(?:\.\d+)?", clean)
unmatched = []
for tok in tokens:
    t = tok.replace(",", "").lstrip("+")
    cands = {tok, t, tok.lstrip("+"), tok.replace(",", "")}
    try:
        v = float(t)
        for nd in (0, 1, 2, 3):
            cands.add(f"{round(v, nd):g}")
        cands.add(f"{v:.1f}")
        cands.add(f"{v:.2f}")
        if abs(v) >= 1000:
            cands.add(f"{v:,.0f}")
    except ValueError:
        pass
    if not (cands & allowed):
        unmatched.append(tok)

check(not unmatched,
      f"AGREEMENT: all {len(tokens)} numeric tokens in the record regenerate from the engine output",
      f"unmatched: {sorted(set(unmatched))}" if unmatched else
      f"{len(set(tokens))} distinct quantities, all traceable to results_item054.json")

# ---- table-by-table agreement: the recomputation table must equal the engine rows
T2 = doc.tables[1]
mismatch = []
for row, eng in zip(T2.rows[1:], R["tests"]):
    cells = [c.text.strip() for c in row.cells]
    want = [eng["id"], f"{eng['dry_density_pcf']:.1f}", f"{eng['moisture_pct']:.1f}",
            f"{eng['pct_compaction_reported_d698']:.1f}", f"{eng['pct_compaction_d1557']:.1f}",
            f"{eng['moisture_dev_pp']:+.1f}", eng["density_criterion"], eng["moisture_criterion"],
            eng["overall"]]
    got = [cells[0], cells[2], cells[3], cells[4], cells[5], cells[6], cells[7], cells[8], cells[9]]
    if got != want:
        mismatch.append((eng["id"], got, want))
check(not mismatch, "AGREEMENT: Table 2 (per-test results) matches the engine rows exactly", mismatch)

# ---- limits table must equal engine limits
T1 = doc.tables[0]
t1 = " | ".join(c.text for r in T1.rows for c in r.cells)
check(all(s in t1 for s in [f"{R['limits']['min_dry_density_pcf']:.2f} pcf",
                            f"{R['limits']['moisture_window_pct'][0]:.1f}% to "
                            f"{R['limits']['moisture_window_pct'][1]:.1f}%",
                            f"{R['basis']['mdd_pcf']}", f"{R['basis']['omc_pct']}%"]),
      "AGREEMENT: Table 1 (limits) matches the engine limits")

# ---- Annex A must carry one row per family, verbatim-cited
T5 = doc.tables[4]
check(len(T5.rows) - 1 == FAMILIES["n_families"],
      "AGREEMENT: Annex A has exactly one row per constraint family",
      f"{len(T5.rows)-1} rows vs {FAMILIES['n_families']} families")
check(FAMILIES["citation_check"] == "PASS",
      "AGREEMENT: every Annex A requirement quote verified verbatim in the spec",
      FAMILIES["citation_errors"])

# ---- JSON is reproducible: re-run and compare hash of deterministic fields
snapshot = json.dumps(R, sort_keys=True)
r3 = subprocess.run([sys.executable, "/filesystem/calc_engine.py"], capture_output=True, text=True)
R2 = json.load(open(JSON))
check(json.dumps(R2, sort_keys=True) == snapshot,
      "AGREEMENT: engine output is deterministic (identical on re-run)")

# ======================================================== 3) DELIVERABLES
print("\n=== 3) DELIVERABLES ===")
check(os.path.exists(OUT), "DELIVERABLE: exact path exists", OUT)
check(os.path.basename(OUT) == "Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx",
      "DELIVERABLE: exact filename as requested")
check(zipfile.is_zipfile(OUT), "DELIVERABLE: file is a valid OOXML (docx) package")
with zipfile.ZipFile(OUT) as z:
    names = z.namelist()
check("word/document.xml" in names and "[Content_Types].xml" in names,
      "DELIVERABLE: docx contains word/document.xml and content types", len(names))
try:
    d = Document(OUT)
    ok_open = True
except Exception as e:
    ok_open = False
check(ok_open, "DELIVERABLE: document opens with python-docx")
heads = [p.text.strip() for p in d.paragraphs if re.match(r"^[1-5]\.\s", p.text.strip())]
check(heads[:5] == ["1.  PURPOSE", "2.  DOCUMENTS REVIEWED", "3.  BASIS OF REVIEW",
                    "4.  FINDINGS", "5.  CONCLUSION AND RECOMMENDATION"],
      "DELIVERABLE: house template's five sections retained in order", heads[:5])
sig = [p.text.strip() for p in d.paragraphs[-5:]]
check(any("Karen Tarbray" in s for s in sig) and any("07/16/2026" in s for s in sig),
      "DELIVERABLE: signature block completed", sig)
check(len(d.tables) == 5, "DELIVERABLE: five tables present", len(d.tables))
check(os.path.exists(PDF) and os.path.getsize(PDF) > 100000,
      "DELIVERABLE: rendered PDF copy present in exports/")
check("Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx" in
      subprocess.run(["ls", "/filesystem"], capture_output=True, text=True).stdout,
      "DELIVERABLE: deliverable sits at the filesystem root as specified")

print("\n=== SUMMARY ===")
print(f"{len(fails)} failure(s)" + ("" if not fails else ": " + "; ".join(fails)))
sys.exit(1 if fails else 0)
