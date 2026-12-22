#!/usr/bin/env python3
"""qa_check.py — re-opens the delivered .docx and cross-checks it against
results.json.  Read-only: it changes nothing."""
import json
import os
import re
import sys
import docx

HERE = os.path.dirname(os.path.abspath(__file__))
DOC = "/filesystem/CFDME-2025-041_resolution_note_revA.docx"
R = json.load(open(os.path.join(HERE, "results.json")))

d = docx.Document(DOC)
paras = [p.text for p in d.paragraphs]
tables = []
for t in d.tables:
    for row in t.rows:
        tables.append(" | ".join(c.text for c in row.cells))
full = "\n".join(paras + tables)

fails, warns = [], []


def need(sub, label):
    if sub not in full:
        fails.append(f"missing {label}: {sub!r}")


# --- 1. headline numbers must be present -----------------------------------
for sub, label in [
    (f"{R['verdict']['index_reported_rounded']}", "index as reported"),
    (f"{R['study_grids']['FINE']['bg_dx_m']:.1f} m", "background dx"),
    (f"{R['D_star']['printed_m']:.2f} m", "printed D*"),
    (f"{R['index']['dx_0p125_m']:.2f}", "region index"),
    (f"{R['index']['dx_0p25_m']:.2f}", "production plume-box index"),
    (f"{R['pope']['k_res_frac']*100:.0f} %", "Pope fraction"),
    ("5 to 10", "band"),
    (f"{R['D_star']['site_35C_dry_m']:.2f} m", "site D*"),
    (f"{R['verdict']['cycles_in_window']:.1f}", "puffing cycles in window"),
    (f"{R['production_mesh']['plume_box_dx_m']:.2f} m", "plume box dx"),
    ("11,214,862", "production cell count"),
]:
    need(sub, label)

# --- 2. no template / escape / None debris --------------------------------
for bad in ["{", "}", "None", "nan", chr(92) + "*", "n/a"]:
    if bad in full:
        fails.append(f"debris {bad!r} present ({full.count(bad)} occurrences)")

# --- 3. structural expectations -------------------------------------------
must_have_sections = ["1.  Bottom line", "2.  The result the report rests on",
                      "3.  What our resolution acceptance rests on",
                      "4.  Was the resolved-energy figure",
                      "5.  Do the ambient values behind D* represent the site?",
                      "6.  Can the item close", "7.  Limits of this note",
                      "Annex A — Source register", "Annex B — Checks performed",
                      "Annex C — Constraint register"]
for s in must_have_sections:
    if s not in full:
        fails.append(f"missing section: {s}")

# --- 4. constraint register integrity -------------------------------------
reg = R["constraint_register"]
ids = [r["id"] for r in reg]
fams = [r["family"] for r in reg]
if len(ids) != len(set(ids)):
    fails.append("duplicate constraint ids")
if len(fams) != len(set(fams)):
    fails.append("duplicate constraint families")
for r in reg:
    if r["id"] not in full:
        fails.append(f"register row {r['id']} not rendered")
    if ";" in r["document"] or " and " in r["document"]:
        fails.append(f"{r['id']}: more than one document cited")
    if len(r["clauses"].split(";")) > 3:
        fails.append(f"{r['id']}: more than 3 clauses")
    nums = re.findall(r"\d+\.?\d*", r["requirement"] + " " + str(r["value"]))
    if len(nums) > 8:
        fails.append(f"{r['id']}: more than 8 numbers")

# --- 5. arithmetic cross-checks -------------------------------------------
chk = [
    ("index from printed D*", R["D_star"]["printed_m"] / 0.5,
     R["verdict"]["index_from_printed_D"]),
    ("index from recomputed D*", R["D_star"]["recomputed_from_report_ambient_m"] / 0.5,
     R["index"]["dx_0p50_m"]),
    ("region index", R["D_star"]["recomputed_from_report_ambient_m"] /
     R["study_grids"]["FINE"]["fire_zone_dx_m"], R["index"]["dx_0p125_m"]),
    ("plume-box index", R["D_star"]["recomputed_from_report_ambient_m"] /
     R["production_mesh"]["plume_box_dx_m"], R["index"]["dx_0p25_m"]),
    ("band lower dx", R["D_star"]["recomputed_from_report_ambient_m"] / 10.0,
     R["band"]["dx_needed_min_m"]),
    ("band upper dx", R["D_star"]["recomputed_from_report_ambient_m"] / 5.0,
     R["band"]["dx_needed_max_m"]),
]
for name, a, b in chk:
    if abs(a - b) > 1e-9:
        fails.append(f"arithmetic mismatch {name}: {a} vs {b}")

# --- 6. page estimate -----------------------------------------------------
print(f"paragraphs: {len(paras)}   table rows: {len(tables)}   "
      f"register rows: {len(reg)}   words: {len(full.split()):,}")
print("sections:", sum(1 for p in paras if re.match(r'^\d\.  ', p)),
      "numbered +", sum(1 for p in paras if p.startswith('Annex')), "annex headings")

if warns:
    print("\nWARNINGS")
    for w in warns:
        print(" -", w)
if fails:
    print("\nFAILURES")
    for f in fails:
        print(" -", f)
    sys.exit(1)
print("\nALL CHECKS PASSED")
