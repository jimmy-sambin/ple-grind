#!/usr/bin/env python3
"""
verify_values.py — AGREEMENT check.

Every number that appears in the delivered note must be traceable to
results.json, which is produced by calc_engine.py.  Numbers that are quoted
from project documents rather than derived are carried in results.json
"provenance" with their source.

Run:  python3 verify_values.py        (exit 0 = pass, 1 = orphans found)
"""
import json
import os
import re
import sys
import docx

HERE = os.path.dirname(os.path.abspath(__file__))
DOC = "/filesystem/CFDME-2025-041_resolution_note_revA.docx"
R = json.load(open(os.path.join(HERE, "results.json")))

# ---------------------------------------------------------------- build allow
allowed = set()


def add_number(x):
    if isinstance(x, bool):
        return
    if isinstance(x, (int, float)):
        for scaled in (abs(x), abs(x) * 1000.0, abs(x) / 1000.0,
                       abs(x) * 1e6, abs(x) / 1e6):
            add_number_raw(scaled)
        add_number_raw(x)
        add_number_raw(-x) if x else None
        return
    if isinstance(x, str):
        pass


def add_number_raw(x):
    if isinstance(x, (int, float)):
        allowed.add(f"{x:.2e}".split("e")[0])
        for dp in range(0, 6):
            s = f"{x:.{dp}f}"
            allowed.add(s)
            allowed.add(s.replace(",", ""))
            if abs(x) >= 1000:
                allowed.add(f"{x:,.{dp}f}")
        g = f"{x:g}"
        allowed.add(g)
        allowed.add(g.replace(",", ""))
        allowed.add(str(int(x)) if float(x).is_integer() else g)
        allowed.add(f"{x:.2e}")
        allowed.add(f"{x:.1e}")


def walk(node):
    if isinstance(node, dict):
        for k, v in node.items():
            walk(v)
    elif isinstance(node, (list, tuple)):
        for v in node:
            walk(v)
    elif isinstance(node, (int, float)):
        add_number(node)
    elif isinstance(node, str):
        for tok in re.findall(r"\d[\d,]*\.?\d*", node):
            t = tok.replace(",", "")
            try:
                add_number(float(t))
            except ValueError:
                pass


walk(R)
allowed = {a.replace(",", "") for a in allowed}
print(f"allowed numeric forms built from results.json: {len(allowed):,}")

# ------------------------------------------------------------------ read note
d = docx.Document(DOC)
chunks = [p.text for p in d.paragraphs]
for t in d.tables:
    for row in t.rows:
        for c in row.cells:
            chunks.append(c.text)
text = "\n".join(chunks)
text_flat = " ".join(c.replace("\n", " ") for c in chunks)   # cells joined with a space

# strip things that are not engineering values: dates, clause numbers, headings,
# grid/level labels, revision tags, model names
scrub = [
    (r"\b\d{1,2}/\d{1,2}/\d{2,4}\b", " "),                       # 10/20/2025
    (r"(?<![\d.])\b\d{1,2}/\d{1,2}\b(?![\d.])", " "),           # 10/06 (not part of 0.7/0.175)
    (r"\b\d{1,2} (?:October|November|December) \d{4}\b", " "),
    (r"\b20\d\d\b", " "),                             # years
    (r"§\s?\d+(?:\.\d+)*", " "),                      # §5.1, §26.10
    (r"\bSOW\s?§[\d.]+", " "),
    (r"\b(?:GRID|L|P|Q)\s?\d+\b", " "),               # GRID 3, level L5
    (r"\b(?:C\d\d)\b", " "),                          # register ids
    (r"\b(?:Table|Annex|Section)\s?\d+\b", " "),
    (r"\bv?\d+\.\d+\.\d+\b", " "),                    # versions
    (r"(?m)^\d+(?:\.\d+)?\.\s+", " "),                # "1.  Bottom line"
    (r"\b(?:rev)\s?[A-Z]\b", " "),
    (r"\b\d+-\d{2}\b", " "),                          # ASCE 7-22
    (r"#\d+", " "),                                  # PE numbers
    (r"\b(?:ASCE|ASME|ASTM|E119|CFDME|QA|VS|MR|DWA|OAS|WUI|PE|AZ|LES|GCI)\b", " "),
    (r"\b\d{4}-\d{4}\b", " "),                        # project numbers
    (r"\b\d{3}-[A-Z]\b", " "),
]
clean = text
for pat, repl in scrub:
    clean = re.sub(pat, repl, clean)

orphans = []
for m in re.finditer(r"\d[\d,]*\.?\d*", clean):
    tok = m.group(0).rstrip(".,;:")
    norm = tok.replace(",", "")
    if norm in allowed:
        continue
    try:
        if f"{float(norm):g}" in allowed:
            continue
    except ValueError:
        pass
    ctx = clean[max(0, m.start() - 55):m.end() + 45].replace("\n", " ")
    orphans.append((tok, ctx))

print(f"numeric tokens checked: {len(re.findall(r'[0-9]', clean))} digits, "
      f"orphans: {len(orphans)}")
if orphans:
    print("\nUNTRACEABLE VALUES (document -> not in results.json):")
    seen = set()
    for tok, ctx in orphans:
        if tok in seen:
            continue
        seen.add(tok)
        print(f"  {tok!r:>12}  …{ctx}…")
    sys.exit(1)
# ------------------------------------------------- exact-match spot checks
# the headline engineering values, rendered exactly as the note must carry them
v, D, idx, pope, prod, study, band = (R["verdict"], R["D_star"], R["index"],
                                      R["pope"], R["production_mesh"],
                                      R["study_grids"], R["band"])
checks = [
    ("index as reported", f"{v['index_reported_rounded']}"),
    ("D* printed", f"{D['printed_m']:.2f} m"),
    ("D* recomputed", f"{D['recomputed_from_report_ambient_m']:.2f} m"),
    ("D* site", f"{D['site_35C_dry_m']:.2f} m"),
    ("dx background", f"{study['FINE']['bg_dx_m']:.2f} m"),
    ("dx fire zone", f"{study['FINE']['fire_zone_dx_m']:.4f}".rstrip("0").rstrip(".") + " m"),
    ("dx plume box", f"{prod['plume_box_dx_m']:.2f} m"),
    ("index at background", f"{idx['dx_0p50_m']:.2f}"),
    ("index in region", f"{idx['dx_0p125_m']:.2f}"),
    ("index plume box", f"{idx['dx_0p25_m']:.2f}"),
    ("index background, site D*", f"{idx['dx_0p50_m_site35']:.2f}"),
    ("index plume box, site D*", f"{idx['dx_0p25_m_site35']:.2f}"),
    ("index fire zone, site D*", f"{idx['dx_0p125_m_site35']:.2f}"),
    ("Pope fraction", f"{pope['k_res_frac']*100:.1f} %"),
    ("Pope minimum", f"{pope['minimum']*100:.1f} %"),
    ("cycles in window", f"{v['cycles_in_window']:.1f}"),
    ("probe above source", f"{pope['probe_dist_to_source_m']:.2f} m"),
    ("probe AGL", f"{v['probe_z_agl_m']:.2f} m"),
    ("band window (cell size)", f"{band['dx_needed_min_m']:.2f}\u2013"
                              f"{band['dx_needed_max_m']:.2f} m"),
    ("rho.T report", f"{D['ambient_used']['rhoT']:.2f}"),
    ("rho.T site", f"{D['site_cases']['35C']['rho_site_dry__rhoT']:.2f}"),
    ("site pressure", f"{D['p_site_Pa']/1000:.2f} kPa"),
    ("production cells", f"{prod['cells']:,}"),
    ("HRR", f"{R['source_term']['Q_dot_used_W']/1e6:.1f} MW"),
    ("Q from chain", f"{R['source_term']['Q_dot_from_chain_W']/1e6:.2f} MW"),
    ("Byram printed", "10,040 kW/m"),
    ("fine study cells", f"{R['provenance']['study_fine_cells']['value']:,}"),
]
missing = [(lab, val) for lab, val in checks if val not in text and val not in text_flat]
if missing:
    print("\nEXACT-MATCH FAILURES:")
    for lab, val in missing:
        print(f"  {lab:28s} expected {val!r} in the note — not found")
    sys.exit(1)
print(f"exact-match spot checks passed: {len(checks)} headline values")

print("\nAGREEMENT: every numeric value in the note traces to results.json")
print(f"AGREEMENT: {len(checks)} headline values match the engine output exactly")
