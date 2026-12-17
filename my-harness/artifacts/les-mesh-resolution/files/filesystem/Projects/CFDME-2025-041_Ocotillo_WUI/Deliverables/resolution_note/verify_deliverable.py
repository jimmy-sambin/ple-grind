#!/usr/bin/env python3
"""Independent check of the finished note against results.json. Read-only."""
import json, re
import docx
from docx.table import Table
from docx.text.paragraph import Paragraph

R = json.load(open("results.json"))
D = docx.Document("/filesystem/CFDME-2025-041_resolution_note_revA.docx")
paras, tables = [], []
for child in D.element.body.iterchildren():
    if child.tag.endswith('}p'):
        paras.append(Paragraph(child, D).text)
    elif child.tag.endswith('}tbl'):
        tables.append([[c.text.strip() for c in r.cells] for r in Table(child, D).rows])
full = "\n".join(paras) + "\n" + "\n".join("\n".join(" | ".join(r) for r in t) for t in tables)
words = len(full.split())

st = R["study_grids"]; prod = R["production_mesh"]; pope = R["pope"]
probe = R["probe"]; puff = R["puffing"]; band = R["band"]

checks = [
    ("index in the buoyancy-dominated region", f"{st['fine']['index_zone']:.1f}"),
    ("representative cell edge", f"{st['fine']['dx_zone']:.3f} m"),
    ("D* of record", f"{R['D_star_recorded_m']:.2f} m"),
    ("D* recomputed", f"{R['D_star_m']:.3f} m"),
    ("on-file background index", f"{R['reported_index']['index']:.2f}"),
    ("band floor", f"{band['lo']:.0f}"),
    ("band ceiling", f"{band['hi']:.0f}"),
    ("admissible dx lower", f"{band['dx_min_allowed']:.3f} m"),
    ("admissible dx upper", f"{band['dx_max_allowed']:.3f} m"),
    ("Pope fraction", f"{pope['fraction']*100:.0f} %"),
    ("Pope requirement", f"{pope['required']*100:.0f} %"),
    ("probe offset above source top", f"{probe['offset_m']:.2f} m"),
    ("probe elevation", f"{probe['z_m']:.2f} m"),
    ("puffing period", f"{puff['period_s']:.3f} s"),
    ("window in cycles", f"{puff['cycles_in_window']:.1f}"),
    ("production plume-box index", f"{prod['index_plumeBox']:.1f}"),
    ("production near-source index", f"{prod['index_nearSource']:.1f}"),
    ("medium-zone index", f"{st['medium']['index_zone']:.1f}"),
    ("coarse-zone index", f"{st['coarse']['index_zone']:.1f}"),
    ("elevation sensitivity D* range", f"{R['elevation_sensitivity']['700m']['D_star']:.2f}\u2013{R['elevation_sensitivity']['750m']['D_star']:.2f} m"),
    ("aerospace freestream D*", f"{R['dwa_freestream_check']['D_star']:.2f} m"),
    ("site max temperature", "41.8"),
    ("Q dot", "30.1 MW"),
]
ok = True
for label, need in checks:
    hit = need in full
    ok &= hit
    print(("OK   " if hit else "MISS ") + f"{label:34s} -> {need}")

for clause in ["§5.1", "§5.2", "§6", "§4", "§3(d)", "§7", "§8", "§2"]:
    assert clause in full, clause
print("\ncitations present: §2 §3(d) §4 §5.1 §5.2 §6 §7 §8")

assert "Table 4" not in full, "stale table number"
assert "centroline" not in full, "typo"
reg = next(t for t in tables if t[0][0].startswith("Constraint"))
n_tab = sum(1 for t in tables if not t[0][0].startswith(("To", "THE CFD ME", "Prepared")))
assert n_tab == 3, f"expected 3 numbered tables, got {n_tab}"
statuses = [r[4] for r in reg[1:]]
print("register rows:", len(statuses))
print("  met     :", sum(1 for s in statuses if s.startswith("MET")))
print("  not met :", sum(1 for s in statuses if s.startswith("NOT MET")))
print("  other   :", [s for s in statuses if not s.startswith(("MET", "NOT MET"))])
print(f"\nwords={words}  paragraphs={sum(1 for p in paras if p.strip())}  tables={len(tables)}")
print("VERDICT:", "PASS" if ok else "REVIEW THE MISSES ABOVE")
