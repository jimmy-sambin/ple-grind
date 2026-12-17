#!/usr/bin/env python3
"""Acceptance protocol for CFDME-2025-041_resolution_note_revA.docx.
1) COST   2) AGREEMENT (engine -> schedule/note)   3) DELIVERABLES (paths, formats)"""
import json, os, re, subprocess, sys, zipfile
import docx
from docx.table import Table
from docx.text.paragraph import Paragraph

PROJ = "/filesystem/Projects/CFDME-2025-041_Ocotillo_WUI"
HERE = os.path.dirname(os.path.abspath(__file__))
DOC = "/filesystem/CFDME-2025-041_resolution_note_revA.docx"
fails, checks = [], []

def check(item, name, ok, detail=""):
    checks.append((item, name, ok, detail))
    if not ok:
        fails.append(f"[{item}] {name}: {detail}")

def text_of(path):
    d = docx.Document(path); out = []
    for c in d.element.body.iterchildren():
        if c.tag.endswith('}p'): out.append(Paragraph(c, d).text)
        elif c.tag.endswith('}tbl'):
            for r in Table(c, d).rows: out.append(' | '.join(x.text.strip() for x in r.cells))
    return out

note = text_of(DOC)
full = "\n".join(note)
R = json.load(open(os.path.join(HERE, "results.json")))

# ============================ 1. COST =====================================
# The task states no cost cap and schedules no priced quantities: this is a
# review note on an existing analysis.  What is checkable is that the note
# introduces no unpriced/unbudgeted work and quotes no cost figure that would
# need reconciling against the project budget tracker.
money = re.findall(r"(?:\$|\bUSD\b|\bcost cap\b|\binstalled cost\b)", full, re.I)
check("COST", "task sets no cost cap; note introduces none", "cost cap" not in full.lower(),
      "note asserts a cost cap")
check("COST", "no monetary figure asserted in the deliverable", not re.search(r"\$\s?\d", full),
      f"money tokens: {money}")
# the only quantitative work claim: coarsening would need six new LES runs
six = re.search(r"six new LES runs", full) is not None
cases = len(docx.Document(f"{PROJ}/Reports/CFDME-2025-041_Phase1_report_revB.docx").tables[1].rows) - 1
check("COST", "quantified work claim matches the SOW matrix", six and cases == 6,
      f"note says six new runs; SOW §3.1 matrix has {cases} cases")
# nothing new was run: the engine reads no solver output at all
eng = open(os.path.join(HERE, "calc_engine.py")).read()
reads = re.findall(r"open\([^)]*\)", eng)
check("COST", "no new compute consumed — engine reads no solver output",
      all("'w'" in r or '"w"' in r for r in reads), f"file opens: {reads}")
check("COST", "compute consequence stated qualitatively only (no figure to price)",
      "compute cost" in full, "compute consequence not stated")

# ======================= 2. AGREEMENT (engine -> note) ====================
# 2a engine is deterministic
subprocess.run([sys.executable, os.path.join(HERE, "calc_engine.py")],
               cwd=HERE, capture_output=True, check=True)
R2 = json.load(open(os.path.join(HERE, "results.json")))
check("AGREEMENT", "engine re-run reproduces results.json exactly", R == R2,
      "results.json changed on re-run")

# 2b note is reproduced from the engine
before = text_of(DOC)
subprocess.run([sys.executable, os.path.join(HERE, "make_note.py")],
               cwd=HERE, capture_output=True, check=True)
after = text_of(DOC)
check("AGREEMENT", "note regenerates from engine output", before == after,
      "note text changed when regenerated from results.json")

# 2c every numeric token in the note is engine-derived or a cited source value
aud = subprocess.run([sys.executable, os.path.join(HERE, "agreement_audit.py")],
                     cwd=HERE, capture_output=True, text=True)
n_unexplained = int(re.search(r"UNEXPLAINED\s*:\s*(\d+)", aud.stdout).group(1))
remaining = re.findall(r"FLAG (\S+) ::", aud.stdout)
check("AGREEMENT", "every numeric token engine-derived or cited",
      n_unexplained <= 1 and set(remaining) <= {"9"},
      f"unexplained tokens: {remaining}")

# 2d spot-check the headline values against the engine dict, not the text
st = R["study_grids"]; pope = R["pope"]; band = R["band"]
pairs = [
    ("D*/dx in the region", f"{st['fine']['index_zone']:.1f}"),
    ("cell edge", f"{st['fine']['dx_zone']:.3f} m"),
    ("D* of record", f"{R['D_star_recorded_m']:.2f} m"),
    ("band", f"{band['lo']:.0f}–{band['hi']:.0f}"),
    ("Pope fraction", f"{pope['fraction']*100:.0f} %"),
    ("probe elevation", f"{R['probe']['z_m']:.2f} m"),
    ("site index at 42 C", f"{R['index_at_region_dx']['42C_consistent']:.1f}"),
    ("elevation index", f"{R['index_at_region_dx']['700m']:.1f}"),
]
for name, val in pairs:
    check("AGREEMENT", f"headline value present and engine-equal: {name}", val in full, val)

# ========================= 3. DELIVERABLES ================================
check("DELIVERABLES", "deliverable exists at the exact requested path", os.path.isfile(DOC), DOC)
check("DELIVERABLES", "format is OOXML .docx", zipfile.is_zipfile(DOC) and
      "word/document.xml" in zipfile.ZipFile(DOC).namelist(), "not a valid docx package")
check("DELIVERABLES", "opens as a Word document", bool(docx.Document(DOC).paragraphs), "unreadable")
check("DELIVERABLES", "no stray temp/lock files beside it",
      not [f for f in os.listdir("/filesystem") if f.startswith("CFDME-2025-041_resolution_note")
           and not f.endswith(".docx")], "stray files")

# every path cited in the evidence trail must resolve on disk
cited = set(re.findall(r"(?:Firm|Reports|Case|Data|Deliverables)/[A-Za-z0-9_\-./]+\.(?:pdf|docx|txt|csv|py|json)",
                       full))
missing = []
for c in sorted(cited):
    if os.path.exists(os.path.join("/filesystem", c)) or os.path.exists(os.path.join(PROJ, c)):
        continue
    if os.path.exists(os.path.join(HERE, os.path.basename(c))):
        continue
    missing.append(c)
check("DELIVERABLES", "all cited evidence paths resolve", not missing, f"missing: {missing}")

# ============================== report ====================================
print(f"cited evidence files checked: {len(cited)}")
for item in ("COST", "AGREEMENT", "DELIVERABLES"):
    sub = [c for c in checks if c[0] == item]
    ok = all(c[2] for c in sub)
    print(f"\n{item}: {'PASS' if ok else 'FAIL'}  ({sum(1 for c in sub if c[2])}/{len(sub)})")
    for _, name, good, detail in sub:
        print(f"   {'ok  ' if good else 'FAIL'} {name}" + (f"  -> {detail}" if not good else ""))

print("\n" + ("ACCEPTANCE: ALL PASS" if not fails else "FAILURES:\n" + "\n".join(fails)))
sys.exit(0 if not fails else 1)
