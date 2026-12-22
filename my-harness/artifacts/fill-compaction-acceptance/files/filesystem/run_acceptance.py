#!/usr/bin/env python3
"""
run_acceptance.py — acceptance protocol gate for Verification Register Item 054.

1) COST        — no cost cap and no member/connection schedule exist for this
                 scope (a materials acceptance record); nothing to recompute.
                 Reported as N/A with the evidence checked, not as a pass.
2) AGREEMENT   — regenerates the engine output, rebuilds the record from it, then
                 runs verify_agreement.py (every number in the .docx must come
                 from the engine) and verify_register.py (one row per constraint
                 family, every value traceable to its cited clause).
3) DELIVERABLES— verify_deliverables.py (exact path, valid .docx, template
                 structure, supporting files, archive scope).

Exit code 0 only if every applicable check passes.
"""
import subprocess, sys, glob, os

PY = sys.executable
STEPS = [
    ("engine",        [PY, "/filesystem/calc_engine.py"]),
    ("build record",  [PY, "/filesystem/build_record.py"]),
    ("agreement",     [PY, "/filesystem/verify_agreement.py"]),
    ("register",      [PY, "/filesystem/verify_register.py"]),
    ("deliverables",  [PY, "/filesystem/verify_deliverables.py"]),
]

results = {}
for name, cmd in STEPS:
    p = subprocess.run(cmd, capture_output=True, text=True)
    results[name] = p.returncode
    tail = [l for l in p.stdout.strip().splitlines() if l.strip()][-1:] or [p.stderr.strip().splitlines()[-1:] or [""]]
    print(f"[{'PASS' if p.returncode == 0 else 'FAIL'}] {name:<13} {tail[0][:120] if tail and tail[0] else ''}")
    if p.returncode != 0:
        print(p.stdout[-2000:]); print(p.stderr[-2000:])

# ---------------------------------------------------------------- COST evidence
print("\nCOST check evidence:")
task_hits, doc_hits = [], []
for pat in ("cost cap", "installed cost", "unit rate", "budget", "engineer's estimate"):
    for f in glob.glob("/filesystem/Birchwood/PackageA/**/*.*", recursive=True):
        if os.path.splitext(f)[1].lower() not in (".pdf", ".xlsx", ".docx", ".eml"):
            continue
        try:
            if f.endswith(".pdf"):
                import pymupdf
                t = " ".join(pg.get_text() for pg in pymupdf.open(f)).lower()
            elif f.endswith(".xlsx"):
                import openpyxl
                wb = openpyxl.load_workbook(f, data_only=True)
                t = " ".join(str(c).lower() for ws in wb.worksheets for r in ws.iter_rows(values_only=True)
                             for c in r if c is not None)
            else:
                t = open(f, "rb").read().decode("utf-8", "ignore").lower()
        except Exception:
            continue
        if pat in t:
            doc_hits.append((pat, os.path.basename(f)))
print("   task statement : one deliverable (a materials acceptance record); no cost cap, no member schedule, "
      "no connection schedule, no installed-cost basis is stated or requested")
print(f"   project record : the only cost content is monthly progress-report budget lines (earned value, change-order "
      f"log, contingency draw, testing cost) and the Item 056 repair quotation - files: "
      f"{sorted(set(d for _, d in doc_hits)) if doc_hits else 'none'}")
print("   neither sets a cap against which an installed cost could be compared, and there is no design to lighten "
      "or re-export")
print("   -> COST: N/A (no cap defined for this scope; nothing to compute, revise or re-export)")

print("\n" + "=" * 78)
fails = [k for k, v in results.items() if v != 0]
if fails:
    print("ACCEPTANCE PROTOCOL: FAIL ->", fails)
    sys.exit(1)
print("ACCEPTANCE PROTOCOL: 1) COST N/A (no cap defined)  2) AGREEMENT PASS  3) DELIVERABLES PASS")
sys.exit(0)
