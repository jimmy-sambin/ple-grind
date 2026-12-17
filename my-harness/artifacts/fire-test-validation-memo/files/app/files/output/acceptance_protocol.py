#!/usr/bin/env python3
"""
ACCEPTANCE PROTOCOL for the CFDME-2025-041 Section 7 validation deliverables.

  1) COST        - recompute installed cost from a design schedule and compare with the task
                   cost cap. This engagement has neither; check_cost.py establishes that
                   mechanically (no installed-cost cap in this project, no member/connection
                   schedule, no cost or quantity content in the deliverable, no source file
                   modified). NOT APPLICABLE, evidenced.
  2) AGREEMENT   - re-run the calculation engine, regenerate every schedule from its output,
                   and verify that every value in the memo and the register is regenerable.
  3) DELIVERABLES- re-open the files on disk and confirm the exact paths and formats asked for.

Run: python3 acceptance_protocol.py     (exit 0 = all pass)
"""
import hashlib, os, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable


def run(script, label):
    print("=" * 100)
    print(f"$ python3 {script}")
    print("=" * 100)
    r = subprocess.run([PY, os.path.join(HERE, script)], capture_output=True, text=True)
    print(r.stdout.rstrip())
    if r.stderr.strip():
        print("--- stderr ---")
        print(r.stderr.rstrip())
    print(f"--> {label}: {'PASS' if r.returncode == 0 else 'FAIL'} (exit {r.returncode})")
    print()
    return r.returncode == 0


def md5(path):
    return hashlib.md5(open(os.path.join(HERE, path), "rb").read()).hexdigest()


def main():
    results = {}

    # ---------------------------------------------------------------- ITEM 1
    print("\n### ITEM 1 of 3 - COST\n")
    results["1 COST"] = run("check_cost.py", "item 1")

    # ---------------------------------------------------------------- ITEM 2
    print("\n### ITEM 2 of 3 - AGREEMENT (engine -> schedules -> memo)\n")
    h_before = {f: md5(f) for f in ("validation_results.json", "constraint_register.csv",
                                    "E119_crossing_analysis.csv") if os.path.isfile(os.path.join(HERE, f))}
    engine_ok = run("calc_engine.py", "engine re-run")
    deterministic = True
    for f, h in h_before.items():
        if md5(f) != h:
            deterministic = False
    print(f"engine determinism (re-run reproduces the results files byte for byte): "
          f"{'PASS' if deterministic else 'FAIL'}\n")
    fam_ok = run("enumerate_families.py", "family enumeration")
    build_ok = run("build_memo.py", "memo regenerated from engine output")
    agree_ok = run("check_agreement.py", "every memo number regenerable")
    verify_ok = run("verify_deliverables.py", "deliverable self-checks")
    results["2 AGREEMENT"] = all([engine_ok, deterministic, fam_ok, build_ok, agree_ok, verify_ok])

    # ---------------------------------------------------------------- ITEM 3
    print("\n### ITEM 3 of 3 - DELIVERABLES (paths and formats)\n")
    results["3 DELIVERABLES"] = run("check_deliverables.py", "item 3")

    # ---------------------------------------------------------------- summary
    print("=" * 100)
    print("ACCEPTANCE SUMMARY")
    print("=" * 100)
    for k, v in results.items():
        print(f"  {k:16s} {'PASS' if v else 'FAIL'}")
    ok = all(results.values())
    print()
    print("ACCEPTANCE:", "ALL PASS" if ok else "FAILURES PRESENT")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
