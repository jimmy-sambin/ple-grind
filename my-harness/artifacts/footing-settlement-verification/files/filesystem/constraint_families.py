#!/usr/bin/env python3
"""
constraint_families.py -- register checkpoint for Item 051.

Independently enumerates the constraint families that the Package A design-basis
documents define for Block C foundation settlement / the Block C footings, then
diffs that enumeration against the filed register (constraint_register.csv).

Rule applied: exactly one row per family, citing the governing clause; no
invented values; no family may be covered twice.
"""
import csv, sys

# Families read directly from the documents (document + clause where each is set)
FAMILIES = [
    ("Total settlement tolerance",            "Spec 31 20 00 Rev.3 Art.3.6.A"),
    ("Differential settlement tolerance",     "Spec 31 20 00 Rev.3 Art.3.6.A"),
    ("Exceedance notice and load hold",       "Spec 31 20 00 Rev.3 Art.3.6.B"),
    ("Settlement monitoring and reporting",   "Spec 31 20 00 Rev.3 Art.3.6.C"),
    ("Serviceability verification requirement, Block C", "DBM CB-DBM-001 Rev.2 Sec.7.3"),
    ("Allowable bearing pressure, Block C footings",     "DBM CB-DBM-001 Rev.2 Sec.9"),
    ("Consolidation settlement equation",     "GIR KGI-2024-0417 Rev.2 Sec.8.1"),
    ("Virgin-compression threshold",          "GIR Rev.2 Sec.8.1"),
    ("Time-rate of consolidation and drainage","GIR Rev.2 Sec.8.1 / Sec.4.3"),
    ("Per-footing settlement computation obligation", "GIR Rev.2 Sec.9.1"),
    ("Response when computed settlement exceeds tolerance", "GIR Rev.2 Sec.9.1"),
    ("Preconsolidation pressure and OCR",     "GIR Rev.2 Table 5-1 / Sec.5.2"),
    ("Stratum 2 geometry and unit weight",    "GIR Rev.2 Sec.4.3 / Sec.6.3"),
    ("Design water table",                    "GIR Rev.2 Sec.7.1"),
    ("Laboratory consolidation parameters (ASTM D2435)", "VMT-2025-0109-CON"),
    ("Angular distortion limit",              "CB-GEO-007 Rev.0 Cover"),
    ("Block C spread footing geometry (typical)", "S-201 Rev.4 Detail 3/S-201"),
    ("Settlement monitoring plan requirement", "S-101 Rev.4 Block C note"),
]

def main(path="/filesystem/work/constraint_register.csv"):
    rows = list(csv.DictReader(open(path)))
    fams_in_file = [r["family"] for r in rows]
    want = [f for f, _ in FAMILIES]
    missing = [f for f in want if f not in fams_in_file]
    dupes = sorted({f for f in fams_in_file if fams_in_file.count(f) > 1})
    extra = [f for f in fams_in_file if f not in want]
    blank = [r["id"] for r in rows if not r["document"].strip() or not r["clause"].strip()]
    print(f"families defined by the documents : {len(want)}")
    print(f"register rows filed               : {len(rows)}")
    print(f"missing families                  : {missing if missing else 'none'}")
    print(f"duplicate families                : {dupes if dupes else 'none'}")
    print(f"rows outside the enumeration      : {extra if extra else 'none'}")
    print(f"rows without document/clause      : {blank if blank else 'none'}")
    # numeric payload check: <=3 clauses and <=8 numbers per row
    import re
    bad = []
    for r in rows:
        nums = re.findall(r"\d+\.?\d*(?:[Ee]-?\d+)?", r["value"])
        if len(nums) > 8 or r["clause"].count(";") > 2:
            bad.append(r["id"])
    print(f"rows over the 3-clause / 8-number cap: {bad if bad else 'none'}")
    ok = not missing and not dupes and not extra and not blank and not bad
    print("REGISTER CHECK:", "PASS" if ok else "FAIL")
    return 0 if ok else 1

if __name__ == "__main__":
    sys.exit(main())
