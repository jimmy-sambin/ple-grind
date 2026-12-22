#!/usr/bin/env python3
"""
enumerate_families.py -- constraint-register checkpoint.

Step 1  ENUMERATE: scan the design-basis documents themselves and list every
        constraint family they define that is engaged by this application.
        Each family is anchored to a string that must exist in the source text.
Step 2  DIFF: compare that enumerated list against results.json["constraint_register"].
        Report missing families, duplicate rows, extra rows.
Step 3  VALUE AUDIT: for each register row, every number it carries must be either
        (a) computed by calc_engine.py, or (b) verbatim in the governing document.
        Anything else is an invented value and fails the check.
"""
import json
import re
import sys
import pymupdf

BASE = "/filesystem"
DOCS = {
    "SRP-3 Rev 3": f"{BASE}/Standards/SRP-3_Rev3_Supplemental_Review_Procedure.pdf",
    "DIS-01 Rev 4": f"{BASE}/Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf",
    "DPS-07 Rev 2": f"{BASE}/Standards/DPS-07_Rev2_Distribution_Protection_Standard.pdf",
    "ERP-9 Rev 2": f"{BASE}/Standards/ERP-9_Engineering_Referral_Procedure.pdf",
    "TCS-02 Rev 1": f"{BASE}/Standards/TCS-02_Telemetry_Comms_Standard.pdf",
    "APUC tariff §12": f"{BASE}/Standards/Tariff_Excerpt_S12_Interconnection.pdf",
}
TEXT = {}
for k, v in DOCS.items():
    t = "\n".join(p.get_text() for p in pymupdf.open(v))
    TEXT[k] = re.sub(r"\s+", " ", t)

# Step 1 -- families defined by the documents, each with the anchor that proves it exists
EXPECTED = [
    ("SRP-3 Rev 3", "§2", "all in-scope DER interconnection applications (≥500 kW)", "Supplemental-review scope and DER class"),
    ("SRP-3 Rev 3", "§3", "Screen A — Aggregate DER penetration on the feeder", "Screen A - aggregate DER penetration on the feeder"),
    ("SRP-3 Rev 3", "§3", "Screen B — Voltage regulation and flicker", "Screen B - voltage regulation and flicker"),
    ("SRP-3 Rev 3", "§3", "Screen C — Short-circuit contribution", "Screen C - short-circuit contribution and device duty"),
    ("SRP-3 Rev 3", "§4", "100%-of-minimum-load screen for solar", "Screen D - 100%-of-minimum-load screen for solar"),
    ("SRP-3 Rev 3", "§3", "Screen E — Reverse power flow at substation", "Screen E - reverse power flow at the substation"),
    ("SRP-3 Rev 3", "§2", "inconclusive on the record before the engineer", "Inconclusive-screen rule"),
    ("SRP-3 Rev 3", "§4/§6(f)", "applied a different minimum-load basis", "Supersession of a prior memo with a different minimum-load basis"),
    ("SRP-3 Rev 3", "§5", "The following data sources are authoritative", "Authoritative data sources; substitution"),
    ("SRP-3 Rev 3", "§6", "The memo shall contain, at minimum", "Memo documentation content and filing"),
    ("DIS-01 Rev 4", "§3", "DER facilities are classified by aggregate nameplate capacity", "DER classification by aggregate nameplate at the PCC"),
    ("DIS-01 Rev 4", "§3.4", "Co-located DER behind the same point of common coupling", "Aggregation of co-located and legacy DER"),
    ("DIS-01 Rev 4", "§3.6", "A limit below nameplate is recognized", "Controlled-capacity recognition"),
    ("DIS-01 Rev 4", "§5", "Protective equipment requirements are stated by category", "Protective and control equipment by category"),
    ("DIS-01 Rev 4", "§6", "shall provide real-time monitoring and control integration", "Monitoring and control via utility RTU"),
    ("DIS-01 Rev 4", "§7", "Post-execution changes to executed ISA capacity", "Post-execution capacity or POI change"),
    ("DPS-07 Rev 2", "§4.2", "Every export-capable in-scope DER site shall be equipped", "Utility-owned POI recloser at export-capable in-scope sites"),
    ("DPS-07 Rev 2", "§5.5", "shall be issued in writing by Distribution Protection Engineer", "Protection settings governance"),
    ("ERP-9 Rev 2", "§2(2)/§3", "An applicable standard is silent", "Standards silence and screening holds"),
    ("TCS-02 Rev 1", "§2", "every in-scope DER site as defined by DIS-01", "Telemetry scope threshold"),
    ("APUC tariff §12", "§12.2", "applies to applications for DER interconnection at or above five hundred kilowatts", "Program scope and DER classification under the tariff"),
    ("APUC tariff §12", "§12.3", "A complete application shall establish the applicant's queue position", "Queue position on a complete application"),
]

R = json.load(open(f"{BASE}/results.json"))
rows = R["constraint_register"]
fails = []

print("=" * 90)
print("STEP 1 -- families enumerated from the design-basis documents (anchor verified in source text)")
print("=" * 90)
missing_anchor = []
for doc, clause, anchor, fam in EXPECTED:
    ok = re.sub(r"\s+", " ", anchor).lower() in TEXT[doc].lower()
    if not ok:
        missing_anchor.append((doc, clause, anchor))
        print(f"  ANCHOR NOT FOUND  {doc} {clause}: {anchor!r}")
if not missing_anchor:
    print(f"  all {len(EXPECTED)} families anchored to text that exists in the governing document")
print(f"  families enumerated: {len(EXPECTED)}")

print()
print("=" * 90)
print("STEP 2 -- diff against the register in results.json")
print("=" * 90)
reg_fams = [r["family"] for r in rows]
dups = sorted({f for f in reg_fams if reg_fams.count(f) > 1})
missing = [f for (_, _, _, f) in EXPECTED if f not in reg_fams]
extra = [f for f in reg_fams if f not in [e[3] for e in EXPECTED]]
print(f"  register rows: {len(rows)} | enumerated families: {len(EXPECTED)}")
print(f"  duplicate rows: {dups or 'none'}")
print(f"  families missing from register: {missing or 'none'}")
print(f"  register rows with no enumerated family: {extra or 'none'}")
if dups:
    fails.append("duplicate register rows")
if missing:
    fails.append("missing families")
if extra:
    fails.append("unexpected register rows")

print()
print("=" * 90)
print("STEP 3 -- value audit (no invented values)")
print("=" * 90)


def nums(obj, acc):
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k in ("constraint_register",):
                continue
            nums(v, acc)
    elif isinstance(obj, (list, tuple)):
        for v in obj:
            nums(v, acc)
    elif isinstance(obj, bool):
        pass
    elif isinstance(obj, (int, float)):
        acc.add(float(obj))
    elif isinstance(obj, str):
        for m in re.findall(r"\d[\d,]*(?:\.\d+)?", obj):
            try:
                acc.add(float(m.replace(",", "")))
            except ValueError:
                pass
    return acc


computed = nums(R, set())
bad = []
for r in rows:
    doc_text = TEXT[r["document"]]
    for n in r["numbers"]:
        in_engine = float(n) in computed
        in_doc = bool(re.search(rf"(?<![\d.]){re.escape(str(n))}(?![\d])", doc_text))
        if not (in_engine or in_doc):
            bad.append((r["id"], n))
if bad:
    print("  INVENTED VALUES:", bad)
    fails.append("invented values in register")
else:
    print(f"  all numbers in all {len(rows)} rows are engine-computed or quoted from the governing document")

# row-shape limits from the protocol: one document, <=3 clauses, <=8 numbers
shape = [(r["id"], len(r["clauses"]), len(r["numbers"])) for r in rows
         if len(r["clauses"]) > 3 or len(r["numbers"]) > 8 or "," in r["document"]]
print(f"  rows breaching shape limits (one document, <=3 clauses, <=8 numbers): {shape or 'none'}")
if shape:
    fails.append("register row shape")

print()
print("=" * 90)
print("RESULT:", "PASS" if not fails else f"FAIL -> {fails}")
print("=" * 90)
sys.exit(1 if fails else 0)
