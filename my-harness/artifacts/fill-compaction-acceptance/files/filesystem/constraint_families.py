#!/usr/bin/env python3
"""
constraint_families.py -- enumerates every constraint family that Section 31 20 00
(and the design-basis documents it points to) defines for structural fill, verifies
that the requirement text quoted in the register exists verbatim in the specification,
and records exactly one row per family with value, units, clause and applicability to
Verification Register Item 054.

Output: constraint_families.json  (consumed by build_record.py, Annex A)
"""
import json, re
import pymupdf

SPEC_PDF = "/filesystem/Birchwood/PackageA/03_Specifications/Spec_312000_Earth_Moving_Rev3.pdf"
GEO_PDF = "/filesystem/Birchwood/PackageA/01_Geotech/Geotechnical_Investigation_Report_PkgA_Rev2.pdf"
RES = json.load(open("/filesystem/results_item054.json"))

spec_pages = [p.get_text() for p in pymupdf.open(SPEC_PDF)]
geo_pages = [p.get_text() for p in pymupdf.open(GEO_PDF)]
SPEC_ALL = "\n".join(spec_pages)
GEO_ALL = "\n".join(geo_pages)


def norm(s):
    return re.sub(r"\s+", " ", s.replace("\u2212", "-")).strip()


SPEC_N = norm(SPEC_ALL)
GEO_N = norm(GEO_ALL)

L = RES["limits"]
REC = RES["record"]
S = RES["summary"]
T = RES["tests"]
BE = RES["basis_error"]
D = RES["basis"]
SP = RES["spec"]

# family: id, family, requirement as stated (quoted, verified), value, units, clause,
# page, applicability to Item 054, status in this record
FAMILIES = [
    dict(id="CF-01", family="Compaction — dry density",
         quote="shall be placed and compacted to a dry density of not less than 95% of the maximum dry density "
               "determined by ASTM D1557 Method C for the placed material",
         value=f"95% x {D['mdd_pcf']} = {L['min_dry_density_pcf']}", units="pcf",
         clause="31 20 00 Art. 3.4.B", page="Spec p.4",
         applies="Yes — governs all four tests",
         status=f"Met at 4/4 locations ({S['range_pct_compaction_d1557'][0]:.1f}-"
                f"{S['range_pct_compaction_d1557'][1]:.1f}%)", src="spec"),
    dict(id="CF-02", family="Compaction — moisture content",
         quote="shall be placed at a moisture content within -1% to +2% of the optimum moisture content determined "
               "by the same test",
         value=f"{L['moisture_window_pct'][0]} to {L['moisture_window_pct'][1]}", units="% moisture (optimum 9.2)",
         clause="31 20 00 Art. 3.4.B", page="Spec p.4",
         applies="Yes — governs all four tests",
         status=f"Not met at 2/4 (FD-14 {T[0]['moisture_dev_pp']:+.1f}, FD-17 {T[3]['moisture_dev_pp']:+.1f} points)",
         src="spec"),
    dict(id="CF-03", family="Compaction — both criteria, each location, no averaging",
         quote="Both criteria must be satisfied for each test location",
         value="density AND moisture at every location; failing tests not averaged", units="criterion",
         clause="31 20 00 Art. 3.4.B/.C.3/.D", page="Spec pp.4-5",
         applies="Yes", status="Applied; lift fails as a whole (F4)", src="spec"),
    dict(id="CF-04", family="Testing frequency — per area",
         quote="at a frequency of one test per 5,000 sf per lift",
         value=f"{REC['pad_area_sf']:,.0f} sf / {SP['freq_sf_per_test']:,.0f} sf = 2.28 -> 3", units="tests per lift",
         clause="31 20 00 Art. 3.4.B, 3.7.A.1", page="Spec pp.4-5",
         applies="Yes — pad 11,400 sf per lift",
         status=f"4 supplied (one per {S['area_per_test_sf']:,.0f} sf) — conforms (F7)", src="spec"),
    dict(id="CF-05", family="Testing frequency — floor per lift",
         quote="not fewer than three tests per lift regardless of lift area",
         value="3", units="tests per lift", clause="31 20 00 Art. 3.7.A.1", page="Spec p.5",
         applies="Yes", status="4 supplied — conforms (F7)", src="spec"),
    dict(id="CF-06", family="Lift thickness — maximum",
         quote="Place structural fill in horizontal lifts not exceeding 12 inches loose thickness",
         value=f"{REC['nominal_loose_in']:.0f} placed / 12 max", units="in loose",
         clause="31 20 00 Art. 3.3.A", page="Spec p.4",
         applies="Yes", status="Conforms (placement log, six lifts)", src="spec"),
    dict(id="CF-07", family="Lift thickness — adjacent to walls/columns/utilities",
         quote="Adjacent to walls, columns, and utilities, use hand-operated compaction equipment in lifts not "
               "exceeding 6 inches loose thickness",
         value="6", units="in loose", clause="31 20 00 Art. 3.4.A", page="Spec p.4",
         applies="Yes at edges, tie-ins and slab penetrations",
         status="Plate equipment recorded at edges/tie-ins; edge-strip lift thickness not recorded — not verified",
         src="spec"),
    dict(id="CF-08", family="Field density method",
         quote="Field density shall be measured per ASTM D6938 (nuclear gauge, direct-transmission mode)",
         value="ASTM D6938, direct transmission, 6 in probe", units="method",
         clause="31 20 00 Art. 1.2.A.3, 3.4.B", page="Spec pp.1, 4",
         applies="Yes", status="Conforms on face of SF-26-0708 §2 (F8)", src="spec"),
    dict(id="CF-09", family="Gauge calibration, standard count and operator competence",
         quote="Nuclear gauges shall be calibrated within the manufacturer's stated interval and standard-count "
               "checked at the start of each testing day",
         value="cal. 02/06/2026; counts 2,478 density / 738 moisture; s/n 34-047162", units="record",
         clause="31 20 00 Art. 1.4.B", page="Spec p.2",
         applies="Yes", status="Stated in report; certificate and count sheet not in file (F14, A7)", src="spec"),
    dict(id="CF-10", family="Laboratory characterization — D1557 Method C per source",
         quote="one ASTM D1557 Method C determination per source, and one additional determination for each material "
               "change identified by visual classification or gradation",
         value="1 per source + 1 per material change", units="determination",
         clause="31 20 00 Art. 2.1.D, 3.7.A.2", page="Spec pp.3, 5",
         applies="Yes — placed material is the Block C stockpile",
         status="Open: RFI 079 gradation retest and stockpile D1557 not in record (F12, A4)", src="spec"),
    dict(id="CF-11", family="Placed-material correspondence of denominators",
         quote="shall be those determined by ASTM D1557 Method C on the material actually placed at that location",
         value="denominators must match Placed Material", units="criterion",
         clause="31 20 00 Art. 1.4.C, 1.3.E, 3.7.C", page="Spec pp.2, 5",
         applies="Yes", status="Open (F12); SF-26-0708 used a Phase 1 D698 curve instead (F1)", src="spec"),
    dict(id="CF-12", family="Test strip / method statement before production",
         quote="shall demonstrate that the criteria of Article 3.4.B are met before general production is authorized",
         value="test strip at start of production, witnessed", units="record",
         clause="31 20 00 Art. 3.4.A", page="Spec p.4",
         applies="Yes", status="Log states 06/19/2026 strip, six passes, witnessed; report not in file (F14, A6)",
         src="spec"),
    dict(id="CF-13", family="Compaction passes — no fewer than test strip",
         quote="every location within a lift receives no fewer than the number of passes established during a "
               "Contractor-conducted test strip",
         value="6 established / 6 recorded on Lift 6 (7 on Lift 5)", units="passes",
         clause="31 20 00 Art. 3.4.A", page="Spec p.4",
         applies="Yes", status="Conforms (placement log)", src="spec"),
    dict(id="CF-14", family="Subgrade proof roll and written acceptance before fill",
         quote="No structural fill shall be placed until the underlying subgrade has been proof-rolled in the presence "
               "of the Laboratory and accepted in writing by the Owner's Representative Engineer",
         value="written acceptance before first lift", units="record",
         clause="31 20 00 Art. 1.6.A, 3.2.B", page="Spec pp.3-4",
         applies="Yes", status="Log cites 06/18/2026 and memo TPM-26-063; memo not in file (F14, A6)", src="spec"),
    dict(id="CF-15", family="Lift-by-lift sequencing (no fill on untested lift)",
         quote="No fill placement shall proceed on any lift until the preceding lift has been tested and accepted per "
               "Article 3.4",
         value="each lift accepted before next", units="sequence",
         clause="31 20 00 Art. 1.6.B, 3.4.A", page="Spec pp.3-4",
         applies="Yes — Lifts 1-5", status="Unverified: FDR-BA-01 through FDR-BA-05 not in file (F13, A5)", src="spec"),
    dict(id="CF-16", family="Non-conforming work — rework and retest",
         quote="Reworked areas shall be retested by the Laboratory. Both the density and moisture criteria of Article "
               "3.4.B must be satisfied on the retest before the lift is accepted",
         value="rework + retest both criteria", units="action",
         clause="31 20 00 Art. 3.4.C.1/.2", page="Spec p.4",
         applies="Yes — FD-14, FD-17", status="Required by actions A1 and A2", src="spec"),
    dict(id="CF-17", family="Field density report content and 24-hour issue",
         quote="The Laboratory shall issue field density reports within 24 hours of testing",
         value="per-location MDD/OMC, density, moisture, % compaction, moisture deviation, disposition; 24 h",
         units="record", clause="31 20 00 Art. 1.5.B.1, 3.7.B", page="Spec pp.2-3, 5",
         applies="Yes", status="Deficient: no moisture deviation or moisture disposition; wrong denominators (F11)",
         src="spec"),
    dict(id="CF-18", family="Structural fill material and gradation",
         quote="Well-graded granular fill classified SM or SW-SM",
         value="<=12% passing No. 200; PI <=6; no particles >3 in; free of organic/frozen material", units="material",
         clause="31 20 00 Art. 2.1.A/.B/.C", page="Spec p.3",
         applies="Yes",
         status=f"D1557 sample conforms ({D['denominator_source']}, 9.4% passing No.200, NP); stockpile material not tested (F12)",
         src="spec"),
    dict(id="CF-19", family="Protection of accepted fill until covered",
         quote="Protect accepted subgrade and completed structural fill from disturbance, softening by precipitation, "
               "freezing, and construction traffic until covered by permanent construction",
         value="no disturbance; rework and retest if disturbed", units="action",
         clause="31 20 00 Art. 3.8.A", page="Spec p.6",
         applies="Yes — surface open since 07/08/2026", status="Required by action A9", src="spec"),
    dict(id="CF-20", family="Settlement tolerance — completed foundation system",
         quote="Total settlement 1.0 in maximum; differential settlement 0.5 in maximum over 30 ft",
         value="1.0 total / 0.5 differential over 30 ft", units="in",
         clause="31 20 00 Art. 3.6.A/.B", page="Spec p.5",
         applies="No — applies to the completed foundation system, not to this compaction test; tracked under Item 051",
         status="Not engaged by Item 054", src="spec"),
    dict(id="CF-21", family="Backfill against foundation walls",
         quote="Compact backfill to the same acceptance criteria as Article 3.4.B where the backfill supports structure "
               "or slabs; elsewhere, to 90% of ASTM D1557 Method C maximum dry density",
         value="3.4.B criteria where it supports slabs; otherwise 90% MDD", units="% MDD / criteria",
         clause="31 20 00 Art. 3.5.C", page="Spec p.5",
         applies="No — this item covers the slab-on-grade pad fill under Article 3.4.B; retained for completeness",
         status="Not engaged by Item 054", src="spec"),
]

# geotech report corroboration of the compaction criterion (independent of the spec)
GEO_QUOTE = ("Compaction is to be to 95 percent of the ASTM D1557 (modified Proctor) maximum dry density with a "
             "moisture window from -1 percent to +2 percent of the modified Proctor optimum")

errors = []
for f in FAMILIES:
    hay = SPEC_N if f["src"] == "spec" else GEO_N
    if norm(f["quote"]) not in hay:
        errors.append((f["id"], f["quote"]))
if norm(GEO_QUOTE) not in GEO_N:
    errors.append(("GEO", GEO_QUOTE))

# one row per family, no duplicates, all four fields populated
ids = [f["id"] for f in FAMILIES]
assert len(ids) == len(set(ids)), "duplicate family id"
for f in FAMILIES:
    for k in ("family", "value", "units", "clause", "applies", "status"):
        assert f.get(k), (f["id"], k)

status = {
    "n_families": len(FAMILIES),
    "citation_check": "PASS" if not errors else "FAIL",
    "citation_errors": errors,
    "families": FAMILIES,
    "geotech_corroboration": dict(quote=GEO_QUOTE, page="KGI-2024-0417 Rev.2 Section 9.5, p.19"),
}
json.dump(status, open("/filesystem/constraint_families.json", "w"), indent=2)

print(f"families: {len(FAMILIES)}  citation check: {status['citation_check']}")
for f in FAMILIES:
    print(f'{f["id"]} | {f["clause"]:<34} | {f["family"][:52]:<52} | {f["value"][:44]:<44} | {f["applies"][:6]}')
if errors:
    for e in errors:
        print("MISSING IN SOURCE:", e)
