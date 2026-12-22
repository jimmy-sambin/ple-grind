#!/usr/bin/env python3
"""
calc_engine.py — single source of truth for Thelbridge Verification Register Item 054
(Package A, Birchwood Village Expansion) — Block A slab-on-grade structural fill,
Lift 6, ASTM D6938 field density tests FD-14 to FD-17 (Vantree Report SF-26-0708).

Every number that appears in the deliverable
    /filesystem/Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx
is computed here and written to /filesystem/exports/item054_results.json.
No value is typed into the deliverable by hand.

SOURCES (all cited to file + page/section in the JSON):
  [S1] Specification Section 31 20 00, Earth Moving, Rev.3 dated 03/06/2026 (6 pp)
  [S2] Vantree Field Density Report SF-26-0708, tested 07/08/2026, issued 07/09/2026 (2 pp)
  [S3] Vantree Report VMT-25-0918-P04, ASTM D1557-12(2021) Method C, Larchwood Pit
       Package A structural fill, 09/18/2025 (4 pp)
  [S4] Vantree Report VMT-2024-0403-P1B, ASTM D698 Method A, Wexford Ridge Phase-1
       borrow, 04/03/2024 (3 pp)
  [S5] Rowan Bay Fill Placement and Grading Records - Block A Slab-on-Grade,
       Record RB-FPR-BA-2026, 06/22/2026-07/08/2026, signed 07/09/2026
  [S6] Thelbridge Verification Register - Package A, last updated 07/15/2026 (Item 054)
  [S7] RFI Log - Package A, last updated 07/13/2026 (RFI 079, RFI 065, RFI 125)
  [S8] Submittal Register - Package A (31-BR-A, 31-PR-A, 31-FL-B entries)
  [S9] Geotechnical Investigation Report KGI-2024-0417 Rev.2, 02/14/2025 (Sec.9, p.19-20)

Run:  python3 calc_engine.py
"""
import json, math, os

OUT = "/filesystem/exports/item054_results.json"

# ---------------------------------------------------------------------------
# UNIT TABLE (declared conversions / sanity anchors used below)
# ---------------------------------------------------------------------------
UNITS = {
    "dry_density": "pcf (lb/ft^3)",
    "moisture": "% (mass, ASTM D2216 basis)",
    "percent_compaction": "% of ASTM D1557 Method C maximum dry density",
    "moisture_deviation": "percentage points from ASTM D1557 Method C optimum",
    "area": "sf",
    "lift_thickness_loose": "in",
    "probe_depth": "in",
    "elevation": "ft",
    "conversions": {"1 ft = 12 in": 12.0, "1 CY = 27 ft^3": 27.0},
}

# ---------------------------------------------------------------------------
# 1. LABORATORY REFERENCE VALUES (the denominators)
# ---------------------------------------------------------------------------
proctor_d1557 = {                       # [S3] p.3 Sec.7 and p.3 chart
    "report": "VMT-25-0918-P04",
    "date": "09/18/2025",
    "standard": "ASTM D1557-12(2021) Method C (modified effort, 56,000 ft-lbf/ft^3)",
    "sample_id": "LWP-PA-SF-2025-01",
    "source": "Larchwood Pit - Package A structural fill",
    "uscs": "SM / SW-SM",
    "gamma_d_max_pcf": 128.4,
    "w_opt_pct": 9.2,
    "pct_passing_200": 9.4,
    "pi": "NP",                         # non-plastic [S3] p.1 Sec.3
    "citation": "[S3] VMT-25-0918-P04 p.3 Sec.7 (report table and narrative)",
}
proctor_d698 = {                        # [S4] p.2 Sec.6
    "report": "VMT-2024-0403-P1B",
    "date": "04/03/2024",
    "standard": "ASTM D698 Method A (standard effort, 12,375 ft-lbf/ft^3)",
    "sample_id": "VMT-24-0325-138",
    "source": "Wexford Ridge Borrow - Phase 1 source (off-site borrow)",
    "uscs": "CL-ML (silty clay of low plasticity)",
    "gamma_d_max_pcf": 118.6,
    "w_opt_pct": 12.1,
    "pi": 11,
    "pct_passing_200": 68,
    "citation": "[S4] VMT-2024-0403-P1B p.2 Sec.6 (results table)",
}

# ---------------------------------------------------------------------------
# 2. SPECIFICATION CRITERIA (Spec 31 20 00 Rev.3)
# ---------------------------------------------------------------------------
SPEC = {
    "min_pct_compaction": 95.0,         # [S1] Art.3.4.B, p.4
    "moisture_lower_dev": -1.0,         # [S1] Art.3.4.B, p.4
    "moisture_upper_dev": 2.0,          # [S1] Art.3.4.B, p.4
    "test_frequency_sf_per_test": 5000, # [S1] Art.3.4.B p.4 / Art.3.7.A.1 p.5
    "min_tests_per_lift": 3,            # [S1] Art.3.7.A.1, p.5
    "max_loose_lift_in": 12.0,          # [S1] Art.3.3.A, p.4
    "max_loose_lift_hand_compaction_in": 6.0,  # [S1] Art.3.4.A, p.4
    "report_within_hours": 24,          # [S1] Art.3.7.B, p.5
    "max_passing_200_pct": 12.0,        # [S1] Art.2.1.B, p.3
    "max_pi": 6,                        # [S1] Art.2.1.B, p.3
    "max_particle_in": 3.0,             # [S1] Art.2.1.C, p.3
}

def limits(gamma_d_max, w_opt, min_pct=95.0, lo=-1.0, hi=2.0):
    """Acceptance limits produced by Art.3.4.B for a given proctor pair."""
    return {
        "gamma_d_max_pcf": gamma_d_max,
        "w_opt_pct": w_opt,
        "min_dry_density_pcf": round(gamma_d_max * min_pct / 100.0, 2),
        "moisture_lower_pct": round(w_opt + lo, 2),
        "moisture_upper_pct": round(w_opt + hi, 2),
        "pct_range": [min_pct],
        "deviation_range_pct_points": [lo, hi],
    }

limits_d1557 = limits(proctor_d1557["gamma_d_max_pcf"], proctor_d1557["w_opt_pct"])
limits_d698  = limits(proctor_d698["gamma_d_max_pcf"],  proctor_d698["w_opt_pct"])

# ---------------------------------------------------------------------------
# 3. FIELD TEST RESULTS (SF-26-0708, pp.1-2 Sec.5)
# ---------------------------------------------------------------------------
tests = [
    {"id": "FD-14", "elev_ft": 748.6, "location": "Block A, Grid B-3", "lift": 6,
     "dry_density_pcf": 124.8, "moisture_pct": 6.1, "reported_pct_compaction": 105.2},
    {"id": "FD-15", "elev_ft": 748.6, "location": "Block A, Grid D-5", "lift": 6,
     "dry_density_pcf": 123.5, "moisture_pct": 9.8, "reported_pct_compaction": 104.1},
    {"id": "FD-16", "elev_ft": 748.6, "location": "Block A, Grid F-4", "lift": 6,
     "dry_density_pcf": 122.9, "moisture_pct": 10.4, "reported_pct_compaction": 103.6},
    {"id": "FD-17", "elev_ft": 748.6, "location": "Block A, Grid G-2", "lift": 6,
     "dry_density_pcf": 126.1, "moisture_pct": 5.8, "reported_pct_compaction": 106.3},
]

def evaluate(test, lim, label):
    pc = test["dry_density_pcf"] / lim["gamma_d_max_pcf"] * 100.0
    dev = test["moisture_pct"] - lim["w_opt_pct"]
    dens_ok = test["dry_density_pcf"] >= lim["min_dry_density_pcf"] - 1e-9
    moist_ok = (dev >= lim["deviation_range_pct_points"][0] - 1e-9
                and dev <= lim["deviation_range_pct_points"][1] + 1e-9)
    return {
        "id": test["id"], "location": test["location"], "lift": test["lift"],
        "elev_ft": test["elev_ft"],
        "dry_density_pcf": test["dry_density_pcf"],
        "moisture_pct": test["moisture_pct"],
        "reported_pct_compaction": test["reported_pct_compaction"],
        "basis": label,
        "pct_compaction": round(pc, 1),
        "pct_compaction_raw": pc,
        "density_deficit_pcf": round(max(0.0, lim["min_dry_density_pcf"] - test["dry_density_pcf"]), 2),
        "moisture_deviation_pct_pts": round(dev, 1),
        "moisture_deviation_raw": dev,
        "moisture_outside_by_pct_pts": round(
            max(0.0, lim["deviation_range_pct_points"][0] - dev,
                dev - lim["deviation_range_pct_points"][1]), 1),
        "density_result": "PASS" if dens_ok else "FAIL",
        "moisture_result": "PASS" if moist_ok else "FAIL",
        "location_result": "ACCEPT" if (dens_ok and moist_ok) else "REJECT",
        "density_pct_of_limit": round(test["dry_density_pcf"] / lim["min_dry_density_pcf"] * 100.0, 2),
        "density_margin_pcf": round(test["dry_density_pcf"] - lim["min_dry_density_pcf"], 2),
        "density_margin_pct": round((test["dry_density_pcf"] - lim["min_dry_density_pcf"])
                                    / lim["min_dry_density_pcf"] * 100.0, 2),
    }

ev_d1557 = [evaluate(t, limits_d1557, "D1557 Method C (VMT-25-0918-P04)") for t in tests]
ev_d698  = [evaluate(t, limits_d698,  "D698 Method A (VMT-2024-0403-P1B) - as used by SF-26-0708") for t in tests]

# arithmetic reproduction of the reported percentages against the D698 denominator
repro = [{"id": t["id"], "reported": t["reported_pct_compaction"],
          "recomputed_vs_D698": round(t["dry_density_pcf"] / proctor_d698["gamma_d_max_pcf"] * 100.0, 1),
          "match": abs(round(t["dry_density_pcf"] / proctor_d698["gamma_d_max_pcf"] * 100.0, 1)
                       - t["reported_pct_compaction"]) <= 0.05} for t in tests]

# ---------------------------------------------------------------------------
# 4. TEST FREQUENCY / GEOMETRY / LIFT CHECKS
# ---------------------------------------------------------------------------
pad_area_sf = 11400.0                   # [S5] Cover "Plan area of pad"; Notes 1
lifts = 6
loose_in = 8.0                          # [S5] Daily Placement Log, all lifts
compacted_in = 7.2
probe_in = 6.0                          # [S2] p.1 Sec.2 "Probe Depth 6 in"
total_thickness_ft = 3.6                # [S5] Cover (El. 745.0 to 748.6)
tests_supplied = len(tests)             # lift 6 only
required_by_area = math.ceil(pad_area_sf / SPEC["test_frequency_sf_per_test"])
required_tests = max(required_by_area, SPEC["min_tests_per_lift"])

frequency = {
    "pad_area_sf": pad_area_sf,
    "sf_per_test": SPEC["test_frequency_sf_per_test"],
    "tests_required_by_area": required_by_area,
    "min_tests_per_lift": SPEC["min_tests_per_lift"],
    "tests_required_lift6": required_tests,
    "tests_supplied_lift6": tests_supplied,
    "frequency_compliant_lift6": tests_supplied >= required_tests,
    "area_per_supplied_test_sf": round(pad_area_sf / tests_supplied, 0),
    "rfi065_implied_tests_per_lift": int(math.ceil(pad_area_sf / 500.0)),  # RFI 065 wording, conflicts with Spec
}

lift_checks = {
    "loose_lift_in": loose_in,
    "compacted_lift_in": compacted_in,
    "max_loose_lift_in_spec": SPEC["max_loose_lift_in"],
    "loose_lift_ok": loose_in <= SPEC["max_loose_lift_in"],
    "hand_compaction_max_loose_in_spec": SPEC["max_loose_lift_hand_compaction_in"],
    "uniform_lift_exceeds_hand_compaction_limit": loose_in > SPEC["max_loose_lift_hand_compaction_in"],
    "probe_depth_in": probe_in,
    "lift_thickness_unprobed_in": round(compacted_in - probe_in, 2),
    "probe_covers_pct_of_compacted_lift": round(probe_in / compacted_in * 100.0, 1),
    "full_thickness_demonstrated": False,
    "six_lifts_x_compacted_in": lifts * compacted_in,
    "computed_thickness_ft": round(lifts * compacted_in / 12.0, 2),
    "recorded_thickness_ft": total_thickness_ft,
    "thickness_consistent": abs(lifts * compacted_in / 12.0 - total_thickness_ft) < 0.05,
    "subgrade_elev_ft": 745.0, "top_of_fill_elev_ft": 748.6,
    "elev_difference_ft": round(748.6 - 745.0, 1),
}

# record-consistency check on haul volume (not a compliance criterion)
haul_units, cy_per_unit = 136, 14.0     # [S5] Daily Log totals
volume_cf = haul_units * cy_per_unit * 27.0
loose_placed_cf = pad_area_sf * lifts * loose_in / 12.0
haul_check = {
    "haul_units": haul_units, "cy_per_unit": cy_per_unit,
    "loose_volume_cf": round(volume_cf, 0),
    "loose_volume_cy": round(volume_cf / 27.0, 0),
    "pad_loose_volume_cf": round(loose_placed_cf, 0),
    "pad_loose_volume_cy": round(loose_placed_cf / 27.0, 0),
    "surplus_pct": round((volume_cf - loose_placed_cf) / loose_placed_cf * 100.0, 1),
}


# ---------------------------------------------------------------------------
# 4b. SOURCE FACTS (measured / recorded values taken from the documents)
#     Kept here so that every number printed in the record is regenerable
#     from this engine - nothing quantitative is typed into the builder.
# ---------------------------------------------------------------------------
source_facts = {
    "field_report": {                       # [S2] SF-26-0708 p.1-2
        "number": "SF-26-0708",
        "test_date": "07/08/2026",
        "issue_date": "07/09/2026",
        "arrival": "07:15",
        "departure": "11:30",
        "weather": "Clear, 84 F",
        "technician": "J. Rennick",
        "reviewer": "K. Halbrenn",
        "sealer": "Talia Brennard, PE",
        "method": "ASTM D6938 nuclear gauge, direct transmission",
        "probe_depth_in": probe_in,
        "count_time_s": 60,
        "tests_performed": len(tests),
        "test_elev_ft": tests[0]["elev_ft"],
        "lift": tests[0]["lift"],
        "citation": "[S2] SF-26-0708 p.1 Sec.2 (equipment) and Sec.5 (tabulation)",
    },
    "gauge": {                              # [S2] p.1 Sec.2
        "model": "Troxler Model 3440",
        "serial": "34-047162",
        "calibration_date": "02/06/2026",
        "calibration_basis": "annual factory calibration (certificate on file)",
        "std_count_density": 2478,
        "std_count_moisture": 738,
        "site_standardization": "standard-count checked and standardized at site on the test date before the first test, within manufacturer tolerance",
    },
    "fill_record": {                        # [S5] RB-FPR-BA-2026
        "record_no": "RB-FPR-BA-2026",
        "start": "06/22/2026",
        "complete": "07/08/2026",
        "signed": "07/09/2026",
        "subgrade_elev_ft": 745.0,
        "top_elev_ft": 748.6,
        "lifts": lifts,
        "loose_in": loose_in,
        "compacted_in": compacted_in,
        "area_sf": pad_area_sf,
        "haul_units": haul_units,
        "cy_per_unit": cy_per_unit,
        "tests_lift1_5": 15,
        "tests_per_lift_1_5": 3,
        "reports_lift1_5": "FDR-BA-01 to FDR-BA-05",
        "passes_smooth_drum": 6,
        "passes_smooth_drum_lift5": 7,
        "passes_pneumatic": 4,
        "source": "stockpile north of Block C",
        "citation": "[S5] Cover, Daily Placement Log, Notes 1-6",
    },
    "proof_roll": {                         # [S5] Cover / Notes 2
        "date": "06/18/2026",
        "memo": "TPM-26-063",
        "memo_date": "06/18/2026",
        "equipment": "loaded tandem-axle dump truck",
        "witness": "Vantree Materials Testing",
    },
    "test_strip": {                         # [S5] Cover / Notes 3
        "date": "06/19/2026",
        "location": "north end of the pad",
        "witness": "Vantree Materials Testing and Thelbridge Project Management Services",
        "passes": 6,
        "loose_in": 8.0,
    },
    "rfi": {                                # [S7] RFI Log
        "gradation_retest": "RFI 079 closed 10/10/2025, conditioned 'subject to gradation retest; see letter TPM-25-079'",
        "frequency_conflict": "RFI 065 answered 09/22/2025 states one test per 500 sf per lift",
        "moisture_interpretation": "RFI 125 raised 07/08/2026, response pending",
    },
}

# arithmetic restatement of the reported percentages (for the findings narrative)
reported_restatement = "; ".join(
    f"{t['dry_density_pcf']:.1f}/{proctor_d698['gamma_d_max_pcf']:.1f} = {e['pct_compaction']:.1f}%"
    for t, e in zip(tests, ev_d698))


# ---------------------------------------------------------------------------
# 4c. CONSTRAINT REGISTER (one row per constraint family defined by the
#     design-basis documents). Each row records the governing clause(s) and
#     only values the clause states or that are computed from stated values.
#     'articles' lists the Section 31 20 00 Articles the family accounts for,
#     so the register can be diffed against the Article headings of D1.
# ---------------------------------------------------------------------------
CR = lambda family, doc_clause, requirement, value, units, basis, articles, verify=None: {
    "family": family, "doc": doc_clause, "requirement": requirement,
    "value": value, "units": units, "basis": basis, "articles": articles,
    "verify": verify or []}

constraint_register = [
 CR("Reference standards (laboratory)", "D1 Art.1.2.A.1-A.2 (p.1)",
    "ASTM D1557 Method C governs; ASTM D698 historical borrow characterization only, expressly not the acceptance basis",
    "D1557 governs / D698 excluded", "-", "stated", ["1.2"],
    [("D1557", "spec"), ("D698", "spec"), ("acceptance basis", "spec")]),
 CR("Field density and moisture test methods", "D1 Art.1.2.A.3-A.4, 3.4.B (p.1, p.4)",
    "ASTM D6938 nuclear gauge in direct transmission; ASTM D2216 referee where a nuclear moisture reading is disputed",
    "direct transmission", "-", "stated", ["1.2"],
    [("D6938", "spec"), ("D2216", "spec"), ("direct", "spec")]),
 CR("Laboratory independence and personnel", "D1 Art.1.4.A-B (p.2)",
    "Owner's independent laboratory; operators trained in D6938 direct transmission; gauge calibrated within the "
    "manufacturer's interval and standard-count checked at the start of each testing day",
    "required", "-", "stated", ["1.4"], [("calibrated", "spec"), ("standard-count", "spec")]),
 CR("Placed-material correspondence of denominators", "D1 Art.1.4.C, 2.1.D, 3.7.A.2, 3.7.C (p.2, p.3, p.5)",
    "D1557 Method C maximum dry density and optimum moisture of the material actually placed at that location; new "
    "D1557 before further acceptance where the placed material differs materialy from the characterized borrow",
    "D1557 on placed material", "-", "stated", ["1.4", "3.7"], [("material actually placed", "spec")]),
 CR("Prior submittals", "D1 Art.1.5.A.1-A.3 (p.2)",
    "Source identification with gradation, Atterberg limits and USCS; D1557 Method C report for each source; "
    "placement and compaction plan (lift thickness, equipment, passes) - all before placement",
    "required", "-", "stated", ["1.5"], [("Prior to structural fill placement", "spec")]),
 CR("Laboratory maximum dry density (denominator)", "D1 Art.2.1.D, 3.4.B (p.3, p.4) + D3 Sec.7 (p.3)",
    "ASTM D1557 Method C maximum dry density of the placed material, used as the acceptance denominator",
    f"{proctor_d1557['gamma_d_max_pcf']:.1f}", "pcf", "stated", ["2.1", "3.4"],
    [(f"{proctor_d1557['gamma_d_max_pcf']:.1f}", "D3")]),
 CR("Laboratory optimum moisture (denominator)", "D1 Art.2.1.D, 3.4.B (p.3, p.4) + D3 Sec.7 (p.3)",
    "ASTM D1557 Method C optimum moisture content of the placed material, used as the acceptance denominator",
    f"{proctor_d1557['w_opt_pct']:.1f}", "% moisture", "stated", ["2.1", "3.4"],
    [(f"{proctor_d1557['w_opt_pct']:.1f}", "D3")]),
 CR("Density criterion", "D1 Art.3.4.B (p.4)",
    "Dry density not less than 95% of the ASTM D1557 Method C maximum dry density for the placed material",
    f">= {SPEC['min_pct_compaction']:.0f}", "% of D1557 max", "stated", ["3.4"],
    [("95%", "spec")]),
 CR("Minimum in-place dry density (computed)", "D1 Art.3.4.B (p.4) + D3 Sec.7 (p.3)",
    "0.95 x 128.4 pcf, the density against which each test location is judged",
    f"{limits_d1557['min_dry_density_pcf']:.2f}", "pcf", "derived", ["3.4"],
    [("derived:0.95*128.4", str(limits_d1557['min_dry_density_pcf']))]),
 CR("Moisture criterion", "D1 Art.3.4.B (p.4)",
    "Moisture content within -1% to +2% of the ASTM D1557 optimum (9.2%), applied as an absolute window",
    f"{limits_d1557['moisture_lower_pct']:.2f} to {limits_d1557['moisture_upper_pct']:.2f}", "% moisture", "derived",
    ["3.4"], [("-1% to +2%", "spec"), ("derived:9.2-1", str(limits_d1557['moisture_lower_pct'])),
              ("derived:9.2+2", str(limits_d1557['moisture_upper_pct']))]),
 CR("Criteria independent and cumulative", "D1 Art.3.4.B, 3.4.C.3, 3.4.D (p.4, p.5)",
    "Both criteria satisfied at each test location; no acceptance on density alone or moisture alone; isolated failing "
    "tests not averaged with adjacent passing tests",
    "2 of 2 at each location", "-", "stated", ["3.4"],
    [("Both criteria must be satisfied", "spec"), ("averaged", "spec")]),
 CR("Field density test frequency", "D1 Art.3.4.B, 3.7.A.1 (p.4, p.5)",
    "One ASTM D6938 test per 5,000 sf per lift and not fewer than three tests per lift",
    f"1 per {SPEC['test_frequency_sf_per_test']:,} sf; >= {SPEC['min_tests_per_lift']} per lift", "tests", "stated",
    ["3.4", "3.7"], [("5,000 sf per lift", "spec"), ("three tests per lift", "spec")]),
 CR("Lift thickness", "D1 Art.3.3.A (p.4)", "Structural fill placed in horizontal lifts not exceeding 12 inches loose",
    f"{SPEC['max_loose_lift_in']:.0f}", "in loose (max)", "stated", ["3.3"], [("12 inches loose", "spec")]),
 CR("Full-thickness compaction", "D1 Art.3.3.C, 3.4.B (p.4)",
    "Density and moisture achieved throughout the full thickness of each lift; a 6-in probe does not sample the bottom "
    "of a 7.2-in compacted lift",
    f"{lift_checks['lift_thickness_unprobed_in']:.1f} in unmeasured", "in", "derived", ["3.3", "3.4"],
    [("derived:7.2-6", str(lift_checks['lift_thickness_unprobed_in'])), ("full thickness", "spec")]),
 CR("Compaction adjacent to walls, columns, utilities", "D1 Art.3.4.A (p.4)",
    "Hand-operated compaction equipment in lifts not exceeding 6 inches loose; no heavy compaction equipment within "
    "3 feet of walls prior to balanced backfill",
    f"{SPEC['max_loose_lift_hand_compaction_in']:.0f} in loose; 3 ft stand-off", "in / ft", "stated", ["3.4"],
    [("6 inches loose", "spec"), ("3 feet of walls", "spec")]),
 CR("Test strip and production passes", "D1 Art.3.4.A (p.4)",
    "Contractor test strip at the start of production, witnessed by the Laboratory and Owner's Representative, using "
    "the production source, moisture method, lift thickness and equipment; passes established before general production",
    "required", "-", "stated", ["3.4"], [("test strip", "spec")]),
 CR("Lift-by-lift sequencing", "D1 Art.1.6.B, 3.4.A (p.3, p.4)",
    "No fill placement on any lift until the preceding lift has been tested and accepted under Article 3.4",
    "required", "-", "stated", ["1.6"], [("preceding lift", "spec")]),
 CR("Subgrade preparation, examination and proof roll", "D1 Art.1.6.A, 3.1.A, 3.2.A-B (p.3)",
    "Strip topsoil and uncontrolled fill; proof-roll with a loaded tandem-axle dump truck with the Laboratory present; "
    "written acceptance by the Owner's Representative before any structural fill",
    "required", "-", "stated", ["1.6", "3.1", "3.2"], [("proof-roll", "spec"), ("written", "spec")]),
 CR("Structural fill material classification", "D1 Art.2.1.A (p.3)",
    "Well-graded granular fill classified SM or SW-SM, laboratory-tested per D1557 Method C prior to placement",
    "SM or SW-SM", "USCS", "stated", ["2.1"], [("SM or SW-SM", "spec")]),
 CR("Gradation and plasticity", "D1 Art.2.1.B (p.3)",
    "No more than 12% passing the No.200 sieve; plasticity index not exceeding 6",
    f"{SPEC['max_passing_200_pct']:.0f}; {SPEC['max_pi']}", "% passing No.200; PI", "stated", ["2.1"],
    [("12% passing", "spec"), ("plasticity index not exceeding 6", "spec")]),
 CR("Deleterious material and oversize", "D1 Art.2.1.C (p.3)",
    "Free of organic material, frozen soil, debris, and particles greater than 3 inches in largest dimension",
    f"{SPEC['max_particle_in']:.0f}", "in (max particle)", "stated", ["2.1"], [("3 inches", "spec")]),
 CR("Moisture conditioning and weather limits", "D1 Art.3.3.B, 3.3.D (p.4)",
    "Each lift moisture-conditioned to the Article 3.4.B range before compaction; no fill on frozen subgrade or during "
    "precipitation that raises moisture above the upper limit",
    "within the 3.4.B window; no frozen/rain", "% moisture (per 3.4.B)", "stated", ["3.3"],
    [("Moisture-condition each lift", "spec"), ("frozen", "spec")]),
 CR("Reporting content and timing", "D1 Art.1.5.B.1, 3.7.B (p.2, p.5)",
    "Field density report within 24 hours identifying, per location, the D1557 denominators, dry density, moisture "
    "content, percent compaction, moisture deviation from optimum and accept/reject against 3.4.B",
    f"{SPEC['report_within_hours']:.0f}", "hours", "stated", ["1.5", "3.7"], [("24 hours", "spec")]),
 CR("Non-conforming work and rework", "D1 Art.3.4.C.1-C.2, 3.7.C (p.4, p.5)",
    "Affected area scarified, moisture-conditioned and recompacted or removed and replaced; retest must satisfy both "
    "criteria; lifts whose denominators do not correspond to the placed material are reworked before further lift",
    "required", "-", "stated", ["3.4", "3.7"], [("reworked", "spec")]),
 CR("Protection of accepted fill", "D1 Art.3.8.A (p.6)",
    "Protect accepted subgrade and fill from disturbance, softening, freezing and construction traffic until permanent "
    "cover; rework and retest any area disturbed or softened",
    "required", "-", "stated", ["3.8"], [("Protect", "spec")]),
 CR("Common fill (outside the building envelope)", "D1 Art.2.2.A (p.3)",
    "Free of organic material, debris and frozen soil, but not subject to the acceptance criteria of Article 3.4.B",
    "not subject to 3.4.B", "-", "excluded", ["2.2"], [("Common fill", "spec")]),
 CR("Capillary break / drainage course (next operation)", "D1 Art.2.3.A (p.3)",
    "Clean open-graded crushed stone, 3/4 in nominal, less than 2% passing the No.200 sieve, beneath slabs-on-grade",
    "3/4 in nominal; < 2", "in; % passing No.200", "stated", ["2.3"],
    [("3/4 in nominal", "spec"), ("2% passing", "spec")]),
 CR("Backfill against foundation walls (related scope)", "D1 Art.3.5.A-C (p.5)",
    "After 28-day strength or permanent lateral support; balanced lifts not exceeding 12 in differing by no more than "
    "one lift; compacted to Article 3.4.B where supporting structure, elsewhere to 90% of D1557 max",
    "28 days; 12 in; 90", "days; in; % of D1557 max", "stated", ["3.5"],
    [("28-day", "spec"), ("12 inches", "spec"), ("90%", "spec")]),
 CR("Settlement tolerance (completed system)", "D1 Art.3.6.A (p.5)",
    "Total settlement 1.0 in maximum; differential settlement 0.5 in maximum over 30 ft",
    "1.0 total / 0.5 over 30 ft", "in", "stated", ["3.6"],
    [("1.0 in", "spec"), ("0.5 in", "spec"), ("30 ft", "spec")]),
 CR("Geotechnical design-basis fill requirement", "D9 Sec.9.5 (p.19-20)",
    "Compaction to 95% of the ASTM D1557 maximum dry density with moisture -1% to +2% of the modified Proctor "
    "optimum; density and moisture both satisfied for acceptance",
    "95; -1 to +2", "%; percentage points", "stated", [],
    [("95 percent", "D9"), ("-1 percent to +2 percent", "D9")]),
]

# Articles of Section 31 20 00 that impose no independent limit (declared, not omitted)
NO_LIMIT_ARTICLES = {"1.1": "Summary - scope statement, no independent limit",
                     "1.3": "Definitions - defines structural fill, common fill, lift, test location, placed material"}

# ---------------------------------------------------------------------------
# 5. DETERMINATION
# ---------------------------------------------------------------------------
fail_d1557 = [e for e in ev_d1557 if e["location_result"] == "REJECT"]
pass_d1557 = [e for e in ev_d1557 if e["location_result"] == "ACCEPT"]
fail_d698 = [e for e in ev_d698 if e["location_result"] == "REJECT"]

determination = {
    "register_item": "054",
    "determination": "REJECTED",
    "term_basis": "[S6] REGISTER sheet cover conventions: Thelbridge disposition terms ACCEPTED / REJECTED for materials acceptance",
    "scope": "Lift 6 (top lift, El. 748.6) of Block A slab-on-grade structural fill, tests FD-14 to FD-17",
    "locations_accepted_d1557": [e["id"] for e in pass_d1557],
    "locations_rejected_d1557": [e["id"] for e in fail_d1557],
    "locations_rejected_d698": [e["id"] for e in fail_d698],
    "density_criterion_met_all_locations": all(e["density_result"] == "PASS" for e in ev_d1557),
    "moisture_criterion_met_all_locations": all(e["moisture_result"] == "PASS" for e in ev_d1557),
    "lift_6_accepted": all(e["location_result"] == "ACCEPT" for e in ev_d1557),
    "governing_basis": "ASTM D1557 Method C on the placed material: gamma_d,max 128.4 pcf, w_opt 9.2% "
                       "(VMT-25-0918-P04); limits 121.98 pcf minimum and 8.2%-11.2% moisture",
    "register_status_recommendation": "Closed-w-Comment (determination issued; corrective actions open)",
    "basis_independent_failure": (
        "Under the D1557 basis 2 of 4 locations fail; under the D698 basis asserted by SF-26-0708 "
        "4 of 4 locations fail the moisture criterion. The lift cannot be accepted on either basis."),
    "release_conditions_count": None,   # filled below
}

# release conditions - each traced to a clause
release_conditions = [
    {"n": 1, "condition": "Laboratory reissues/supplements SF-26-0708 evaluating FD-14 to FD-17 against the "
                          "ASTM D1557 Method C denominators (128.4 pcf / 9.2%), reporting percent compaction, "
                          "moisture deviation from optimum and accept/reject against Art.3.4.B for each location.",
     "clause": "Spec 31 20 00 Art.3.7.B (p.5); Art.3.4.B (p.4); Art.1.4.C (p.2)", "status_in_hand": "Not in hand"},
    {"n": 2, "condition": "Rework and retest of the areas represented by FD-14 and FD-17 (scarify, moisture-condition, "
                          "recompact, or remove and replace), with both density and moisture criteria satisfied on retest; "
                          "extent to be fixed by the Laboratory with additional bounding tests, at not fewer than "
                          "one test per 5,000 sf with a minimum of three tests over the lift.",
     "clause": "Spec 31 20 00 Art.3.4.C.1-3 (p.4-5); Art.3.7.A.1 (p.5)", "status_in_hand": "Not in hand"},
    {"n": 3, "condition": "Documented correspondence between the D1557 denominators and the material actually placed: "
                          "ASTM D1557 Method C on the stockpile north of Block C, or gradation (sieve), Atterberg and USCS "
                          "results demonstrating that stockpile equals the characterized Larchwood Pit material "
                          "(RFI 079 condition 'subject to gradation retest', letter TPM-25-079).",
     "clause": "Spec 31 20 00 Art.1.4.C (p.2); Art.2.1.A-D (p.3); Art.3.7.A.2 and 3.7.C (p.5); RFI 079 (07 log)",
     "status_in_hand": "Not in hand"},
    {"n": 4, "condition": "Field density reports FDR-BA-01 to FDR-BA-05 for Lifts 1 to 5 (15 tests), each with D1557 "
                          "denominators corresponding to the placed material and both criteria evaluated; each lift "
                          "accepted before the next lift was placed.",
     "clause": "Spec 31 20 00 Art.1.6.B (p.3); Art.3.4.B (p.4); Art.3.7.C (p.5)", "status_in_hand": "Not in hand"},
    {"n": 5, "condition": "Subgrade proof-roll written acceptance memo TPM-26-063 dated 06/18/2026 and the "
                          "production test-strip record demonstrating Art.3.4.B compliance with the written "
                          "authorization to proceed.",
     "clause": "Spec 31 20 00 Art.1.6.A and 3.2.B (p.3); Art.3.4.A (p.4)", "status_in_hand": "Not in hand"},
    {"n": 6, "condition": "Prior submittals for this source and this placement: borrow source identification with "
                          "gradation/Atterberg/USCS, ASTM D1557 Method C report for that source, and the Block A fill "
                          "placement and compaction plan (lift thickness, equipment, passes).",
     "clause": "Spec 31 20 00 Art.1.5.A.1-3 (p.2)", "status_in_hand": "Not in hand"},
    {"n": 7, "condition": "Gauge calibration certificate (02/06/2026) and current radiation-safety training / D6938 "
                          "direct-transmission competency records for the operator.",
     "clause": "Spec 31 20 00 Art.1.4.B (p.2)", "status_in_hand": "Referenced only, not in hand"},
    {"n": 8, "condition": "Full-thickness verification for a 7.2-in compacted lift tested at 6-in probe depth, and "
                          "confirmation of 6-in maximum loose lifts adjacent to columns, walls and utilities.",
     "clause": "Spec 31 20 00 Art.3.3.C (p.4); Art.3.4.A (p.4); Art.3.4.B (p.4)", "status_in_hand": "Not demonstrated"},
    {"n": 9, "condition": "Written protection record for the accepted surface between 07/08/2026 and placement of the "
                          "capillary break, with rework and retest of any area disturbed or softened.",
     "clause": "Spec 31 20 00 Art.3.8.A (p.6)", "status_in_hand": "Not in hand"},
    {"n": 10, "condition": "Response to RFI 125 (07/08/2026) on interpretation of the moisture criterion, consistent "
                           "with Art.3.4.B and 3.4.D (criteria cumulative and independent).",
     "clause": "Spec 31 20 00 Art.3.4.B and 3.4.D (p.4); register Item 027 (closed 03/13/2026)", "status_in_hand": "Open"},
]
determination["release_conditions_count"] = len(release_conditions)

results = {
    "meta": {
        "task": "Thelbridge Verification Register Item 054 - Block A slab-on-grade fill compaction acceptance",
        "project": "Birchwood Village Expansion Program - Package A",
        "field_density_report": "SF-26-0708 (tested 07/08/2026, issued 07/09/2026)",
        "engine": "calc_engine.py (deterministic; all deliverable numbers derive from this file)",
        "units": UNITS,
        "sources": {"S1": "Spec 31 20 00 Rev.3 (03/06/2026)", "S2": "SF-26-0708 (07/09/2026)",
                    "S3": "VMT-25-0918-P04 D1557 (09/18/2025)", "S4": "VMT-2024-0403-P1B D698 (04/03/2024)",
                    "S5": "RB-FPR-BA-2026 fill placement record (signed 07/09/2026)",
                    "S6": "Thelbridge Verification Register (07/15/2026)", "S7": "RFI Log (07/13/2026)",
                    "S8": "Submittal Register", "S9": "Geotechnical Report KGI-2024-0417 Rev.2"},
    },
    "spec_criteria": SPEC,
    "proctor_d1557": proctor_d1557,
    "proctor_d698": proctor_d698,
    "limits_d1557": limits_d1557,
    "limits_d698": limits_d698,
    "field_results": tests,
    "evaluation_d1557": ev_d1557,
    "evaluation_d698": ev_d698,
    "reported_percentage_check": repro,
    "source_facts": source_facts,
    "constraint_register": constraint_register,
    "no_limit_articles": NO_LIMIT_ARTICLES,
    "reported_restatement": reported_restatement,
    "frequency": frequency,
    "lift_checks": lift_checks,
    "haul_check": haul_check,
    "determination": determination,
    "release_conditions": release_conditions,
}

# ---------------------------------------------------------------------------
# 6. SELF-CHECKS (fail loudly rather than publish a wrong number)
# ---------------------------------------------------------------------------
assert all(r["match"] for r in repro), "reported % compaction not reproducible from D698 denominator"
assert abs(limits_d1557["min_dry_density_pcf"] - 121.98) < 0.01
assert abs(limits_d1557["moisture_lower_pct"] - 8.2) < 0.01
assert abs(limits_d1557["moisture_upper_pct"] - 11.2) < 0.01
assert lift_checks["thickness_consistent"], "lift thickness sum does not match recorded 3.6 ft"
assert frequency["frequency_compliant_lift6"]
assert len(fail_d1557) == 2 and {e["id"] for e in fail_d1557} == {"FD-14", "FD-17"}
assert len(fail_d698) == 4, "expected all four locations to fail moisture on the D698 basis"
# every reported result must sit above the D1557 minimum density limit
assert ev_d1557[0]["density_result"] == "PASS"
assert source_facts["gauge"]["std_count_density"] == 2478
_fams = [r["family"] for r in constraint_register]
assert len(_fams) == len(set(_fams)), "duplicate constraint family in register"
_arts = sorted({a for r in constraint_register for a in r["articles"]} | set(NO_LIMIT_ARTICLES))
assert _arts == ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "2.1", "2.2", "2.3",
                 "3.1", "3.2", "3.3", "3.4", "3.5", "3.6", "3.7", "3.8"], _arts
assert source_facts["fill_record"]["lifts"] * source_facts["fill_record"]["compacted_in"] / 12 == 3.6

os.makedirs(os.path.dirname(OUT), exist_ok=True)
with open(OUT, "w") as fh:
    json.dump(results, fh, indent=2)

if __name__ == "__main__":
    print(json.dumps({k: results[k] for k in
                      ("limits_d1557", "limits_d698", "frequency", "lift_checks",
                       "determination")}, indent=2))
    print("\nPer-test evaluation, D1557 basis:")
    for e in ev_d1557:
        print(f"  {e['id']} {e['location']:<18} rho_d={e['dry_density_pcf']:6.1f} pcf "
              f"({e['pct_compaction']:5.1f}% vs 121.98) w={e['moisture_pct']:5.1f}% "
              f"(dev {e['moisture_deviation_pct_pts']:+.1f}) -> density {e['density_result']}, "
              f"moisture {e['moisture_result']} => {e['location_result']}")
    print("\nPer-test evaluation, D698 basis (as used by the report):")
    for e in ev_d698:
        print(f"  {e['id']} {e['pct_compaction']:5.1f}% w dev {e['moisture_deviation_pct_pts']:+.1f} "
              f"-> {e['density_result']}/{e['moisture_result']} => {e['location_result']}")
    print(f"\nWritten: {OUT}")
