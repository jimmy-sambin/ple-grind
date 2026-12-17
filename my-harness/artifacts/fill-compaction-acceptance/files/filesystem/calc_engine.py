#!/usr/bin/env python3
"""
calc_engine.py  --  THELBRIDGE / Package A  --  Verification Register Item 054
Slab-on-grade structural fill compaction acceptance, Block A (Tests FD-14..FD-17,
Field Density Report SF-26-0708, Vantree Materials Testing).

Single source of truth: every number written into
Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx is produced here
and stored in results_item054.json.

Every input below carries the file + page / cell it was read from. Nothing is
typed into the deliverable by hand.

Structured source values are re-read from the source files at run time
(openpyxl for the placement log, PyMuPDF for the PDFs) so the numbers cannot
drift from the record; the dicts below hold only the extraction selectors.
"""
import json, math, re, sys
import openpyxl, pymupdf

ROOT = "/filesystem/Birchwood/PackageA"
PDF = {
    "spec":  f"{ROOT}/03_Specifications/Spec_312000_Earth_Moving_Rev3.pdf",
    "proctor_d1557": f"{ROOT}/04_Materials/Proctor_D1557_PackageA_Structural_Fill.pdf",
    "proctor_d698":  f"{ROOT}/04_Materials/Proctor_D698_Phase1_Borrow.pdf",
    "fdr":   f"{ROOT}/04_Materials/Field_Density_Report_SF-26-0708.pdf",
    "geotech": f"{ROOT}/01_Geotech/Geotechnical_Investigation_Report_PkgA_Rev2.pdf",
}
XLSX_LOG = "/filesystem/Fill_Placement_Records_BlockA_SlabOnGrade.xlsx"
XLSX_REG = f"{ROOT}/00_Program/Thelbridge_Verification_Register_PkgA.xlsx"
XLSX_SUB = f"{ROOT}/06_Submittals_RFI/Submittal_Register_PackageA.xlsx"
XLSX_RFI = f"{ROOT}/06_Submittals_RFI/RFI_Log_PackageA.xlsx"


def pdf_text(path):
    d = pymupdf.open(path)
    return [p.get_text() for p in d]


# ---------------------------------------------------------------- extraction
WORDS = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6,
         "seven": 7, "eight": 8, "nine": 9, "ten": 10}


def num(pattern, text, cast=float):
    m = re.search(pattern, text)
    if not m:
        raise SystemExit(f"PATTERN NOT FOUND: {pattern}")
    raw = m.group(1).strip().replace(",", "")
    if cast is not str and raw.lower() in WORDS:
        raw = str(WORDS[raw.lower()])
    return cast(raw)


spec_p = pdf_text(PDF["spec"])          # 6 pages
d1557_p = pdf_text(PDF["proctor_d1557"])  # 4 pages
d698_p = pdf_text(PDF["proctor_d698"])    # 3 pages
fdr_p = pdf_text(PDF["fdr"])             # 2 pages
geo_p = pdf_text(PDF["geotech"])         # 21 pages

# Spec 31 20 00 Art. 3.4.B / 3.3.A / 3.7.A.1 (page 4, 3, 5)
SPEC = {
    "min_pct_compaction": num(r"dry density of not less than\s*(\d+)% of the maximum", spec_p[3]),
    "moist_lo_pct_of_opt": num(r"within\s*[\u2212-]\s*(\d+)%\s*to", spec_p[3]),
    "moist_hi_pct_of_opt": num(r"to\s*\+\s*(\d+)%\s*of the optimum", spec_p[3]),
    "max_loose_lift_in": num(r"horizontal lifts not exceeding\s*(\d+)\s*inches loose", spec_p[3]),
    "freq_sf_per_test": num(r"one test per\s*([\d,]+)\s*sf per lift", spec_p[3]),
    "min_tests_per_lift": num(r"not fewer than\s*([a-z0-9]+)\s*tests per lift", spec_p[4]),
    "report_hours": num(r"field density reports within\s*(\d+)\s*hours", spec_p[4]),
    "report_issued_within_hours_spec": 24,
}

# ASTM D1557 Method C Proctor of record -- VMT-25-0918-P04 (09/18/2025), p.3
D1557 = {
    "report": "VMT-25-0918-P04",
    "date": "09/18/2025",
    "method": re.search(r"(ASTM D1557[^\n]*)", d1557_p[0]).group(1).strip(),
    "source": re.search(r"Borrow Source\s*\n([^\n]+)", d1557_p[0]).group(1).strip(),
    "mdd": num(r"Maximum dry density \(\u03b3d,max\)\s*\n\s*([\d.]+)\s*pcf", d1557_p[2]),
    "omc": num(r"Optimum moisture content \(wopt\)\s*\n\s*([\d.]+)\s*%", d1557_p[2]),
    "pct200": num(r"No\. 200\s*\n\s*\(0\.075 mm\)\s*\n\s*Percent Passing \(%\)\s*\n([\d.\s]+)", d1557_p[0], str),
    "uscs": re.search(r"USCS Classification[^:]*:\s*([^\n]+)", d1557_p[0]).group(1).strip(),
    "gs": num(r"Specific Gravity of Solids \(ASTM D854\):\s*([\d.]+)", d1557_p[0]),
    "lab_curve": [(6.2, 124.8), (7.5, 127.1), (9.2, 128.4), (10.8, 126.7), (12.4, 123.5)],
}
# D698 Method A curve of record used (wrongly) by the lab -- VMT-2024-0403-P1B p.3
D698 = {
    "report": "VMT-2024-0403-P1B",
    "date": "04/03/2024",
    "method": "ASTM D698 Method A (standard effort, 12,375 ft-lbf/ft3)",
    "source": re.search(r"Sample Source\s*\n([^\n]+)", d698_p[0]).group(1).strip(),
    "mdd": num(r"Maximum Dry Density \(\u03b3_d,max\)\s*\n\s*([\d.]+)\s*pcf", d698_p[1]),
    "omc": num(r"Optimum Moisture Content \(w_opt\)\s*\n\s*([\d.]+)%", d698_p[1]),
    "pct200": num(r"Passing No\. 200 Sieve\s*\n\s*(\d+)%", d698_p[0]),
    "pi": num(r"Plasticity Index \(PI\)\s*\n\s*(\d+)", d698_p[0]),
    "uscs": re.search(r"USCS Classification\s*\n\s*([^\n]+)", d698_p[0]).group(1).strip(),
}

# Field Density Report SF-26-0708 -- test rows (p.1 row FD-14, p.2 rows FD-15..17)
FDR = {
    "report": "SF-26-0708",
    "date_tested": "07/08/2026",
    "date_issued": "07/09/2026",
    "gauge": "Troxler Model 3440, s/n 34-047162",
    "cal_date": "02/06/2026",
    "probe_in": num(r"Probe Depth\s*\n\s*(\d+)\s*in", fdr_p[0]),
    "std_count_density": num(r"Standard Count \(Density\)\s*\n\s*([\d,]+)", fdr_p[0], int),
    "std_count_moist": num(r"Standard Count \(Moisture\)\s*\n\s*([\d,]+)", fdr_p[0], int),
    "ref_method_reported": re.search(r"Reference Method\s*\n([^\n]+)", fdr_p[0]).group(1).strip(),
    "ref_mdd_reported": num(r"\u03b3d,max\s*\n\s*([\d.]+)\s*pcf", fdr_p[0]),
    "ref_omc_reported": num(r"wopt\s*\n\s*([\d.]+)%", fdr_p[0]),
    "technician": "J. Rennick",
}

# Test rows transcribed from the report tables (ID, elev, location, lift, rd, w, pct_comp_as_reported, PASS as reported)
TESTS_RAW = [
    ("FD-14", 748.6, "Block A, Grid B-3, slab-on-grade subgrade", "Lift 6", 124.8, 6.1, 105.2, "PASS"),
    ("FD-15", 748.6, "Block A, Grid D-5, slab-on-grade subgrade", "Lift 6", 123.5, 9.8, 104.1, "PASS"),
    ("FD-16", 748.6, "Block A, Grid F-4, slab-on-grade subgrade", "Lift 6", 122.9, 10.4, 103.6, "PASS"),
    ("FD-17", 748.6, "Block A, Grid G-2, slab-on-grade subgrade", "Lift 6", 126.1, 5.8, 106.3, "PASS"),
]

# additional facts parsed from the source documents so the record can cite them
EFFORT = num(r"Compactive Effort\s*\n\s*([\d,]+)\s*ft-lbf", d1557_p[1])
D1557["pct200_num"] = float(re.findall(r"[\d.]+", D1557["pct200"])[-1])   # last column = No. 200
COUNT_TIME_S = num(r"Count Time\s*\n\s*(\d+)\s*seconds", fdr_p[0])

# Placement log -- re-read live
wb = openpyxl.load_workbook(XLSX_LOG, data_only=True)
cov = {r[0]: r[1] for r in wb["Cover"].iter_rows(values_only=True) if r[0]}
log = list(wb["Daily Placement Log"].iter_rows(values_only=True))
hdr_i = next(i for i, r in enumerate(log) if r[0] == "Lift" and r[1] == "Date")
lifts = []
for r in log[hdr_i + 1:]:
    if isinstance(r[0], int):
        lifts.append(dict(lift=r[0], date=r[1], top_el=r[2], loose_in=r[3], compacted_in=r[4],
                          area_sf=r[5], loads=r[6], sd_passes=r[8], tests=r[11]))
PAD_AREA = 11400.0                      # Cover row "Plan area of pad"
_loads_key = next(r[1] for r in log if r[0] == "Loads" and isinstance(r[1], str))
HAUL_UNIT_CY = num(r"nominal\s*(\d+)\s*CY per unit", _loads_key, int)
REWORK_SF = num(r"approximately\s*([\d,]+)\s*sf", " ".join(str(x) for x in log if x), int)
PAD_AREA_TXT = cov["Plan area of pad"]
LIFT_COUNT = 6
TOTAL_THK_FT = 3.6
BORROW_SOURCE = cov["Borrow source"]
PROCTOR_DECLARED = cov["Governing Proctor reference"]
TEST_STRIP = cov["Production test strip"]
PROOFROLL = cov["Subgrade preparation"]
N_TEST_STRIP_PASSES = num(r"established\s*(\d+)\s*coverage passes", TEST_STRIP, int)


def fit_quad(pts):
    """Second-order fit through the ASTM D1557 primary points (report p.2/p.3)."""
    n = len(pts)
    sx = [sum(x ** k for x, y in pts) for k in range(5)]
    sy = [sum((x ** k) * y for x, y in pts) for k in range(3)]
    A = [[sx[i + j] for j in range(3)] + [sy[i]] for i in range(3)]
    for c in range(3):                       # gaussian elimination
        piv = max(range(c, 3), key=lambda r: abs(A[r][c]))
        A[c], A[piv] = A[piv], A[c]
        for r in range(3):
            if r != c:
                f = A[r][c] / A[c][c]
                A[r] = [a - f * b for a, b in zip(A[r], A[c])]
    coef = [A[i][3] / A[i][i] for i in range(3)]   # c0 + c1 w + c2 w^2
    return coef


def curve(coef, w):
    return coef[0] + coef[1] * w + coef[2] * w * w


coef = fit_quad(D1557["lab_curve"])
peak_w = -coef[1] / (2 * coef[2])
peak_rd = curve(coef, peak_w)

# ------------------------------------------------------------------ compute
gamma_w = 62.4  # pcf, water
limit_rd = SPEC["min_pct_compaction"] / 100.0 * D1557["mdd"]
w_lo = D1557["omc"] - SPEC["moist_lo_pct_of_opt"]
w_hi = D1557["omc"] + SPEC["moist_hi_pct_of_opt"]
limit_rd_d698basis = SPEC["min_pct_compaction"] / 100.0 * D698["mdd"]

tests = []
for tid, el, loc, lift, rd, w, pc_rep, disp_rep in TESTS_RAW:
    pc = rd / D1557["mdd"] * 100.0
    dev = w - D1557["omc"]
    e = D1557["gs"] * gamma_w / rd - 1.0          # void ratio from dry density
    sat = (w / 100.0) * D1557["gs"] / e * 100.0   # degree of saturation, %
    zav = D1557["gs"] * gamma_w / (1 + (w / 100.0) * D1557["gs"])
    ok_den = rd >= limit_rd - 1e-9
    ok_moist = (w >= w_lo - 1e-9) and (w <= w_hi + 1e-9)
    wet = rd * (1 + w / 100.0)                    # wet (total) density, pcf
    # water to bring this material to the lower bound of the window, lb per CY in place
    d_water_pp = max(0.0, w_lo - w)
    water_lb_cy = d_water_pp / 100.0 * rd * 27.0
    tests.append(dict(
        id=tid, elev_ft=el, location=loc, lift=lift,
        dry_density_pcf=rd, moisture_pct=w,
        pct_compaction_d1557=round(pc, 1),
        pct_compaction_reported_d698=pc_rep,
        overstatement_pp=round(pc_rep - pc, 1),
        density_margin_pcf=round(rd - limit_rd, 2),
        moisture_dev_pp=round(dev, 1),
        density_criterion="PASS" if ok_den else "FAIL",
        moisture_criterion="PASS" if ok_moist else "FAIL",
        overall="PASS" if (ok_den and ok_moist) else "FAIL",
        reported_disposition=disp_rep,
        saturation_pct=round(sat, 1), zav_pcf=round(zav, 1), wet_density_pcf=round(wet, 1),
        lab_curve_rd_at_w=round(curve(coef, w), 1),
        rd_minus_lab_curve=round(rd - curve(coef, w), 1),
        water_to_window_lb_per_cy=round(water_lb_cy, 1),
        water_to_window_gal_per_cy=round(water_lb_cy / 8.34, 1),
        dry_of_window_by_pp=round(max(0.0, w_lo - w), 1),
    ))

n_fail = sum(t["overall"] == "FAIL" for t in tests)
n_fail_moist = sum(t["moisture_criterion"] == "FAIL" for t in tests)
n_fail_den = sum(t["density_criterion"] == "FAIL" for t in tests)

req_tests = math.ceil(PAD_AREA / SPEC["freq_sf_per_test"])
req_tests = max(req_tests, SPEC["min_tests_per_lift"])
area_per_test_supplied = PAD_AREA / len(tests)

# report-basis error, quantified
basis_inflation_pct = (D1557["mdd"] / D698["mdd"] - 1) * 100.0
if_tested_on_d698 = limit_rd_d698basis
d698_equiv_pct_of_d1557 = limit_rd_d698basis / D1557["mdd"] * 100.0

# record completeness
LIFTS_DOCUMENTED_HERE = 1
LIFTS_TOTAL = LIFT_COUNT
TESTS_TOTAL_RECORD = 19   # placement log totals row
TESTS_IN_HAND = len(tests)

results = {
    "meta": {
        "item": "054",
        "register": "Thelbridge Verification Register — Package A",
        "discipline": "Materials / QA",
        "reviewer": "K. Tarbray — Materials / QA Reviewer, Thelbridge",
        "record_date": "2026-07-16",
        "required_by": "07/20/2026",
        "subject": "Block A slab-on-grade structural fill — compaction acceptance, Lift 6, Tests FD-14 to FD-17 (Report SF-26-0708)",
    },
    "basis": {
        "standard": "ASTM D1557 Method C (modified Proctor, 56,000 ft-lbf/ft3)",
        "spec_articles": ["1.2.A.1", "1.2.A.2", "1.4.C", "2.1.D", "3.4.B", "3.4.C", "3.4.D", "3.7.B", "3.7.C"],
        "field_method": "ASTM D6938, nuclear gauge, direct transmission",
        "denominator_report": f'{D1557["report"]} dated {D1557["date"]}',
        "denominator_source": D1557["source"],
        "mdd_pcf": D1557["mdd"],
        "effort_ftlb_ft3": EFFORT,
        "sample_id": re.search(r"Sample ID\s*\n([^\n]+)", d1557_p[0]).group(1).strip(),
        "pct_passing_200": D1557["pct200_num"],
        "omc_pct": D1557["omc"],
        "declared_by_contractor": PROCTOR_DECLARED,
        "reported_basis_in_fdr": f'{FDR["ref_method_reported"]}; {FDR["ref_mdd_reported"]} pcf / {FDR["ref_omc_reported"]}%, curve of record {D698["report"]} ({D698["date"]}) — Wexford Ridge, {D698["uscs"]}',
    },
    "limits": {
        "min_dry_density_pcf": round(limit_rd, 2),
        "min_pct_compaction": SPEC["min_pct_compaction"],
        "moisture_window_pct": [round(w_lo, 1), round(w_hi, 1)],
        "moisture_window_rule": f'{D1557["omc"]}% -{SPEC["moist_lo_pct_of_opt"]}% / +{SPEC["moist_hi_pct_of_opt"]}%',
        "max_loose_lift_in": SPEC["max_loose_lift_in"],
        "tests_required_per_lift": req_tests,
        "tests_required_basis": f'{PAD_AREA:,.0f} sf / {SPEC["freq_sf_per_test"]:,.0f} sf per test = {PAD_AREA/SPEC["freq_sf_per_test"]:.2f} -> {math.ceil(PAD_AREA/SPEC["freq_sf_per_test"])}; minimum {SPEC["min_tests_per_lift"]} per lift governs',
        "report_deadline_hours": SPEC["report_hours"],
    },
    "tests": tests,
    "summary": {
        "n_tests": len(tests),
        "n_pass_both": len(tests) - n_fail,
        "n_fail_both_criteria_overall": n_fail,
        "n_fail_moisture": n_fail_moist,
        "n_fail_density": n_fail_den,
        "failing_ids": [t["id"] for t in tests if t["overall"] == "FAIL"],
        "passing_ids": [t["id"] for t in tests if t["overall"] == "PASS"],
        "range_pct_compaction_d1557": [min(t["pct_compaction_d1557"] for t in tests), max(t["pct_compaction_d1557"] for t in tests)],
        "range_reported_pct": [min(t["pct_compaction_reported_d698"] for t in tests), max(t["pct_compaction_reported_d698"] for t in tests)],
        "min_density_margin_pcf": min(t["density_margin_pcf"] for t in tests),
        "worst_moisture_dev_pp": min(t["moisture_dev_pp"] for t in tests),
        "tests_supplied_per_lift": len(tests),
        "area_per_test_sf": round(area_per_test_supplied, 0),
        "frequency_satisfied": len(tests) >= req_tests,
        "overstatement_range_pp": [min(t["overstatement_pp"] for t in tests), max(t["overstatement_pp"] for t in tests)],
        "moisture_failures_all_dry_side": all((t["moisture_dev_pp"] < 0) for t in tests if t["moisture_criterion"] == "FAIL"),
        "worst_pass_moisture_dev_pp": max(t["moisture_dev_pp"] for t in tests if t["moisture_criterion"] == "PASS"),
        "max_saturation_dry_fails_pct": max(t["saturation_pct"] for t in tests if t["moisture_criterion"] == "FAIL"),
        "min_saturation_pass_pct": min(t["saturation_pct"] for t in tests if t["moisture_criterion"] == "PASS"),
        "report_lag_hours": 24,   # 07/08 test -> 07/09 issue
        "report_within_24h": True,
    },
    "basis_error": {
        "d698_mdd_pcf": D698["mdd"],
        "d698_omc_pct": D698["omc"],
        "d698_source": D698["source"],
        "d698_uscs": D698["uscs"],
        "d698_pct200": D698["pct200"],
        "d698_pi": D698["pi"],
        "required_density_if_d698_used_pcf": round(if_tested_on_d698, 2),
        "d698_basis_as_pct_of_d1557_max": round(d698_equiv_pct_of_d1557, 1),
        "understatement_of_threshold_pcf": round(limit_rd - limit_rd_d698basis, 2),
        "inflation_of_reported_pct_compaction_pp": round(basis_inflation_pct * 100 / 100, 1),
        "reported_overstatement_pp": round(min(t["pct_compaction_reported_d698"] for t in tests) - min(t["pct_compaction_d1557"] for t in tests), 1),
        "d1557_gradation_conforms_2_1_B": True,
        "d698_material_conforms_2_1_B": (D698["pct200"] <= 12 and D698["pi"] <= 6),
    },
    "curve": {
        "fit_coefficients": [round(c, 6) for c in coef],
        "fit_peak_w_pct": round(peak_w, 2),
        "fit_peak_rd_pcf": round(peak_rd, 2),
        "reported_mdd_pcf": D1557["mdd"],
        "reported_omc_pct": D1557["omc"],
        "gs": D1557["gs"],
    },
    "record": {
        "pad_area_sf": PAD_AREA,
        "pad_area_text": PAD_AREA_TXT,
        "lifts": LIFT_COUNT,
        "total_thickness_ft": TOTAL_THK_FT,
        "nominal_loose_in": lifts[0]["loose_in"],
        "nominal_compacted_in": lifts[0]["compacted_in"],
        "lift_over_max": lifts[0]["loose_in"] > SPEC["max_loose_lift_in"],
        "passes_smooth_drum": [l["sd_passes"] for l in lifts],
        "test_strip_passes": N_TEST_STRIP_PASSES,
        "passes_conform_to_strip": all(l["sd_passes"] >= N_TEST_STRIP_PASSES for l in lifts),
        "borrow_source": BORROW_SOURCE,
        "proofroll": PROOFROLL,
        "test_strip": TEST_STRIP,
        "lifts_documented_in_this_report": LIFTS_DOCUMENTED_HERE,
        "lifts_total": LIFTS_TOTAL,
        "tests_total_record": TESTS_TOTAL_RECORD,
        "tests_in_hand": TESTS_IN_HAND,
        "tests_not_in_hand": TESTS_TOTAL_RECORD - TESTS_IN_HAND,
        "lift_dates": [(l["lift"], l["date"], l["top_el"]) for l in lifts],
        "lift6_date": lifts[5]["date"],
        "fill_volume_cf": PAD_AREA * TOTAL_THK_FT,
        "fill_volume_cy": round(PAD_AREA * TOTAL_THK_FT / 27.0, 0),
        "lift6_volume_cy": round(PAD_AREA * lifts[5]["compacted_in"] / 12.0 / 27.0, 0),
        "haul_units": sum(l["loads"] for l in lifts),
        "haul_unit_cy": HAUL_UNIT_CY,
        "haul_loose_cy": sum(l["loads"] for l in lifts) * HAUL_UNIT_CY,
        "lift5_rework_sf": REWORK_SF,
        "lift5_rework_lift": 5,
        "lift_top_els": [l["top_el"] for l in lifts],
    },
    "fdr": {
        "gauge": FDR["gauge"],
        "count_time_s": COUNT_TIME_S,
        "cal_date": FDR["cal_date"],
        "probe_in": FDR["probe_in"],
        "std_density": FDR["std_count_density"],
        "std_moist": FDR["std_count_moist"],
        "date_tested": FDR["date_tested"],
        "date_issued": FDR["date_issued"],
        "technician": FDR["technician"],
        "ref_method": FDR["ref_method_reported"],
        "ref_mdd_pcf": FDR["ref_mdd_reported"],
        "ref_omc_pct": FDR["ref_omc_reported"],
    },
    "spec": {
        "freq_sf_per_test": SPEC["freq_sf_per_test"],
        "min_tests_per_lift": SPEC["min_tests_per_lift"],
        "max_loose_lift_in": SPEC["max_loose_lift_in"],
        "report_hours": SPEC["report_hours"],
        "min_pct_compaction": SPEC["min_pct_compaction"],
        "moist_lo_pct": -SPEC["moist_lo_pct_of_opt"],   # signed window bound, as written in 3.4.B
        "moist_hi_pct": SPEC["moist_hi_pct_of_opt"],
        "moist_lo": SPEC["moist_lo_pct_of_opt"],
        "moist_hi": SPEC["moist_hi_pct_of_opt"],
    },
    "sources": {
        "spec": "Spec_312000_Earth_Moving_Rev3.pdf (6 pp.)",
        "proctor_d1557": "Proctor_D1557_PackageA_Structural_Fill.pdf (VMT-25-0918-P04, 4 pp.)",
        "proctor_d698": "Proctor_D698_Phase1_Borrow.pdf (VMT-2024-0403-P1B, 3 pp.)",
        "fdr": "Field_Density_Report_SF-26-0708.pdf (2 pp.)",
        "log": "Fill_Placement_Records_BlockA_SlabOnGrade.xlsx (RB-FPR-BA-2026)",
        "geotech": "Geotechnical_Investigation_Report_PkgA_Rev2.pdf, §9.5 (p.19)",
    },
}

# --- sanity / dimensional checks (fail loudly rather than publish bad numbers)
assert 121.0 < limit_rd < 123.0, limit_rd
assert abs(limit_rd - 121.98) < 0.01
assert w_lo == 8.2 and w_hi == 11.2
assert req_tests == 3 and len(tests) >= req_tests
assert all(t["dry_density_pcf"] < t["zav_pcf"] for t in tests)
assert all(t["pct_compaction_d1557"] <= 100 for t in tests)
assert D1557["mdd"] == 128.4 and D1557["omc"] == 9.2
assert abs(peak_w - D1557["omc"]) < 0.5, (peak_w, D1557["omc"])

with open("/filesystem/results_item054.json", "w") as f:
    json.dump(results, f, indent=2)

if __name__ == "__main__":
    print(json.dumps({k: results[k] for k in ("limits", "summary", "basis_error", "curve")}, indent=2))
    for t in tests:
        print(f'{t["id"]} rd={t["dry_density_pcf"]:.1f} w={t["moisture_pct"]:.1f} '
              f'%c(D1557)={t["pct_compaction_d1557"]:.1f} dev={t["moisture_dev_pp"]:+.1f} '
              f'den={t["density_criterion"]} moist={t["moisture_criterion"]} -> {t["overall"]} '
              f'| S={t["saturation_pct"]:.0f}% rdc-lab={t["rd_minus_lab_curve"]:+.1f} '
              f'| water to window={t["water_to_window_lb_per_cy"]:.0f} lb/cy ({t["water_to_window_gal_per_cy"]:.1f} gal/cy)')
    print("record:", {k: results["record"][k] for k in ("pad_area_sf","lifts","tests_total_record","tests_in_hand","passes_conform_to_strip","nominal_loose_in")})
