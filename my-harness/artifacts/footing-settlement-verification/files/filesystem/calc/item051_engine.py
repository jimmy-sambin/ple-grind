#!/usr/bin/env python3
"""
item051_engine.py  --  Single source of truth for Thelbridge verification Item 051
                     (Block C spread footings -- long-term settlement of the CL clay).

Every number reported in Thelbridge_Verification_Memo_Item051_BlockC.docx is produced
here and written to /filesystem/calc/Item051_results.json.  The memo is generated from
that JSON, never by typing values.

Physics follows the governing documents, not this script's author:
  * Long-term consolidation settlement: Kelbrook GIR KGI-2024-0417 Rev.2, Section 8.1
        Sc = Cc . H / (1 + e0) . log10[ (s'0 + q) / s'0 ]
    (valid for q > s'p - s'0 ~= 50 psf, i.e. virgin compression governs), with the
    parameters of GIR Table 5-1 and Vantree report VMT-2025-0109-CON.
  * Recompression-then-virgin cross-check: the same one-dimensional equation split at s'p
    (ASTM D2435 parameters; VMT "Summary -- Design Params" sheet).
  * Time rate: Terzaghi one-dimensional consolidation, double drainage,
        Tv = cv.t / Hdr^2,  Hdr = H/2 = 9 ft (VMT Summary sheet, row 19)
  * Tolerances: Specification 31 20 00 Rev.3, Article 3.6.A
        total settlement 1.0 in maximum; differential 0.5 in maximum over 30 ft.
  * Immediate (elastic) settlement: read directly from calculation CB-GEO-007 Sheet 3
    (Schmertmann) -- not recomputed here.

Data are read from the project files in place.

Usage:  python3 item051_engine.py
"""

import json
import math
import os
import re
from datetime import date, timedelta

import openpyxl

ROOT = "/filesystem/Birchwood/PackageA"
OUT = "/filesystem/calc/Item051_results.json"

SRC = {
    "gir": "Kelbrook Geotechnical Investigation Report KGI-2024-0417 Rev.2, 02/14/2025",
    "vmt_con": "Vantree Laboratory Consolidation Report VMT-2025-0109-CON (ASTM D2435), 01/09/2025",
    "vmt_idx": "Vantree Geotechnical Index Test Data (Summary -- Design Unit Weights), 01/09/2025",
    "cbgeo007": "Calloway Braddock Calculation CB-GEO-007 Rev.0, Block C Spread Footing Settlement, 09/30/2025",
    "spec312000": "Specification Section 31 20 00 Earth Moving, Rev.3, 03/06/2026",
    "dbm": "Design Basis Memorandum CB-DBM-001 Rev.2, 11/14/2025",
    "s101": "Sheet S-101 Rev.4, Foundation Plan, 05/29/2026",
    "s201": "Sheet S-201 Rev.4, Foundation Sections and Details, 05/29/2026",
    "mon": "Settlement Monitoring Records -- Block C, SM-BLKC-2026-Rev14 (Rowan Bay Constructors, Survey Crew 3)",
    "register": "Thelbridge Review Comment and Verification Register -- Package A, last updated 07/15/2026",
    "logs": "Kelbrook Boring Logs and Groundwater Monitoring Record B-01 to B-09 (Appendix A, issued 06/30/2026)",
    "mpr14": "Thelbridge Monthly Progress Report No. 14, June 2026",
    "min26": "Progress Meeting Minutes No. 26, 07/09/2026",
}

# ----------------------------------------------------------------------------------
# 0. UNITS / CONSTANTS
# ----------------------------------------------------------------------------------
CM2S_TO_FT2DAY = 1.0e-4 * (1.0 / 0.3048 ** 2) * 86400.0   # ~93.0 (ft2/day) per (cm2/s)
IN_PER_FT = 12.0
GAMMA_W = 62.4                                            # pcf


def parse_date(v):
    """Accept a datetime/date or an MM/DD/YYYY string as recorded in the project workbooks."""
    if isinstance(v, str):
        mm, dd, yy = v.strip().split("/")
        return date(int(yy), int(mm), int(dd))
    if hasattr(v, "date"):
        return v.date()
    if isinstance(v, date):
        return v
    raise ValueError("unrecognised date %r" % (v,))


def num(v):
    """First numeric token in a cell, tolerating strings such as 'El. 740.5 ft' or '1,850 psf'."""
    if isinstance(v, (int, float)):
        return float(v)
    m = re.search(r"-?\d[\d,]*\.?\d*", str(v))
    if not m:
        raise ValueError("no number in %r" % (v,))
    return float(m.group(0).replace(",", ""))


def xl(path, sheet):
    wb = openpyxl.load_workbook(os.path.join(ROOT, path), data_only=True)
    return wb[sheet]


# ----------------------------------------------------------------------------------
# 1. INPUTS FROM THE PROJECT RECORD
# ----------------------------------------------------------------------------------
# 1a. Soil parameters -- Vantree VMT-2025-0109-CON, sheet "Summary -- Design Params"
ws = xl("01_Geotech/Consolidation_Test_Data_D2435.xlsx", "Summary — Design Params")
d = {}
for row in ws.iter_rows():
    a, b = row[0].value, row[1].value
    if isinstance(a, str):
        d[a.strip()] = b
soil = {
    "Cc": num(d["Compression index Cc (log₁₀ base)"]),
    "Cr": num(d["Recompression / swell index Cr (log₁₀ base)"]),
    "e0": num(d["Initial in-situ void ratio e0"]),
    "sig0_psf": num(d["In-situ vertical effective stress σ'0 (psf)"]),
    "sigp_psf": num(d["Preconsolidation pressure σ'p (Casagrande, psf)"]),
    "H_ft": num(d["Layer thickness H (ft)"]),
    "Hdr_ft": num(d["Maximum drainage path H_dr (ft)"]),
    "gamma_pcf": num(d["Total unit weight γ_t (pcf)"]),
    "cv_cm2s": 4.4e-4,      # design mean: B-06 U3 4.5e-4, B-08 U2 4.3e-4 (Summary row D30)
    "cv_cm2s_B06": 4.5e-4,
    "cv_cm2s_B08": 4.3e-4,
}
soil["OCR"] = soil["sigp_psf"] / soil["sig0_psf"]
soil["cv_ft2day"] = soil["cv_cm2s"] * CM2S_TO_FT2DAY
soil["H_in"] = soil["H_ft"] * IN_PER_FT
soil["H_over_1pe0_in"] = soil["H_in"] / (1.0 + soil["e0"])

# 1b. Immediate settlement, delta-sigma, geometry -- CB-GEO-007 sheets 2, 3
ws2 = xl("02_Structural/Calcs/CB-GEO-007_Settlement_BlockC.xlsx", "Sheet 2 INPUT")
cb2 = {}
for row in ws2.iter_rows():
    a, f = row[0].value, row[5].value
    if isinstance(a, str) and f is not None:
        cb2[a.strip()] = f
ws3 = xl("02_Structural/Calcs/CB-GEO-007_Settlement_BlockC.xlsx", "Sheet 3 Schmertmann")
cb3 = {}
for row in ws3.iter_rows():
    a, g = row[0].value, row[6].value
    if isinstance(a, str) and g is not None:
        cb3[a.strip()] = g
immediate = {k: cb3[k] for k in
             ("F-C1", "F-C2", "F-C3", "F-C4", "F-C5", "F-C6",
              "F-C7", "F-C8", "F-C9", "F-C10", "F-C11", "F-C12")}
footings = []
for r in range(20, 32):
    footings.append({
        "mark": ws2.cell(r, 1).value,
        "column": ws2.cell(r, 2).value,
        "DL_kip": num(ws2.cell(r, 3).value),
        "LL_kip": num(ws2.cell(r, 4).value),
        "DplusL_kip": num(ws2.cell(r, 5).value),
        "size_ft": ws2.cell(r, 6).value,
        "q_net_psf": num(ws2.cell(r, 7).value),
    })
dsigma = num(cb2["Net stress increase at mid-depth of clay under service loads, Δσ"])

cb_geo = {
    "grade_el": num(cb2["Existing grade at Block C"]),
    "footing_und_side_el": num(cb2["Underside of footing (design)"]),
    "top_clay_el": num(cb2["Top of Stratum 2 (CL clay)"]),
    "bot_clay_el": num(cb2["Bottom of Stratum 2 (top of Stratum 3 SW-GW)"]),
    "H_ft": num(cb2["Thickness of compressible clay layer, H"]),
    "sig0_psf": num(cb2["Overburden pressure at mid-depth of clay (El. 729.0), σ'₀"]),
    "dsigma_psf": dsigma,
    "water_table_el": num(cb2["Water table (long-term)"]),
    "gamma_sand": num(cb2["Stratum 1 total unit weight, γ (SP-SM sand)"]),
    "gamma_clay": num(cb2["Stratum 2 total unit weight, γ (CL clay)"]),
    "Si_max": max(immediate.values()),
    "Si_min": min(immediate.values()),
    "Si_of_max": [k for k, v in immediate.items() if v == max(immediate.values())][0],
}
mid_clay_el = 0.5 * (cb_geo["top_clay_el"] + cb_geo["bot_clay_el"])          # El. 729.0
cb_geo["mid_clay_el"] = mid_clay_el
cb_geo["depth_to_mid_clay_ft"] = cb_geo["footing_und_side_el"] - mid_clay_el

# effective-stress profile check at El. 729.0 using the design unit weights
grade_el = cb_geo["grade_el"]
wt = cb_geo["water_table_el"]
zt = grade_el - mid_clay_el                                    # total depth to mid-clay
z_above = wt - mid_clay_el                                     # below water table
sig_v = (zt - z_above) * cb_geo["gamma_sand"] + z_above * cb_geo["gamma_clay"]
u = z_above * GAMMA_W
prof = {"depth_ft": zt, "sigma_v_psf": round(sig_v, 0), "u_psf": round(u, 0),
        "sigma0_profile_psf": round(sig_v - u, 0)}

# as-drawn geometry -- S-201 Rev.4 Detail 3/S-201
as_drawn = {
    "footing_und_side_el": 746.0,
    "footing_plan_ft": 7.5,
    "allowable_bearing_psf": 4000.0,
    "depth_to_mid_clay_ft": 746.0 - mid_clay_el,
}

# 1c. Tolerances -- Specification 31 20 00 Rev.3, Article 3.6.A
tol = {"total_in": 1.0, "diff_in": 0.5, "diff_over_ft": 30.0}
ANG_DIST_LIMIT = 1.0 / 500.0                                  # CB-GEO-007 Cover

# ----------------------------------------------------------------------------------
# 2. SETTLEMENT -- GIR Section 8.1 expression
# ----------------------------------------------------------------------------------
def Sc_virgin(q_psf, s0=None):
    s0 = soil["sig0_psf"] if s0 is None else s0
    return (soil["Cc"] * soil["H_ft"] / (1.0 + soil["e0"])
            * math.log10((s0 + q_psf) / s0) * IN_PER_FT)


def Sc_two_term(q_psf):
    k = soil["H_in"] / (1.0 + soil["e0"])
    s0, sp = soil["sig0_psf"], soil["sigp_psf"]
    s1 = s0 + q_psf
    if s1 > sp:
        return k * (soil["Cr"] * math.log10(sp / s0) + soil["Cc"] * math.log10(s1 / sp))
    return k * soil["Cr"] * math.log10(s1 / s0)


Sc = Sc_virgin(dsigma)
Sc_alt = Sc_two_term(dsigma)

table_8_1 = {100: 0.7, 300: 2.1, 600: 3.8, 1000: 5.9, 1200: 6.8}
validation = {q: {"reported_in": v, "computed_in": round(Sc_virgin(q), 2)}
              for q, v in table_8_1.items()}
validation_ok = all(abs(round(v["computed_in"], 1) - v["reported_in"]) <= 0.05
                    for v in validation.values())

total_settlement = cb_geo["Si_max"] + Sc
total_alt = cb_geo["Si_max"] + Sc_alt

q_at_tol = soil["sig0_psf"] * (10 ** (tol["total_in"] * (1 + soil["e0"]) /
                                     (soil["Cc"] * soil["H_in"])) - 1.0)
q_at_residual = soil["sig0_psf"] * (10 ** ((tol["total_in"] - cb_geo["Si_max"]) *
                                           (1 + soil["e0"]) /
                                           (soil["Cc"] * soil["H_in"])) - 1.0)

# sensitivity: Sc on the profile-computed sigma'0
Sc_profile = Sc_virgin(dsigma, s0=prof["sigma0_profile_psf"])

# ------- screening check of delta-sigma for the AS-DRAWN founding elevation -------
def boussinesq_point(Q_lb, z_ft, r_ft):
    R = math.hypot(z_ft, r_ft)
    return 3.0 * Q_lb * z_ft ** 3 / (2.0 * math.pi * R ** 5)


def two_to_one(Q_kip, B_ft, z_ft):
    return Q_kip * 1000.0 / (B_ft + z_ft) ** 2


z_ad = as_drawn["depth_to_mid_clay_ft"]
Q6 = [f for f in footings if f["mark"] == "F-C6"][0]["DplusL_kip"]
B6 = 10.5
screen = {
    "footing_used": "F-C6 (10.5 ft square, 432 kip service D+L, q_net 3,730 psf)",
    "depth_below_footing_base_ft": z_ad,
    "single_footing_2to1_psf": round(two_to_one(Q6, B6, z_ad), 0),
}
half = (24.0 / 2.0, 26.0 / 2.0)
sig = 0.0
for dx, dy in ((-half[0], -half[1]), (-half[0], half[1]),
               (half[0], -half[1]), (half[0], half[1])):
    sig += boussinesq_point(Q6 * 1000.0, z_ad, math.hypot(dx, dy))
screen["four_footing_superposition_psf"] = round(sig, 0)
screen["Sc_low_in"] = round(Sc_virgin(screen["four_footing_superposition_psf"]), 2)
screen["Sc_high_in"] = round(Sc_virgin(screen["single_footing_2to1_psf"]), 2)
screen["total_in"] = round(cb_geo["Si_max"] + screen["Sc_low_in"], 2)

diff_spread = {"q_low_psf": 600, "q_high_psf": 1000,
               "Sc_low_in": table_8_1[600], "Sc_high_in": table_8_1[1000],
               "differential_in": round(table_8_1[1000] - table_8_1[600], 1)}

# ----------------------------------------------------------------------------------
# 3. TIME RATE -- Terzaghi 1D, double drainage
# ----------------------------------------------------------------------------------
cv = soil["cv_ft2day"]
Hdr = soil["Hdr_ft"]


def Tv_of_t(days):
    return cv * days / Hdr ** 2


def U_of_Tv(Tv):
    if Tv <= 0.2:
        return math.sqrt(4.0 * Tv / math.pi)
    return 1.0 - (8.0 / math.pi ** 2) * math.exp(-math.pi ** 2 * Tv / 4.0)


def Tv_of_U(U):
    lo, hi = 0.0, 5.0
    for _ in range(200):
        mid = 0.5 * (lo + hi)
        if U_of_Tv(mid) < U:
            lo = mid
        else:
            hi = mid
    return 0.5 * (lo + hi)


def t_of_U(U):
    return Tv_of_U(U) * Hdr ** 2 / cv


# ----------------------------------------------------------------------------------
# 4. MONITORING RECORD -- SM-BLKC-2026-Rev14
# ----------------------------------------------------------------------------------
wsr = xl("05_Field/Settlement_Monitoring_BlockC.xlsx", "Readings")
rounds, dates, cum = [], [], []
for r in range(5, 20):
    rnd = wsr.cell(r, 1).value
    if not isinstance(rnd, int):
        continue
    rounds.append(rnd)
    dates.append(parse_date(wsr.cell(r, 2).value))
    cum.append([num(wsr.cell(r, c).value) for c in range(4, 16)])       # MP-1..MP-12

wsp = xl("05_Field/Settlement_Monitoring_BlockC.xlsx", "Monitoring Points")
mp_col, mp_grid = {}, {}
for r in range(4, 16):
    mp = wsp.cell(r, 1).value
    loc = wsp.cell(r, 2).value or ""
    if mp:
        mp_col[mp] = loc
        mp_grid[mp] = loc.split("(grid ")[1].split(")")[0] if "(grid " in loc else None

# Grid spacing per CB-GEO-007 Sheet 2 note: 24 ft x 26 ft typical.
# Lettered lines (A-D) at 26 ft reproduces the F-C6/F-C7 = 26 ft pair on Sheet 3;
# numbered lines (1-3) at 24 ft reproduces the F-C6/F-C2 = 24 ft pair.
SP_LETTER, SP_NUM = 26.0, 24.0


def grid_xy(g):
    letters = "ABCD"
    a, b = g.split("/")
    return letters.index(a) * SP_LETTER, (int(b) - 1) * SP_NUM


i_worst = cum[-1].index(min(cum[-1]))
mon = {
    "baseline": dates[0].isoformat(),
    "latest": dates[-1].isoformat(),
    "n_rounds": len(rounds),
    "elapsed_days": (dates[-1] - dates[0]).days,
    "max_latest_in": abs(min(cum[-1])),
    "max_latest_mp": "MP-%d" % (i_worst + 1),
    "max_latest_footing": mp_col["MP-%d" % (i_worst + 1)],
    "min_latest_in": abs(max(cum[-1])),
    "min_latest_mp": "MP-%d" % (cum[-1].index(max(cum[-1])) + 1),
}
mon["spread_latest_in"] = round(mon["max_latest_in"] - mon["min_latest_in"], 2)

pairs, mp_ids = [], sorted(mp_grid, key=lambda t: int(t.split("-")[1]))
for a in range(len(mp_ids)):
    if mp_grid[mp_ids[a]] is None:
        continue
    for b in range(a + 1, len(mp_ids)):
        if mp_grid[mp_ids[b]] is None:
            continue
        xi, yi = grid_xy(mp_grid[mp_ids[a]])
        xj, yj = grid_xy(mp_grid[mp_ids[b]])
        dist = math.hypot(xi - xj, yi - yj)
        d_in = abs(cum[-1][a] - cum[-1][b])
        pairs.append({"a": mp_ids[a], "b": mp_ids[b], "dist_ft": round(dist, 1),
                      "diff_in": round(d_in, 2),
                      "diff_per_30ft_in": round(d_in * tol["diff_over_ft"] / dist, 3)})
within = [p for p in pairs if p["dist_ft"] <= tol["diff_over_ft"]]
gov_pair = max(within, key=lambda p: p["diff_per_30ft_in"])
max_pair = max(pairs, key=lambda p: p["diff_in"])
mon["differential_within_30ft"] = gov_pair
mon["differential_max_pair"] = max_pair
mon["diff_utilisation"] = round(gov_pair["diff_per_30ft_in"] / tol["diff_in"], 2)

series7 = [abs(c[i_worst]) for c in cum]


def slope(seq, ia, ib):
    """Positive settlement rate in in/day between round ia and ib (1-based)."""
    return abs(seq[ib - 1] - seq[ia - 1]) / (dates[ib - 1] - dates[ia - 1]).days


i_ga = int(gov_pair["a"].split("-")[1]) - 1
i_gb = int(gov_pair["b"].split("-")[1]) - 1
diff_series = [abs(c[i_ga] - c[i_gb]) for c in cum]

rates = {
    "worst_point": mon["max_latest_mp"],
    "first_interval_in_per_day": round(slope(series7, 1, 2), 6),
    "last_interval_in_per_day": round(slope(series7, len(rounds) - 1, len(rounds)), 6),
    "first_3_rounds_in": round(series7[3] - series7[0], 3),
    "last_3_rounds_in": round(series7[-1] - series7[-4], 3),
    "first_3_rounds_days": (dates[3] - dates[0]).days,
    "last_3_rounds_days": (dates[-1] - dates[-4]).days,
    "gov_pair_last_interval_in_per_day": round(slope(diff_series, len(rounds) - 1, len(rounds)), 6),
}
rates["acceleration_ratio"] = round(rates["last_interval_in_per_day"] /
                                    rates["first_interval_in_per_day"], 2)
rates["first3_vs_last3_ratio"] = round((rates["last_3_rounds_in"] / rates["last_3_rounds_days"]) /
                                       (rates["first_3_rounds_in"] / rates["first_3_rounds_days"]), 2)
mon["rates"] = rates

rem_total = tol["total_in"] - mon["max_latest_in"]
rem_diff = tol["diff_in"] - gov_pair["diff_per_30ft_in"]
days_total = rem_total / rates["last_interval_in_per_day"]
days_total_3 = rem_total / (rates["last_3_rounds_in"] / rates["last_3_rounds_days"])
days_diff = rem_diff / rates["gov_pair_last_interval_in_per_day"]
proj = {
    "remaining_total_in": round(rem_total, 2),
    "remaining_diff_per_30ft_in": round(rem_diff, 3),
    "days_to_total_tol_at_last_rate": round(days_total, 0),
    "days_to_total_tol_at_3round_rate": round(days_total_3, 0),
    "days_to_diff_tol_at_last_rate": round(days_diff, 0),
    "date_total_tol": (dates[-1] + timedelta(days=days_total)).isoformat(),
    "date_total_tol_3round": (dates[-1] + timedelta(days=days_total_3)).isoformat(),
    "date_diff_tol": (dates[-1] + timedelta(days=days_diff)).isoformat(),
}
mon["projections"] = proj

# ----------------------------------------------------------------------------------
# 5. CORRELATION OF THE MONITORED READING WITH THE COMPUTED SETTLEMENT
# ----------------------------------------------------------------------------------
corr = {"readings": []}
for dt in dates:
    days = (dt - dates[0]).days
    corr["readings"].append({"date": dt.isoformat(), "days": days,
                             "Tv": round(Tv_of_t(days), 4),
                             "U_pct": round(U_of_Tv(Tv_of_t(days)) * 100, 1),
                             "Sc_if_load_at_baseline_in": round(U_of_Tv(Tv_of_t(days)) * Sc, 2)})
corr["at_latest"] = corr["readings"][-1]
corr["measured_in"] = mon["max_latest_in"]
corr["measured_fraction_of_ultimate"] = round(mon["max_latest_in"] / Sc, 3)
corr["U_implied_by_measured_pct"] = round(mon["max_latest_in"] / Sc * 100, 1)
corr["equivalent_full_load_duration_days"] = round(t_of_U(mon["max_latest_in"] / Sc), 1)
corr["immediate_worst_point_in"] = immediate["F-C7"]
corr["immediate_F_C6_in"] = immediate["F-C6"]

time_rate = {"cv_ft2day": round(cv, 4), "cv_cm2s": soil["cv_cm2s"], "Hdr_ft": Hdr,
             "t_days": {}, "date": {}}
for key, u in (("U50", 0.5), ("U90", 0.9), ("U95", 0.95)):
    time_rate["t_days"][key] = round(t_of_U(u), 0)
    time_rate["date"][key] = (dates[0] + timedelta(days=t_of_U(u))).isoformat()

# ----------------------------------------------------------------------------------
# 6. CONSTRAINT REGISTER -- one row per constraint family defined by the design basis
#    (document / clause / requirement / value / units / applies to)
# ----------------------------------------------------------------------------------
constraints = [
    {"family": "Total settlement tolerance",
     "document": "Spec 31 20 00 Rev.3 (03/06/2026)",
     "clause": "Art. 3.6.A",
     "requirement": "Total settlement, maximum, completed foundation system",
     "value": "1.0", "units": "in",
     "applies_to": "Block C footings C-1 to C-12"},
    {"family": "Differential settlement tolerance",
     "document": "Spec 31 20 00 Rev.3 (03/06/2026)",
     "clause": "Art. 3.6.A",
     "requirement": "Differential settlement, maximum over 30 ft",
     "value": "0.5", "units": "in per 30 ft",
     "applies_to": "Block C adjacent columns"},
    {"family": "Angular distortion limit",
     "document": "CB-GEO-007 Rev.0 (09/30/2025)",
     "clause": "Cover, Serviceability Criteria",
     "requirement": "Angular distortion, maximum (AISC DG3; Bjerrum; Owner BOD Rev.1)",
     "value": "1/500", "units": "rad",
     "applies_to": "Adjacent column pairs"},
    {"family": "Consolidation settlement method and applicability",
     "document": "GIR KGI-2024-0417 Rev.2 (02/14/2025)",
     "clause": "Sec. 8.1, p.14",
     "requirement": "Sc = Cc.H/(1+e0).log10[(s'0+q)/s'0]; virgin compression governs above s'p - s'0",
     "value": "50", "units": "psf",
     "applies_to": "CL clay, q = 900 psf"},
    {"family": "Consolidation parameters (governing set)",
     "document": "GIR Rev.2 Table 5-1 (p.11); VMT-2025-0109-CON Summary",
     "clause": "Table 5-1; Summary rows B11-B16",
     "requirement": "Cc; e0; s'0; s'p; H design set",
     "value": "0.28 / 0.92 / 1,850 / 1,900 / 18", "units": "- / - / psf / psf / ft",
     "applies_to": "CL clay El. 738.0 to 720.0"},
    {"family": "Consolidation time rate",
     "document": "VMT-2025-0109-CON Summary sheet",
     "clause": "Rows B17-B19",
     "requirement": "Double drainage; H_dr = H/2; cv, virgin range",
     "value": "9 / 4.4e-4", "units": "ft / cm2/s",
     "applies_to": "CL clay beneath Block C"},
    {"family": "Clay layer geometry",
     "document": "GIR Rev.2 Table 6-1 (p.12); boring log B-09",
     "clause": "Table 6-1; B-09 contacts",
     "requirement": "CL aquitard top / base / thickness",
     "value": "738.0 / 720.0 / 18", "units": "ft",
     "applies_to": "Block C footprint (B-09)"},
    {"family": "Load combination for settlement",
     "document": "DBM CB-DBM-001 Rev.2 (11/14/2025)",
     "clause": "Sec. 6.4 (p.7); Sec. 7.3 (p.8)",
     "requirement": "Service (ASD) combinations, ASCE 7-16 Sec. 2.4.1",
     "value": "ASD", "units": "service load",
     "applies_to": "Footing D+L, 264-432 kip"},
    {"family": "Allowable bearing pressure, Block C",
     "document": "DBM Rev.2 Sec. 9 (p.9); S-201 Rev.4 Detail 3",
     "clause": "DBM Sec.9; S-201 note",
     "requirement": "Allowable bearing pressure on upper sand at El. 748 +/- 2 ft",
     "value": "4,000", "units": "psf net",
     "applies_to": "Block C footings"},
    {"family": "Immediate (elastic) settlement",
     "document": "CB-GEO-007 Rev.0 (09/30/2025)",
     "clause": "Sheet 3, rows 6-34",
     "requirement": "Schmertmann strain-influence; C1 0.86, C2 1.00, peak Iz 0.60, depth 2B",
     "value": "0.90", "units": "in (F-C6 max)",
     "applies_to": "F-C1 to F-C12 (0.70-0.90 in)"},
    {"family": "Design groundwater levels",
     "document": "GIR Rev.2 Sec. 7.1-7.2 (pp.13-14); DBM Rev.2 Sec. 9",
     "clause": "7.1 water table; 7.2 confined head",
     "requirement": "Water table / confined piezometric head / top of aquifer",
     "value": "742.0 / 738.0 / 720.0", "units": "ft",
     "applies_to": "s'0 at mid-clay (El. 729.0)"},
    {"family": "Monitoring and reporting",
     "document": "Spec 31 20 00 Rev.3 (03/06/2026)",
     "clause": "Art. 3.6.C",
     "requirement": "Readings at indicated frequency; report immediately as either tolerance is approached",
     "value": "1.0 / 0.5", "units": "in",
     "applies_to": "Monitoring SM-BLKC-2026"},
    {"family": "Excess settlement - notification and load hold",
     "document": "Spec 31 20 00 Rev.3 (03/06/2026)",
     "clause": "Art. 3.6.B",
     "requirement": "Notify EOR in writing; no additional load until written disposition",
     "value": "1.0 / 0.5", "units": "in",
     "applies_to": "Block C, imposed load"},
]

# ----------------------------------------------------------------------------------
# 6b. DERIVED QUANTITIES -- every number quoted in the memorandum is produced here so
#     that each one can be regenerated from this file (acceptance protocol, item 2).
# ----------------------------------------------------------------------------------
# 6b.1 CB-GEO-007 Sheet 3 differential-check block, read as issued
ws3b = ws3
cb_diff = {
    "pair_labels": [ws3b.cell(r, 1).value for r in range(57, 62)],
    "grid_spacing_ft": [num(ws3b.cell(r, 4).value) for r in range(57, 61)],
    "delta_Si_in": [num(ws3b.cell(r, 5).value) for r in range(57, 61)],
    "angular_claims": [ws3b.cell(r, 6).value for r in range(57, 62)],
    "max_diff_in": num(ws3b.cell(61, 5).value),
    "max_diff_label": ws3b.cell(61, 6).value,
    "stated_diag_ft": num(ws3b.cell(59, 4).value),
    "stated_corner_ft": num(ws3b.cell(60, 4).value),
    "tolerance_check": {
        "total_computed_in": num(ws3b.cell(65, 3).value),
        "total_tol_in": num(ws3b.cell(65, 4).value),
        "diff_computed_in": num(ws3b.cell(66, 3).value),
        "diff_tol_in": num(ws3b.cell(66, 4).value),
        "ang_computed": ws3b.cell(67, 3).value,
        "ang_tol": ws3b.cell(67, 4).value,
    },
}

# 6b.1b sample elevations as recorded in each document (Finding 11(c))
ws5 = xl("02_Structural/Calcs/CB-GEO-007_Settlement_BlockC.xlsx", "Sheet 5 Inputs")
_ws5_note = " ".join(str(ws5.cell(r, 1).value) for r in range(1, 6) if ws5.cell(r, 1).value)
sample_elev = {
    "cbgeo007_note": _ws5_note,
    "cbgeo007_els": [num(x) for x in re.findall(r"El\.\s*([\d.]+)", _ws5_note)],
    "vmt_B06_U3_el": num(xl("01_Geotech/Consolidation_Test_Data_D2435.xlsx",
                            "B-06 U3").cell(7, 2).value),
    "vmt_B08_U2_el": num(xl("01_Geotech/Consolidation_Test_Data_D2435.xlsx",
                            "B-08 U2").cell(7, 2).value),
}

# 6b.2 footing schedule statistics (CB-GEO-007 Sheet 2)
DplusL = [f["DplusL_kip"] for f in footings]

# 6b.3 as-drawn geometry: offsets and the bearing check on the S-201/3 typical footing
B_AD = as_drawn["footing_plan_ft"]
Q6_AD = [f for f in footings if f["mark"] == "F-C6"][0]["DplusL_kip"]
as_drawn["above_clay_ft"] = as_drawn["footing_und_side_el"] - cb_geo["top_clay_el"]
# DBM Rev.2 Sec.9 places the 4,000 psf allowable bearing pressure at "El. 748 +/- 2 ft"
as_drawn["bearing_nominal_el"] = 748.0
as_drawn["bearing_range_ft"] = (746.0, 750.0)
as_drawn["offset_below_range_bottom_ft"] = round(746.0 - cb_geo["footing_und_side_el"], 1)
as_drawn["offset_below_nominal_ft"] = round(748.0 - cb_geo["footing_und_side_el"], 1)
as_drawn["area_sf"] = B_AD ** 2
as_drawn["q_bearing_numerator_lb"] = Q6_AD * 1000.0
as_drawn["q_bearing_F_C6_psf"] = Q6_AD * 1000.0 / as_drawn["area_sf"]
as_drawn["q_bearing_ratio"] = as_drawn["q_bearing_F_C6_psf"] / as_drawn["allowable_bearing_psf"]
_found_type = str(cb2["Foundation type"])
cb_geo["foundation_type_note"] = _found_type
cb_geo["assumed_above_clay_ft"] = num(re.search(r"~([\d.]+) ft above top of clay", _found_type).group(1))

# 6b.4 grid geometry for the column pairs named in CB-GEO-007 Sheet 3
GRID = {"A/1": (0, 0), "B/1": (1, 0), "C/1": (2, 0), "D/1": (3, 0),
        "A/2": (0, 1), "B/2": (1, 1), "C/2": (2, 1), "D/2": (3, 1),
        "A/3": (0, 2), "B/3": (1, 2), "C/3": (2, 2), "D/3": (3, 2)}


def gdist(a, b):
    (ia, ja), (ib, jb) = GRID[a], GRID[b]
    return round(math.hypot((ia - ib) * SP_LETTER, (ja - jb) * SP_NUM), 1)


column_grid = {f["mark"].replace("F-", "C"): mp_grid["MP-%d" % (i + 1)]
               for i, f in enumerate(footings)}
grid_geom = {
    "spacing_letter_ft": SP_LETTER,
    "spacing_number_ft": SP_NUM,
    "column_grid_map": column_grid,
    "d_C6_C7_ft": gdist("B/2", "C/2"),
    "d_C6_C2_ft": gdist("B/2", "B/1"),
    "d_C6_C12_ft": gdist("B/2", "D/3"),
    "d_C6_C11_ft": gdist("B/2", "C/3"),
    "d_C1_C12_ft": gdist("A/1", "D/3"),
    "longest_diagonal_ft": max(gdist(a, b) for a in GRID for b in GRID),
}

# 6b.5 time-rate TV values at 50/90/95 per cent
for key, u in (("U50", 0.5), ("U90", 0.9), ("U95", 0.95)):
    time_rate["Tv" + key[1:]] = round(Tv_of_U(u), 3)

# 6b.6 monitoring interval (nominal, from the workbook cover) and notification threshold
wsc = xl("05_Field/Settlement_Monitoring_BlockC.xlsx", "Cover")
interval_txt = None
for row in wsc.iter_rows():
    if row[0].value and str(row[0].value).startswith("Reading Interval"):
        interval_txt = str(row[1].value)
mon["interval_text"] = interval_txt
mon["interval_days"] = int(num(interval_txt))
mon["notify_threshold_in"] = round(0.8 * tol["total_in"], 2)
mon["notify_threshold_pct"] = 80

# 6b.7 ratios quoted in the findings
derived = {
    "H_over_1pe0_ft": round(soil["H_ft"] / (1.0 + soil["e0"]), 3),
    "Cc_H_over_1pe0_ft": round(soil["Cc"] * soil["H_ft"] / (1.0 + soil["e0"]), 3),
    "H_over_1pe0_in": round(soil["H_in"] / (1.0 + soil["e0"]), 1),
    "log_ratio": round(LOG := math.log10((soil["sig0_psf"] + dsigma) / soil["sig0_psf"]), 5),
    "sig0_plus_dsigma_psf": soil["sig0_psf"] + dsigma,
    "q_ratio_to_tolerance": round(dsigma / q_at_tol, 1),
    "q_ratio_to_residual": round(dsigma / q_at_residual, 0),
    "diff_utilisation": round(diff_spread["differential_in"] / tol["diff_in"], 1),
    "screen_total_ratio": round(screen["total_in"] / tol["total_in"], 1),
    "screen_Sc_low_ratio": round(screen["Sc_low_in"] / tol["total_in"], 1),
    "n_footings": len(footings),
    "DplusL_min_kip": min(DplusL),
    "DplusL_max_kip": max(DplusL),
    "total_ratio": round(total_settlement / tol["total_in"], 2),
    "Sc_ratio": round(Sc / tol["total_in"], 1),
    "in_per_ft": IN_PER_FT,
    "cm2s_to_ft2day": round(CM2S_TO_FT2DAY, 3),
    "measured_ratio_to_tolerance_pct": round(mon["max_latest_in"] / tol["total_in"] * 100, 0),
}

# ----------------------------------------------------------------------------------
# 7. ASSEMBLE AND WRITE
# ----------------------------------------------------------------------------------
res = {
    "meta": {
        "item": "051",
        "register_item": "Item 051 -- Block C spread footings, long-term settlement of the CL clay",
        "analysis": "One-dimensional consolidation settlement, GIR Rev.2 Section 8.1; "
                    "Terzaghi time rate, double drainage",
        "engine": "calc/item051_engine.py",
        "generated": date(2026, 7, 20).isoformat(),
    },
    "sources": SRC,
    "units": {
        "length": "ft; settlement reported in inches",
        "stress": "psf",
        "time": "days; cv in ft2/day",
        "cv_conversion": "1 cm2/s = %.3f ft2/day" % CM2S_TO_FT2DAY,
        "elevations": "ft, U.S. Survey Feet, NAVD 88",
        "water_unit_weight": "62.4 pcf",
    },
    "soil": {k: (round(v, 6) if isinstance(v, float) else v) for k, v in soil.items()},
    "cb_geo_007": cb_geo,
    "profile_check": prof,
    "as_drawn": as_drawn,
    "footings": footings,
    "immediate": immediate,
    "tolerances": tol,
    "ang_dist_limit": ANG_DIST_LIMIT,
    "settlement": {
        "dsigma_psf": dsigma,
        "Cc_governed_Sc_in": round(Sc, 2),
        "two_term_Sc_in": round(Sc_alt, 2),
        "Sc_profile_sigma0_in": round(Sc_profile, 2),
        "immediate_max_in": cb_geo["Si_max"],
        "total_settlement_in": round(total_settlement, 2),
        "total_settlement_two_term_in": round(total_alt, 2),
        "utilisation_vs_1in": round(total_settlement / tol["total_in"], 2),
        "utilisation_Sc_alone": round(Sc / tol["total_in"], 2),
        "q_at_total_tolerance_psf": round(q_at_tol, 0),
        "q_at_residual_after_immediate_psf": round(q_at_residual, 1),
        "table_8_1_q_psf": sorted(table_8_1.keys()),
        "table_8_1_validation": validation,
        "table_8_1_validation_ok": validation_ok,
    },
    "screening_as_drawn": screen,
    "derived": derived,
    "cbgeo007_differential": cb_diff,
    "sample_elevations": sample_elev,
    "grid_geometry": grid_geom,
    "differential_sensitivity": diff_spread,
    "time_rate": time_rate,
    "correlation": corr,
    "monitoring": mon,
    "constraints": constraints,
}

os.makedirs(os.path.dirname(OUT), exist_ok=True)
with open(OUT, "w") as fh:
    json.dump(res, fh, indent=2, default=str)

# ----------------------------------------------------------------------------------
# 8. CONSOLE SUMMARY + SANITY CHECKS
# ----------------------------------------------------------------------------------
print("== soil ==")
for k in ("Cc", "Cr", "e0", "sig0_psf", "sigp_psf", "H_ft", "Hdr_ft", "OCR", "cv_ft2day"):
    print(f"  {k:12s} {soil[k]}")
print("== settlement (GIR 8.1) ==")
print(f"  dsigma                    {dsigma} psf")
print(f"  Sc, Cc-governed           {Sc:.3f} in")
print(f"  Sc, recompression+virgin  {Sc_alt:.3f} in")
print(f"  Sc on profile sigma'0     {Sc_profile:.3f} in   (sigma'0 profile {prof['sigma0_profile_psf']} psf)")
print(f"  immediate (CB-GEO-007)    {cb_geo['Si_max']} in ({cb_geo['Si_of_max']})")
print(f"  TOTAL                     {total_settlement:.2f} in  = {total_settlement/tol['total_in']:.2f} x 1.0 in")
print(f"  q exhausting 1.0 in       {q_at_tol:.0f} psf")
print(f"  q after immediate booked  {q_at_residual:.1f} psf")
print(f"  Table 8-1 validation      {validation}  ok={validation_ok}")
print("== screening at as-drawn El. 746.0 ==", screen)
print("== time rate ==", time_rate)
print("== correlation ==")
print("   latest:", corr["at_latest"], "measured", corr["measured_in"],
      "=", corr["measured_fraction_of_ultimate"], "of ultimate;",
      "equivalent", corr["equivalent_full_load_duration_days"], "days full load")
print("== monitoring ==")
for k in ("baseline", "latest", "n_rounds", "elapsed_days", "max_latest_in", "max_latest_mp",
          "min_latest_in", "min_latest_mp", "spread_latest_in", "diff_utilisation"):
    print(f"  {k:22s} {mon[k]}")
print("  gov differential", gov_pair)
print("  max differential", max_pair)
print("  rates           ", rates)
print("  projections     ", proj)
print("== constraints ==", len(constraints), "families")

assert abs(Sc - 5.42) < 0.05, "Sc outside expected band"
assert validation_ok, "GIR Table 8-1 not reproduced"
assert total_settlement > tol["total_in"]
assert 0.0 < U_of_Tv(Tv_of_t(mon["elapsed_days"])) < 1.0
assert mon["max_latest_in"] == 0.61
print("\nwritten:", OUT)
