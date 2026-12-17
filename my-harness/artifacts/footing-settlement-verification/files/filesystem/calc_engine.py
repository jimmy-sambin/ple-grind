#!/usr/bin/env python3
"""
calc_engine.py  --  Thelbridge verification Item 051 (Package A)
Block C spread-footing foundations: long-term settlement over the CL clay.

SINGLE SOURCE OF TRUTH. Every number reported in the verification memorandum is
computed here and written to results.json; the memorandum generator reads only
results.json and constraint_register.csv.

Physics is NOT re-derived: the governing model is the one-dimensional
consolidation expression prescribed by the Geotechnical Investigation Report
Kelbrook KGI-2024-0417 Rev.2, Section 8.1:

    Sc = Cc * H / (1 + e0) * log10[(sigma'0 + q) / sigma'0]

with parameters from Vantree Report VMT-2025-0109-CON (ASTM D2435), and the
tolerances of Specification Section 31 20 00 Rev.3, Article 3.6.A.
Supporting (independent) checks: Boussinesq/Newmark superposition of the footing
group stress at mid-clay (the basis stated on CB-GEO-007 Sheet 2) and Terzaghi
one-dimensional time-rate with cv from the same laboratory report.
"""

import json, math, os, datetime as dt
import numpy as np
import openpyxl

ROOT = "/filesystem/Birchwood/PackageA"
OUT = "/filesystem/work/results.json"

# ----------------------------------------------------------------------------
# 1. INPUTS  (each with its governing source; no number is typed twice)
# ----------------------------------------------------------------------------
INP = {
    # geometry / stratigraphy  -- GIR Rev.2 Table 5-1, Sec.4.3, Sec.8.1; B-09 log
    "grade_blkC":            (750.0, "ft", "GIR Rev.2 Sec.6.3 / CB-GEO-007 Sheet 2; B-09 log 749.9"),
    "clay_top":              (738.0, "ft", "GIR Rev.2 Sec.4.3 / Sec.6.3; B-09 log (contact El.738.0)"),
    "clay_base":             (720.0, "ft", "GIR Rev.2 Sec.4.3; B-09 log (base of clay El.720.0)"),
    "clay_H":                (18.0,  "ft", "GIR Rev.2 Sec.4.3 / Sec.8.1; CB-GEO-007 Sheet 5"),
    "water_table":           (742.0, "ft", "GIR Rev.2 Sec.7 (design water table El.742.0)"),
    "mid_layer_el":          (729.0, "ft", "GIR Rev.2 Table 5-1 / Sec.8.1 (sigma'0 at El.729)"),
    # founding elevation  -- two values in the record, both carried through
    "footing_base_calc":     (740.5, "ft", "CB-GEO-007 Sheet 2 (underside of footing, design)"),
    "footing_base_dwg":      (746.0, "ft", "S-201 Detail 3/S-201 Rev.4 05/29/2026 (underside of footing)"),
    # unit weights  -- GIR Rev.2 Sec.9 / DBM Rev.2 Sec.9 / Index Test Data SUMMARY
    "gamma_sand":            (118.0, "pcf", "Geotech Index Test Data SUMMARY (upper sand SP-SM)"),
    "gamma_clay":            (120.0, "pcf", "Geotech Index Test Data SUMMARY (CL clay aquitard)"),
    "gamma_w":               (62.4,  "pcf", "fresh water"),
    # consolidation parameters -- Vantree VMT-2025-0109-CON (B-06 U3 / B-08 U2), GIR Table 5-1
    "Cc":                    (0.28,  "-",   "VMT-2025-0109-CON B-06 U3; GIR Rev.2 Table 5-1"),
    "Cr":                    (0.045, "-",   "VMT-2025-0109-CON B-06 U3 (rebound branch)"),
    "e0":                    (0.92,  "-",   "VMT-2025-0109-CON B-06 U3 / B-08 U2"),
    "sigma_p0":              (1900.0,"psf", "VMT-2025-0109-CON B-06 U3 (Casagrande)"),
    "sigma_v0":              (1850.0,"psf", "VMT-2025-0109-CON; GIR Rev.2 Table 5-1 / Sec.8.1"),
    "cv":                    (0.042, "ft2/day", "VMT-2025-0109-CON (Taylor sqrt-t, virgin range); CB-GEO-007 Sheet 5"),
    "drainage":              (2,     "-",   "GIR Rev.2 Sec.4.3 / CB-GEO-007 Sheet 5 (double drainage)"),
    # stress increase carried by the EOR calculation
    "dsigma_eor":            (900.0, "psf", "CB-GEO-007 Sheet 2 (Boussinesq/Newmark, 4 adjacent footings)"),
    # immediate settlement claimed by the EOR (Sheet 3, governing footing F-C6)
    "Si_eor_max":            (0.90,  "in",  "CB-GEO-007 Sheet 3 (Schmertmann, F-C6)"),
    # tolerances  -- Spec 31 20 00 Rev.3 Art.3.6.A ; DBM Rev.2 Sec.7.3
    "tol_total":             (1.0,   "in",  "Spec 31 20 00 Rev.3 Art.3.6.A"),
    "tol_diff":              (0.5,   "in",  "Spec 31 20 00 Rev.3 Art.3.6.A (over 30 ft)"),
    "tol_diff_over":         (30.0,  "ft",  "Spec 31 20 00 Rev.3 Art.3.6.A"),
    "tol_distortion":        (1/500, "-",   "CB-GEO-007 Cover (serviceability criteria)"),
    # footing group geometry  -- CB-GEO-007 Sheet 2 notes
    "grid_x":                (24.0,  "ft",  "CB-GEO-007 Sheet 2 note (grid spacing 24 x 26 ft typ.)"),
    "grid_y":                (26.0,  "ft",  "CB-GEO-007 Sheet 2 note (grid spacing 24 x 26 ft typ.)"),
}

# Block C footing schedule -- CB-GEO-007 Sheet 2 (sizes corroborated by the
# as-built descriptions on Settlement Monitoring Sheet 2, Monitoring Points)
FOOTINGS = [
    # mark, column, pos, DL, LL, B (ft), q_net (psf), monitoring point
    ("F-C1",  "C1",  "corner NW", 210, 62,  8.5, 3590, "MP-1"),
    ("F-C2",  "C2",  "edge N",    268, 84,  9.5, 3720, "MP-2"),
    ("F-C3",  "C3",  "edge N",    262, 82,  9.5, 3635, "MP-3"),
    ("F-C4",  "C4",  "corner NE", 205, 60,  8.5, 3495, "MP-4"),
    ("F-C5",  "C5",  "edge W",    315, 108, 10.5, 3650, "MP-5"),
    ("F-C6",  "C6",  "interior",  322, 110, 10.5, 3730, "MP-6"),
    ("F-C7",  "C7",  "interior",  308, 104, 10.5, 3555, "MP-7"),
    ("F-C8",  "C8",  "edge E",    300, 100, 10.5, 3450, "MP-8"),
    ("F-C9",  "C9",  "corner SW", 264, 82,  9.5, 3660, "MP-9"),
    ("F-C10", "C10", "edge S",    258, 80,  9.5, 3570, "MP-10"),
    ("F-C11", "C11", "edge S",    208, 60,  8.5, 3540, "MP-11"),
    ("F-C12", "C12", "corner SE", 206, 58,  8.5, 3480, "MP-12"),
]

# ----------------------------------------------------------------------------
# 2. SETTLEMENT FUNCTIONS (model prescribed by GIR Rev.2 Sec.8.1)
# ----------------------------------------------------------------------------
def sc_gir(q, Cc, H, e0, s0):
    """1-D consolidation settlement, GIR Rev.2 Sec.8.1 expression. ft."""
    return Cc * H / (1.0 + e0) * math.log10((s0 + q) / s0)

def sc_twostage(q, Cc, Cr, H, e0, s0, sp):
    """Recompression to sigma'p then virgin compression to sigma'0+q. ft.
    Used only as a sensitivity (the GIR states the clay is essentially NC)."""
    s1 = Cr * H / (1.0 + e0) * math.log10(sp / s0)
    s2 = Cc * H / (1.0 + e0) * math.log10((s0 + q) / sp)
    return s1 + s2

def sigma_v0_profile():
    """Independent build-up of sigma'0 at mid-clay from the B-09 log and the
    unit weights on the Index Test Data SUMMARY (check on the 1,850 psf input)."""
    g = INP["grade_blkC"][0]; wt = INP["water_table"][0]
    ct = INP["clay_top"][0];  ml = INP["mid_layer_el"][0]
    gs = INP["gamma_sand"][0]; gc = INP["gamma_clay"][0]; gw = INP["gamma_w"][0]
    dry_sand = max(0.0, wt - ct)                     # saturated sand
    above = (g - wt) * gs                            # sand above water table
    sand_sub = dry_sand * (gs - gw)
    clay_sub = (ct - ml) * (gc - gw)
    return {"above_wt": above, "sand_sub": sand_sub, "clay_sub": clay_sub,
            "total": above + sand_sub + clay_sub}

# ----------------------------------------------------------------------------
# 3. BOUSSINESQ / NEWMARK GROUP STRESS AT MID-CLAY  (CB-GEO-007 Sheet 2 basis)
# ----------------------------------------------------------------------------
_gx, _gw8 = np.polynomial.legendre.leggauss(20)

def dsigma_rect(q, B, z, dx, dy):
    """Stress increase at a point (dx,dy) horizontally offset from the centre of
    a uniformly loaded square footing of side B, at depth z. Boussinesq elastic
    solution, integrated with Gauss-Legendre quadrature in plan."""
    a = B / 2.0
    xi = a * _gx; eta = a * _gx
    wx = a * _gw8; wy = a * _gw8
    XI, ETA = np.meshgrid(xi, eta, indexing="ij")
    W = np.outer(wx, wy)
    R2 = (dx - XI) ** 2 + (dy - ETA) ** 2 + z ** 2
    integrand = z ** 3 / R2 ** 2.5
    return (3.0 * q / (2.0 * math.pi)) * float(np.sum(W * integrand))

def group_sigma(footing_base_el, z_target_el=None):
    """Stress increase at El.729 under the centre of every Block C footing,
    produced by all twelve footings acting together."""
    if z_target_el is None:
        z_target_el = INP["mid_layer_el"][0]
    z = footing_base_el - z_target_el
    gx = INP["grid_x"][0]; gy = INP["grid_y"][0]
    pos = []
    for k in range(12):
        line = k // 4          # grid line 1, 2 or 3 (north to south)
        row = k % 4            # column row A, B, C, D (west to east)
        pos.append((line * gy, row * gx))
    out = {}
    for k, f in enumerate(FOOTINGS):
        q = f[6]; B = f[5]
        x0, y0 = pos[k]
        tot = 0.0
        for m, g in enumerate(FOOTINGS):
            xm, ym = pos[m]
            tot += dsigma_rect(g[6], g[5], z, x0 - xm, y0 - ym)
        out[f[0]] = tot
    return out, z

# ----------------------------------------------------------------------------
# 4. TIME-RATE  (Terzaghi 1-D, cv from VMT-2025-0109-CON)
# ----------------------------------------------------------------------------
def U_of_T(T):
    if T <= 0: return 0.0
    s = 0.0
    for m in range(0, 25):
        M = (math.pi / 2.0) * (2 * m + 1)
        s += (2.0 / M ** 2) * math.exp(-(M ** 2) * T)
    return max(0.0, min(1.0, 1.0 - s))

def T_of_U(U):
    lo, hi = 0.0, 50.0
    for _ in range(200):
        mid = (lo + hi) / 2.0
        if U_of_T(mid) < U: lo = mid
        else: hi = mid
    return (lo + hi) / 2.0

# ----------------------------------------------------------------------------
# 5. MONITORING RECORD  (read from the workbook, not retyped)
# ----------------------------------------------------------------------------
def read_monitoring():
    p = os.path.join(ROOT, "05_Field", "Settlement_Monitoring_BlockC.xlsx")
    wb = openpyxl.load_workbook(p, data_only=True)
    ws = wb["Readings"]
    rows, dates, vals = [], [], []
    for r in ws.iter_rows(min_row=1, values_only=True):
        if not isinstance(r[0], (int, float)) or not isinstance(r[1], str):
            continue
        try:
            d = dt.datetime.strptime(r[1].strip(), "%m/%d/%Y").date()
        except ValueError:
            continue
        nums = [float(v) for v in r[3:15]]
        dates.append(d); vals.append(nums); rows.append(r)
    return dates, vals

def main():
    R = {"inputs": {k: {"value": v[0], "units": v[1], "source": v[2]} for k, v in INP.items()},
         "footings": [{"mark": f[0], "column": f[1], "position": f[2],
                       "DL_kip": f[3], "LL_kip": f[4], "D_plus_L_kip": f[3] + f[4],
                       "B_ft": f[5], "q_net_psf": f[6], "mp": f[7]} for f in FOOTINGS]}

    Cc, Cr, e0, s0, sp = INP["Cc"][0], INP["Cr"][0], INP["e0"][0], INP["sigma_v0"][0], INP["sigma_p0"][0]
    H, cv, nd = INP["clay_H"][0], INP["cv"][0], INP["drainage"][0]
    q_eor = INP["dsigma_eor"][0]
    tol_t, tol_d, tol_over = INP["tol_total"][0], INP["tol_diff"][0], INP["tol_diff_over"][0]

    # ---- A. governing consolidation settlement at the EOR's stress increase
    A = {"sigma_v0": s0, "sigma_p0": sp, "Cc": Cc, "e0": e0, "H_ft": H, "q_psf": q_eor,
         "OCR": sp / s0,
         "Sc_ft_gir": sc_gir(q_eor, Cc, H, e0, s0)}
    A["Sc_in_gir"] = A["Sc_ft_gir"] * 12.0
    A["Sc_ft_twostage"] = sc_twostage(q_eor, Cc, Cr, H, e0, s0, sp)
    A["Sc_in_twostage"] = A["Sc_ft_twostage"] * 12.0
    A["Si_in"] = INP["Si_eor_max"][0]
    A["S_total_in"] = A["Si_in"] + A["Sc_in_gir"]
    A["utilisation_total"] = A["S_total_in"] / tol_t
    A["utilisation_consol_only"] = A["Sc_in_gir"] / tol_t
    # stress increase that would just satisfy the 1.0 in total tolerance
    # (with the EOR's 0.90 in immediate settlement retained)
    q_allow_total = s0 * (10 ** ((tol_t - A["Si_in"]) / 12.0 / (Cc * H / (1 + e0))) - 1)
    q_allow_only = s0 * (10 ** (tol_t / 12.0 / (Cc * H / (1 + e0))) - 1)
    A["q_allow_with_Si"] = q_allow_total
    A["q_allow_consol_only"] = q_allow_only
    R["A_governing"] = A

    # ---- B. independent sigma'0 build-up from the logged profile
    sv = sigma_v0_profile()
    sv["sigma_v0_recomputed"] = sv["total"]
    sv["delta_vs_input"] = sv["total"] - s0
    sv["Sc_in_at_recomputed_sigma"] = sc_twostage(q_eor, Cc, Cr, H, e0, sv["total"], sp) * 12.0
    R["B_sigma_v0_check"] = sv

    # ---- C. sensitivity of Sc to the stress increase (GIR Table 8-1 reproduced)
    tab = []
    for q in [100, 300, 500, 600, 700, 800, 900, 1000, 1200]:
        tab.append({"q_psf": q, "Sc_in": sc_gir(q, Cc, H, e0, s0) * 12.0,
                    "ratio_to_tol": sc_gir(q, Cc, H, e0, s0) * 12.0 / tol_t})
    R["C_sensitivity"] = tab
    # GIR Table 8-1 published values, for the reconciliation statement
    R["C_gir_table_8_1"] = {"100": 0.7, "300": 2.1, "600": 3.8, "1000": 5.9, "1200": 6.8}

    # ---- D. Boussinesq group stress at mid-clay for both founding elevations
    D = {}
    for key, el, src in (("calc_basis", INP["footing_base_calc"][0], "CB-GEO-007 Sheet 2 (El.740.5)"),
                         ("issued_dwg", INP["footing_base_dwg"][0], "S-201 Detail 3/S-201 Rev.4 (El.746.0)")):
        sig, z = group_sigma(el)
        per = []
        for f in FOOTINGS:
            sc = sc_gir(sig[f[0]], Cc, H, e0, s0) * 12.0
            per.append({"mark": f[0], "mp": f[7], "B_ft": f[5], "q_net_psf": f[6],
                        "dsigma_psf": sig[f[0]], "Sc_in": sc})
        smax = max(p["Sc_in"] for p in per); smin = min(p["Sc_in"] for p in per)
        pmax = max(per, key=lambda p: p["Sc_in"]); pmin = min(per, key=lambda p: p["Sc_in"])
        # differential between adjacent footings (one bay apart), normalised to 30 ft
        pos = {}
        for k in range(12):
            pos[f"F-C{k+1}"] = ((k // 4) * INP["grid_y"][0], (k % 4) * INP["grid_x"][0])
        diffs = []
        keys = list(pos)
        for a in range(len(keys)):
            for b in range(a + 1, len(keys)):
                dx = pos[keys[a]][0] - pos[keys[b]][0]; dy = pos[keys[a]][1] - pos[keys[b]][1]
                d = math.hypot(dx, dy)
                if d <= max(INP["grid_x"][0], INP["grid_y"][0]) + 1e-6:
                    sa = next(p["Sc_in"] for p in per if p["mark"] == keys[a])
                    sb = next(p["Sc_in"] for p in per if p["mark"] == keys[b])
                    diffs.append({"pair": f"{keys[a]}-{keys[b]}", "dist_ft": d,
                                  "dS_in": abs(sa - sb),
                                  "dS_over_30ft_in": abs(sa - sb) * tol_over / d})
        dmax = max(diffs, key=lambda x: x["dS_over_30ft_in"]) if diffs else None
        D[key] = {"footing_base_el": el, "source": src, "z_ft": z,
                  "dsigma_mean_psf": float(np.mean([p["dsigma_psf"] for p in per])),
                  "dsigma_max_psf": float(np.max([p["dsigma_psf"] for p in per])),
                  "dsigma_min_psf": float(np.min([p["dsigma_psf"] for p in per])),
                  "per_footing": per,
                  "Sc_max_in": smax, "Sc_min_in": smin,
                  "Sc_max_mark": pmax["mark"], "Sc_min_mark": pmin["mark"],
                  "dS_adjacent_max_in": max(d["dS_over_30ft_in"] for d in diffs) if diffs else None,
                  "dS_adjacent_max_pair": dmax["pair"] if dmax else None,
                  "dS_adjacent_max_raw_in": dmax["dS_in"] if dmax else None,
                  "dS_adjacent_max_dist_ft": dmax["dist_ft"] if dmax else None,
                  "diff_pairs": diffs}
    R["D_boussinesq"] = D

    # ---- E. time-rate of primary consolidation
    Hd = H / nd
    E = {"H_ft": H, "drainage_faces": nd, "Hd_ft": Hd, "cv_ft2_day": cv}
    for lab, U in (("t10", 0.10), ("t50", 0.50), ("t90", 0.90)):
        t = T_of_U(U) * Hd ** 2 / cv
        E[lab + "_days"] = t
        E[lab + "_yr"] = t / 365.25
    # state of consolidation at the latest reading, load applied from 01/15/2026
    d_last = dt.date(2026, 6, 26)
    for lab, start in (("from_2026_01_15", dt.date(2026, 1, 15)), ("from_2026_01_01", dt.date(2026, 1, 1))):
        t = (d_last - start).days
        T = cv * t / Hd ** 2
        U = U_of_T(T)
        E[lab] = {"start": start.isoformat(), "days": t, "T": T, "U": U,
                  "expected_Sc_in": A["Sc_in_gir"] * U}
    R["E_timerate"] = E

    # ---- F. monitoring record
    dates, vals = read_monitoring()
    npts = 12
    last = vals[-1]
    first_idx = 2  # third reading for the early-rate comparison
    F = {"rounds": len(dates), "first": dates[0].isoformat(), "last": dates[-1].isoformat()}
    F["max_settlement_in"] = min(last)
    F["max_settlement_mp"] = "MP-%d" % (last.index(min(last)) + 1)
    F["min_settlement_in"] = max(last)
    F["min_settlement_mp"] = "MP-%d" % (last.index(max(last)) + 1)
    F["ratio_to_total_tol"] = abs(min(last)) / tol_t
    # adjacent-pair differential at the last reading, normalised to 30 ft
    pos = {}
    for k in range(12):
        pos[f"MP-{k+1}"] = ((k // 4) * INP["grid_y"][0], (k % 4) * INP["grid_x"][0])
    mp_diffs = []
    keys = list(pos)
    for a in range(len(keys)):
        for b in range(a + 1, len(keys)):
            dd = math.hypot(pos[keys[a]][0] - pos[keys[b]][0], pos[keys[a]][1] - pos[keys[b]][1])
            if dd <= max(INP["grid_x"][0], INP["grid_y"][0]) + 1e-6:
                ia = int(keys[a].split("-")[1]) - 1; ib = int(keys[b].split("-")[1]) - 1
                dS = abs(last[ia] - last[ib])
                mp_diffs.append({"pair": f"{keys[a]}-{keys[b]}", "dist_ft": dd, "dS_in": dS,
                                 "dS_over_30ft_in": dS * tol_over / dd})
    mx = max(mp_diffs, key=lambda x: x["dS_over_30ft_in"])
    F["dS_adjacent_max_in"] = mx["dS_over_30ft_in"]
    F["dS_adjacent_raw_in"] = mx["dS_in"]
    F["dS_adjacent_pair"] = mx["pair"]
    F["dS_adjacent_dist_ft"] = mx["dist_ft"]
    F["dS_ratio_to_tol"] = mx["dS_over_30ft_in"] / tol_d
    F["dS_all_pairs_max_raw_in"] = max(abs(last[a] - last[b]) for a in range(npts) for b in range(npts))
    # rate history at the worst point (MP-7)
    iw = last.index(min(last))
    inc = []
    for k in range(1, len(dates)):
        ddays = (dates[k] - dates[k - 1]).days
        dS = vals[k][iw] - vals[k - 1][iw]
        inc.append({"interval": f"{dates[k-1].isoformat()} to {dates[k].isoformat()}",
                    "days": ddays, "dS_in": dS, "rate_in_per_day": dS / ddays})
    F["increments_mp_worst"] = inc
    early = sum(i["rate_in_per_day"] for i in inc[:3]) / 3.0
    late = sum(i["rate_in_per_day"] for i in inc[-3:]) / 3.0
    F["rate_first3_in_per_day"] = early
    F["rate_last3_in_per_day"] = late
    F["rate_ratio_late_over_early"] = late / early
    F["rate_last_round_in_per_day"] = inc[-1]["rate_in_per_day"]
    F["rate_last_round_in_per_month"] = inc[-1]["rate_in_per_day"] * 30.44
    F["rate_last_round_in_per_yr"] = inc[-1]["rate_in_per_day"] * 365.25
    # linear projection from the last reading to the 1.0 in tolerance
    rem = tol_t - abs(last[iw])
    F["remaining_to_total_tol_in"] = rem
    F["days_to_total_tol_at_last_rate"] = rem / abs(inc[-1]["rate_in_per_day"])
    F["date_to_total_tol_at_last_rate"] = (
        d_last + dt.timedelta(days=rem / abs(inc[-1]["rate_in_per_day"]))).isoformat()
    F["observed_over_computed_ultimate"] = abs(last[iw]) / A["Sc_in_gir"]
    # correlation of settlement with net bearing pressure (load dependence)
    qs = [f[6] for f in FOOTINGS]
    F["pearson_r_vs_qnet"] = float(np.corrcoef(qs, [abs(v) for v in last])[0, 1])
    dsig = [p["dsigma_psf"] for p in D["calc_basis"]["per_footing"]]
    F["pearson_r_vs_dsigma"] = float(np.corrcoef(dsig, [abs(v) for v in last])[0, 1])
    F["settlement_by_position"] = {}
    for f in FOOTINGS:
        F["settlement_by_position"][f[7]] = abs(last[FOOTINGS.index(f)])
    interior = [FOOTINGS.index(f) for f in FOOTINGS if f[2] == "interior"]
    corner = [FOOTINGS.index(f) for f in FOOTINGS if "corner" in f[2]]
    edge = [FOOTINGS.index(f) for f in FOOTINGS if f[2].startswith("edge")]
    F["mean_interior_in"] = float(np.mean([abs(last[i]) for i in interior]))
    F["mean_edge_in"] = float(np.mean([abs(last[i]) for i in edge]))
    F["mean_corner_in"] = float(np.mean([abs(last[i]) for i in corner]))
    R["F_monitoring"] = F

    # ---- G. verdict summary (drives the memorandum text)
    R["G_verdict"] = {
        "consolidation_computed_by_EOR": False,
        "Sc_in": A["Sc_in_gir"],
        "S_total_in": A["S_total_in"],
        "tol_total_in": tol_t,
        "tol_diff_in": tol_d,
        "total_exceeded": A["S_total_in"] > tol_t,
        "monitored_exceeded": abs(min(last)) > tol_t,
        "q_threshold_for_total_tol_psf": q_allow_total,
        "margin_factor_total": A["S_total_in"] / tol_t,
        "clear_for_register_closure": False,
        "determination": "NOT VERIFIED",
    }
    # ---- G2. position-class comparison (observed vs computed)
    cb = {p["mark"]: p for p in D["calc_basis"]["per_footing"]}
    cls = {"interior": [], "edge": [], "corner": []}
    for i, f in enumerate(FOOTINGS):
        c = "corner" if "corner" in f[2] else ("interior" if f[2] == "interior" else "edge")
        cls[c].append((abs(last[i]), cb[f[0]]["Sc_in"]))
    R["G2_position"] = {c: {"n": len(v),
                            "observed_mean_in": float(np.mean([x[0] for x in v])),
                            "computed_ultimate_mean_in": float(np.mean([x[1] for x in v])),
                            "observed_over_computed": float(np.mean([x[0] for x in v]) / np.mean([x[1] for x in v]))}
                        for c, v in cls.items()}
    R["G_verdict"]["diff_margin_computed"] = D["calc_basis"]["dS_adjacent_max_in"] / tol_d
    R["G_verdict"]["diff_margin_monitored"] = F["dS_adjacent_max_in"] / tol_d

    # ---- I. check summary (drives the memorandum tables)
    cb = D["calc_basis"]; dw = D["issued_dwg"]
    dist_cb = cb["dS_adjacent_max_raw_in"] / (cb["dS_adjacent_max_dist_ft"] * 12.0)
    dist_dw = dw["dS_adjacent_max_raw_in"] / (dw["dS_adjacent_max_dist_ft"] * 12.0)
    R["D_boussinesq"]["calc_basis"]["distortion"] = dist_cb
    R["D_boussinesq"]["calc_basis"]["distortion_recip"] = 1.0 / dist_cb
    R["D_boussinesq"]["issued_dwg"]["distortion"] = dist_dw
    R["D_boussinesq"]["issued_dwg"]["distortion_recip"] = 1.0 / dist_dw
    R["F_monitoring"]["distortion"] = F["dS_adjacent_raw_in"] / (F["dS_adjacent_dist_ft"] * 12.0)
    R["F_monitoring"]["distortion_recip"] = 1.0 / R["F_monitoring"]["distortion"]
    R["I_summary"] = [
        {"basis": "CB-GEO-007 Rev.0 as issued (immediate settlement only)",
         "Sc_in": 0.0, "Si_in": A["Si_in"], "total_in": A["Si_in"],
         "ratio": A["Si_in"] / tol_t, "diff_in": R["D_boussinesq"]["calc_basis"]["dS_adjacent_max_in"],
         "status": "EOR conclusion", "source": "CB-GEO-007 Sheet 3"},
        {"basis": "Consolidation per GIR Sec.8.1 at the EOR stress increase, q = 900 psf",
         "Sc_in": A["Sc_in_gir"], "Si_in": A["Si_in"], "total_in": A["S_total_in"],
         "ratio": A["S_total_in"] / tol_t,
         "diff_in": R["D_boussinesq"]["calc_basis"]["dS_adjacent_max_in"],
         "status": "Thelbridge recomputation", "source": "GIR Rev.2 Sec.8.1"},
        {"basis": "Consolidation, group stress recomputed at footing base El.740.5 (governing footing)",
         "Sc_in": cb["Sc_max_in"], "Si_in": A["Si_in"], "total_in": cb["Sc_max_in"] + A["Si_in"],
         "ratio": (cb["Sc_max_in"] + A["Si_in"]) / tol_t, "diff_in": cb["dS_adjacent_max_in"],
         "status": "Thelbridge independent check", "source": "Boussinesq, 12-footing group"},
        {"basis": "Consolidation, group stress recomputed at issue drawing base El.746.0 (governing footing)",
         "Sc_in": dw["Sc_max_in"], "Si_in": A["Si_in"], "total_in": dw["Sc_max_in"] + A["Si_in"],
         "ratio": (dw["Sc_max_in"] + A["Si_in"]) / tol_t, "diff_in": dw["dS_adjacent_max_in"],
         "status": "Thelbridge independent check", "source": "S-201 Rev.4 Detail 3 + Boussinesq"},
        {"basis": "Monitored to 06/26/2026 (MP-7)",
         "Sc_in": 0.0, "Si_in": 0.0, "total_in": abs(F["max_settlement_in"]),
         "ratio": abs(F["max_settlement_in"]) / tol_t, "diff_in": F["dS_adjacent_max_in"],
         "status": "Field record", "source": "SM-BLKC-2026-Rev14 Readings"},
    ]

    # ---- H. constraint register (one row per family; see register text)
    R["H_constraint_register"] = build_register(R)

    with open(OUT, "w") as f:
        json.dump(R, f, indent=2)
    print("written", OUT)
    return R


def build_register(R):
    """Constraint families defined by the Package A design-basis documents that
    govern Item 051. ONE row per family: document | clause | requirement |
    value | units | items.  Values are stated exactly as the governing clause
    states them (no derived or assumed numbers)."""
    rows = [
        dict(id="C-01", family="Total settlement tolerance",
             document="Specification Section 31 20 00 Rev.3 (03/06/2026)",
             clause="Article 3.6.A",
             requirement="Total settlement, completed foundation system (maximum)",
             value="1.0", units="in", items="051"),
        dict(id="C-02", family="Differential settlement tolerance",
             document="Specification Section 31 20 00 Rev.3 (03/06/2026)",
             clause="Article 3.6.A",
             requirement="Differential settlement over 30 ft (maximum)",
             value="0.5", units="in over 30 ft", items="051"),
        dict(id="C-03", family="Exceedance notice and load hold",
             document="Specification Section 31 20 00 Rev.3 (03/06/2026)",
             clause="Article 3.6.B",
             requirement="Where predicted or monitored settlement exceeds Article 3.6.A: notify EOR in writing; no additional load until written disposition",
             value="1.0 / 0.5", units="in (trigger)", items="051"),
        dict(id="C-04", family="Settlement monitoring and reporting",
             document="Specification Section 31 20 00 Rev.3 (03/06/2026)",
             clause="Article 3.6.C",
             requirement="Readings at frequency indicated on the Drawings, transmitted to Owner's Representative; cumulative settlement approaching either tolerance reported immediately",
             value="1.0 / 0.5", units="in (reporting trigger)", items="051"),
        dict(id="C-05", family="Serviceability verification requirement, Block C",
             document="Design Basis Memorandum CB-DBM-001 Rev.2 (11/14/2025)",
             clause="Sec.7.3",
             requirement="Clay settlement checked under service-level combinations; tolerances established in Spec 31 20 00 Art.3.6",
             value="1.0 / 0.5", units="in", items="051"),
        dict(id="C-06", family="Allowable bearing pressure, Block C footings",
             document="Design Basis Memorandum CB-DBM-001 Rev.2 (11/14/2025)",
             clause="Sec.9",
             requirement="Allowable bearing pressure at Block C spread footings on upper sand (net) and the elevation at which it applies",
             value="4000; 748 +/- 2", units="psf; ft el.", items="051"),
        dict(id="C-07", family="Consolidation settlement equation",
             document="Geotechnical Investigation Report KGI-2024-0417 Rev.2 (02/14/2025)",
             clause="Sec.8.1 (p.14)",
             requirement="Sc = Cc*H/(1+e0)*log10[(sigma'0+q)/sigma'0] at mid-depth of the clay, with the parameters of Table 5-1",
             value="Cc 0.28; e0 0.92; H 18; sigma'0 1850", units="-; -; ft; psf", items="048, 049, 051"),
        dict(id="C-08", family="Virgin-compression threshold",
             document="Geotechnical Investigation Report KGI-2024-0417 Rev.2 (02/14/2025)",
             clause="Sec.8.1 (p.14)",
             requirement="For q > (sigma'p - sigma'0) virgin compression along Cc governs; below it recompression",
             value="50", units="psf", items="049, 051"),
        dict(id="C-09", family="Time-rate of consolidation and drainage",
             document="Geotechnical Investigation Report KGI-2024-0417 Rev.2 (02/14/2025)",
             clause="Sec.8.1 (p.15)",
             requirement="18 ft layer drained on both faces; primary consolidation requires several years, longer than the construction schedule",
             value="18; 2", units="ft; drainage faces", items="049, 051"),
        dict(id="C-10", family="Per-footing settlement computation obligation",
             document="Geotechnical Investigation Report KGI-2024-0417 Rev.2 (02/14/2025)",
             clause="Sec.9.1 (pp.16-17)",
             requirement="EOR must explicitly compute consolidation settlement for each governing footing and reconcile it against the total and differential tolerances",
             value="-", units="-", items="051"),
        dict(id="C-11", family="Response when computed settlement exceeds tolerance",
             document="Geotechnical Investigation Report KGI-2024-0417 Rev.2 (02/14/2025)",
             clause="Sec.9.1 (p.17)",
             requirement="If computed settlement exceeds tolerance: adjust footing sizes, combine footings into a mat, or consider a deep-foundation alternative",
             value="-", units="-", items="051"),
        dict(id="C-12", family="Preconsolidation pressure and OCR",
             document="Geotechnical Investigation Report KGI-2024-0417 Rev.2 (02/14/2025)",
             clause="Table 5-1 (p.11); Sec.5.2 (p.12)",
             requirement="Preconsolidation pressure of the CL aquitard and resulting overconsolidation ratio",
             value="1900; 1.03", units="psf; -", items="048, 049, 051"),
        dict(id="C-13", family="Stratum 2 geometry and unit weight",
             document="Geotechnical Investigation Report KGI-2024-0417 Rev.2 (02/14/2025)",
             clause="Sec.6.3 (p.12)",
             requirement="CL clay aquitard extent below Block C and total unit weight",
             value="738.0; 720.0; 18; 120", units="ft el.; ft el.; ft; pcf", items="048, 049, 051"),
        dict(id="C-14", family="Design water table",
             document="Geotechnical Investigation Report KGI-2024-0417 Rev.2 (02/14/2025)",
             clause="Sec.7.1 (p.14)",
             requirement="Design water table used for effective-stress and buoyancy evaluations",
             value="742.0", units="ft el.", items="002, 050, 051"),
        dict(id="C-15", family="Laboratory consolidation parameters (ASTM D2435)",
             document="Vantree Laboratory Report VMT-2025-0109-CON (01/09/2025)",
             clause="Sheet B-06 U3; Sheet B-08 U2",
             requirement="Consolidation and index parameters for Stratum 2 CL clay, samples B-06 U3 and B-08 U2",
             value="Cc 0.28; Cr 0.045; e0 0.92; sigma'p 1900; sigma'0 1850; cv 4.5E-4",
             units="-; -; -; psf; psf; cm2/s", items="051"),
        dict(id="C-16", family="Angular distortion limit",
             document="Calculation CB-GEO-007 Rev.0 (09/30/2025)",
             clause="Cover - Serviceability Criteria",
             requirement="Angular distortion between adjacent columns (AISC Design Guide 3 / Bjerrum limits)",
             value="1/500", units="-", items="051"),
        dict(id="C-17", family="Block C spread footing geometry (typical)",
             document="Sheet S-201 Rev.4 (05/29/2026)",
             clause="Detail 3/S-201",
             requirement="Typical interior spread footing, Block C: plan, thickness, top and underside elevation",
             value="7.5 x 7.5; 2.0; 748.0; 746.0", units="ft x ft; ft; ft el.; ft el.", items="051"),
        dict(id="C-18", family="Settlement monitoring plan requirement",
             document="Sheet S-101 Rev.4 (05/29/2026)",
             clause="Block C - Spread Footings note",
             requirement="Settlement monitoring per the project settlement monitoring plan",
             value="-", units="-", items="051"),
    ]
    return rows


if __name__ == "__main__":
    R = main()
    print(json.dumps({k: R[k] for k in ("A_governing", "B_sigma_v0_check")}, indent=2)[:3000])
