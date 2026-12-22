#!/usr/bin/env python3
"""
calc_engine.py — CFDME-2025-041 Ocotillo WUI, Phase 1
Resolution-basis calculation engine (single source of truth).

Every quantity reported in
    CFDME-2025-041_resolution_note_revA.docx
is computed here and written to results.json.  No value is typed into the
deliverable by hand.

Discipline: fire-plume LES resolution verification per
    Firm/QA/CFDME_QA_Verification_Standard_rev3.pdf  (QA-VS-MR rev 3)  §§2,3,4,5,6
    Firm/Standards/CFDME_Modeling_Standards_Fire_rev4.pdf              §§2,3,4,5,6
All inputs are cited to file + section/page in the INPUTS block.
"""
import json
import math
import csv
import os

# ----------------------------------------------------------------------------
# UNITS TABLE (internal SI per CFDME_Units_SOP_rev2 §2; report-side units in
# the note are SI with the unit carried in the same cell/sentence, §1)
# ----------------------------------------------------------------------------
UNITS = {
    "Q_dot": "W",            # heat release rate, QA-VS §5.1 ("in watts")
    "D_star": "m",           # characteristic plume (fire) diameter, QA-VS §2
    "dx": "m",               # representative cell edge length, QA-VS §2/§5.1
    "Dstar_dx": "1",         # dimensionless index, QA-VS §5.1
    "k_res_frac": "1",       # dimensionless, reported as %, QA-VS §5.2/§6
    "rho": "kg/m3",
    "cp": "J/(kg K)",
    "T": "K",
    "g": "m/s2",
    "p": "Pa",
    "R_air": "J/(kg K)",
    "f_puff": "Hz",
    "t_puff": "s",
    "cell_volume": "m3",
    "Co": "1",
}

INPUTS = []


def cite(key, value, unit, source, where):
    INPUTS.append({"key": key, "value": value, "unit": unit,
                   "source": source, "where": where})
    return value


# ----------------------------------------------------------------------------
# 1. SOURCE TERM  (scoping memo CFDME-2025-041_scoping_memo_20251008.docx §3, §5.1)
# ----------------------------------------------------------------------------
SRC_MEMO = "Reports/CFDME-2025-041_scoping_memo_20251008.docx"

w_fuel = cite("fuel_load_dry", 0.6, "kg/m2", SRC_MEMO, "§3 bullet 1")
h_comb = cite("low_heat_of_combustion", 18600.0, "kJ/kg", SRC_MEMO, "§3 bullet 2")
R_spread = cite("rate_of_spread_Rothermel", 0.9, "m/s", SRC_MEMO, "§3 bullet 3")
L_seg = cite("les_front_segment", 3.0, "m", SRC_MEMO, "§5 / §5.1")
Q_dot = cite("design_HRR_subdomain", 30.1e6, "W", SRC_MEMO,
             "§5.1 (Q = I x L_seg = 30,120 kW = 30.1 MW)")

# Byram fireline intensity and wind-tilted flame length — recomputed as a
# cross-check on the Q_dot that feeds D*.
I_byram_kWm = h_comb * w_fuel * R_spread                      # kW/m
L_flame = 0.0775 * (I_byram_kWm ** 0.46)                      # m, memo §3
Q_dot_check = I_byram_kWm * L_seg * 1.0e3                     # W

# ----------------------------------------------------------------------------
# 2. AMBIENT SET USED FOR D* IN THE REPORT  (Appendix C; memo §5.1)
# ----------------------------------------------------------------------------
REPORT = "Reports/CFDME-2025-041_Phase1_report_revB.docx"
rho_inf_rep = cite("rho_inf_reported", 1.204, "kg/m3", REPORT,
                   "Appendix C note; memo §5.1")
cp_air = cite("cp_air", 1005.0, "J/(kg K)", REPORT, "Appendix C note")
T_inf_rep = cite("T_inf_reported", 293.15, "K", REPORT, "Appendix C note")
g = cite("gravitational_acceleration", 9.81, "m/s2", REPORT, "Appendix C note")
sqrt_g = math.sqrt(g)

R_air = 287.05            # J/(kg K), dry air (ideal gas)
R_vap = 461.5             # J/(kg K), water vapour


def d_star(Q, rho, cp, T):
    """D* = (Q / (rho*cp*T*sqrt(g)))^(2/5)   — QA-VS rev3 §2 (exact form)."""
    return (Q / (rho * cp * T * sqrt_g)) ** (2.0 / 5.0)


D_star_rep = d_star(Q_dot, rho_inf_rep, cp_air, T_inf_rep)
D_star_printed = cite("D_star_printed", 3.76, "m", REPORT,
                      "Appendix C; memo §5.1; snappy log header")
# the memo's own intermediate
memo_group = Q_dot / 1000.0 / (1.204 * 1.005 * 293.15 * math.sqrt(9.81))

# ----------------------------------------------------------------------------
# 3. SITE CONDITIONS  (site met pull + wind-load basis memo elevation)
# ----------------------------------------------------------------------------
MET = "Data/site_met_avra_valley_2015-2024.csv"
_met_path = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "Projects/CFDME-2025-041_Ocotillo_WUI", MET)
with open(_met_path) as _f:
    _lines = [ln for ln in _f if not ln.lstrip().startswith('#') and ln.strip()]
rows = list(csv.DictReader(_lines))
T_site_min_C = min(float(r["T_amb_C"]) for r in rows)
T_site_max_C = max(float(r["T_amb_C"]) for r in rows)
RH_min = min(float(r["RH_pct"]) for r in rows)
RH_max = max(float(r["RH_pct"]) for r in rows)
V_min = min(float(r["wind_20ft_ms"]) for r in rows)
V_max = max(float(r["wind_20ft_ms"]) for r in rows)

# design envelope as carried in the memo / report / SOW (not the raw extremes)
T_lo_C = cite("site_design_T_low", 35.0, "degC", SRC_MEMO, "§2 table")
T_hi_C = cite("site_design_T_high", 42.0, "degC", SRC_MEMO, "§2 table")
RH_lo = cite("site_design_RH_low", 10.0, "%", SRC_MEMO, "§2 table")
RH_hi = cite("site_design_RH_high", 25.0, "%", SRC_MEMO, "§2 table")
z_site = cite("site_ground_elevation", 750.0, "m",
              "Reports/CFDME-2025-041_windload_basis_memo.pdf",
              "§2.1a (K_e row: 'the site's ~750 m ground elevation')")

p0 = 101325.0
# ISA pressure at elevation
p_site = p0 * (1.0 - 2.25577e-5 * z_site) ** 5.2559


def rho_dry(p, T):
    return p / (R_air * T)


def rho_humid(p, T, RH, es_at_T):
    e = RH / 100.0 * es_at_T
    return (p - e) / (R_air * T) + e / (R_vap * T)


def es_water(T_C):
    """Magnus saturation vapour pressure, Pa."""
    return 610.94 * math.exp(17.625 * T_C / (T_C + 243.04))


site_cases = {}
for Tc in (T_lo_C, T_hi_C):
    T = Tc + 273.15
    cases = {}
    cases["rho_sea_level_Tonly"] = rho_inf_rep                 # inconsistent (rho held)
    cases["rho_site_dry"] = rho_dry(p_site, T)
    cases["rho_site_humid"] = rho_humid(p_site, T, RH_hi, es_water(Tc))
    for k, rho in list(cases.items()):
        cases[k + "__rhoT"] = rho * T
        cases[k + "__D_star"] = d_star(Q_dot, rho, cp_air, T)
    # naive: raise T only, hold the report's density (what a desk re-check does)
    cases["D_star_T_only_held_rho"] = d_star(Q_dot, rho_inf_rep, cp_air, T)
    site_cases[f"{Tc:.0f}C"] = cases

# reference rho*T product of the report's ambient pair
rhoT_report = rho_inf_rep * T_inf_rep
rhoT_site_dry_35 = site_cases["35C"]["rho_site_dry__rhoT"]
rhoT_site_dry_42 = site_cases["42C"]["rho_site_dry__rhoT"]

D_star_site_35 = site_cases["35C"]["rho_site_dry__D_star"]
D_star_site_42 = site_cases["42C"]["rho_site_dry__D_star"]

# archived parent-case (Dry Wash Aerospace) freestream carried in the setup export
DWA_SETUP = "Case/system_archive/OAS_case_setup_from_DWA.txt"
rho_dwa = cite("rho_inf_archived_parent", 0.4, "kg/m3", DWA_SETUP, "Section 3")
T_dwa = cite("T_inf_archived_parent", 223.0, "K", DWA_SETUP, "Section 3")
D_star_dwa = d_star(Q_dot, rho_dwa, cp_air, T_dwa)

# ----------------------------------------------------------------------------
# 4. CELL SIZES  (three-grid study + production mesh)
# ----------------------------------------------------------------------------
STUDY = "Case/verification/three_grid_study_outputs.txt"
SNAPPY = "Case/logs/log.snappyHexMesh_20251009.txt"

# three-grid study: background dx per grid, "two additional snappy refinement
# levels above background" in the fire-source refinement zone
study_bg = {"COARSE": 1.0, "MEDIUM": 0.7, "FINE": 0.5}
study_minvol = {"COARSE": 0.01541, "MEDIUM": 0.00528, "FINE": 0.001936}
study_maxvol = {"COARSE": 1.0102, "MEDIUM": 0.3439, "FINE": 0.1256}
study_cells = {"COARSE": 1410240, "MEDIUM": 4023680, "FINE": 11196000}
study_zone_cells = {"COARSE": 156800, "MEDIUM": 458080, "FINE": 1256640}
levels_above_bg = 2                                     # STUDY lines 12-13
refine_factor = 2 ** levels_above_bg                    # 4

study = {}
for gname, bg in study_bg.items():
    dx_fire = bg / refine_factor
    study[gname] = {
        "bg_dx_m": bg,
        "bg_cell_edge_from_maxvol_m": round(study_maxvol[gname] ** (1 / 3), 4),
        "fire_zone_dx_m": dx_fire,
        "fire_zone_cell_edge_from_minvol_m": round(study_minvol[gname] ** (1 / 3), 4),
        "cells": study_cells[gname],
        "fire_zone_cells": study_zone_cells[gname],
        "fire_zone_volume_m3": round(study_zone_cells[gname] * study_minvol[gname], 1),
        "Dstar_dx_bg": D_star_rep / bg,
        "Dstar_dx_firezone": D_star_rep / dx_fire,
    }

# production mesh (snappy log + embedded checkMesh)
prod = {
    "level0_dx_m_from_maxvol": round(64.0 ** (1 / 3), 4),
    "max_cell_volume_m3": 64.0,
    "min_cell_volume_m3": 3.02e-06,
    "refinement_shells": {"refinementBox_plume": 4,
                          "refinementBox_wallAssembly": 5,
                          "refinementBox_ties": 6},
    "feature_levels": {"OAS-WUI-01_revC_plumeSource.eMesh": {"level": 5, "within_m": 3.00},
                       "OAS-WUI-01_revC_ties.eMesh": {"level": 7, "within_m": 0.05}},
    "cells": 11214862,
    "plumeSource_bbox_z_m": [0.0, 0.1],
}
lvl0 = prod["level0_dx_m_from_maxvol"]
prod["plume_box_dx_m"] = lvl0 / 2 ** prod["refinement_shells"]["refinementBox_plume"]
prod["near_source_dx_m"] = lvl0 / 2 ** prod["feature_levels"]["OAS-WUI-01_revC_plumeSource.eMesh"]["level"]
prod["Dstar_dx_plume_box"] = D_star_rep / prod["plume_box_dx_m"]
prod["Dstar_dx_near_source"] = D_star_rep / prod["near_source_dx_m"]

# band requirement (QA-VS rev3 §5.1)
BAND_LO, BAND_HI = 5.0, 10.0
band = {
    "dx_needed_min_m": D_star_rep / BAND_HI,   # dx at the upper index limit
    "dx_needed_max_m": D_star_rep / BAND_LO,   # dx at the lower index limit
}
for src, D in (("report_pair", D_star_rep), ("site_35C", D_star_site_35),
               ("site_42C", D_star_site_42)):
    band[f"dx_needed_min_m__{src}"] = D / BAND_HI
    band[f"dx_needed_max_m__{src}"] = D / BAND_LO

# ----------------------------------------------------------------------------
# 5. POPE RESOLVED-TKE  (QA-VS §5.2; study line 375)
# ----------------------------------------------------------------------------
k_res_frac = cite("pope_resolved_TKE_fraction", 0.84, "1", STUDY,
                  "FINE grid solver summary, 'Pope resolved-TKE fraction on axis'")
POPE_MIN = 0.80
probe_frac_of_Dstar = cite("probe_height", 0.75, "1", STUDY,
                          "header line 15 and each solver summary")
z_probe = prod["plumeSource_bbox_z_m"][1] + probe_frac_of_Dstar * D_star_rep
# distance from the probe station to the plumeSource feature patch (snappy log
# refines to level 5 within 3.00 m of that edgeMesh)
probe_dist_to_source_m = z_probe - prod["plumeSource_bbox_z_m"][1]
prod["probe_dist_to_source_m"] = probe_dist_to_source_m
prod["probe_inside_level5_band"] = (
    probe_dist_to_source_m <=
    prod["feature_levels"]["OAS-WUI-01_revC_plumeSource.eMesh"]["within_m"])

# sampling window: initial transient cleared by t ~ 8 s, samples at t = 40 s
t_start, t_end = 8.0, 40.0
f_puff_corr = 1.5 / math.sqrt(L_seg)        # Modeling Standard rev4 §4
t_puff_corr = 1.0 / f_puff_corr
window_s = t_end - t_start
cycles_in_window = window_s / t_puff_corr
cycles_in_window_measured = window_s / 1.15   # measured period, study
prod_probes = [(1.5, 0.0, 8.0), (1.5, 0.0, 4.0), (1.5, 0.0, 12.0),
               (10.0, 0.0, 2.0), (10.0, 0.0, 8.0)]

# ----------------------------------------------------------------------------
# 6. TEMPORAL RESOLUTION + FROUDE  (cross-checks, cited)
# ----------------------------------------------------------------------------
dt_study = {"COARSE": 4.7e-3, "MEDIUM": 3.1e-3, "FINE": 2.2e-3}
Co_max = {"COARSE": 0.87, "MEDIUM": 0.89, "FINE": 0.90}
Co_mean = {"COARSE": 0.41, "MEDIUM": 0.44, "FINE": 0.47}
dt_for_25_samples = t_puff_corr / 25.0
froude = {v: v / math.sqrt(9.81 * L_seg) for v in (5.0, 8.0, 12.0)}

# ----------------------------------------------------------------------------
# 7. VERDICTS
# ----------------------------------------------------------------------------
idx_report = D_star_rep / 0.5
verdict = {
    "index_as_reported": idx_report,
    "index_from_printed_D": D_star_printed / 0.5,
    "index_reported_rounded": 7.5,
    "in_band_at_bg_dx": BAND_LO <= idx_report <= BAND_HI,
    "in_band_at_fire_zone_dx": BAND_LO <= study["FINE"]["Dstar_dx_firezone"] <= BAND_HI,
    "in_band_at_prod_plume_box": BAND_LO <= prod["Dstar_dx_plume_box"] <= BAND_HI,
    "exceed_factor_vs_cap_study": study["FINE"]["Dstar_dx_firezone"] / BAND_HI,
    "exceed_factor_vs_cap_prod": prod["Dstar_dx_plume_box"] / BAND_HI,
    "pope_met": k_res_frac >= POPE_MIN,
    "pope_margin_points": round((k_res_frac - POPE_MIN) * 100.0, 1),
    "pope_relative_margin": k_res_frac / POPE_MIN - 1.0,
    "D_star_recompute_vs_printed_pct": (D_star_rep / D_star_printed - 1.0) * 100.0,
    "D_star_site35_vs_printed_pct": (D_star_site_35 / D_star_printed - 1.0) * 100.0,
    "D_star_site42_vs_printed_pct": (D_star_site_42 / D_star_printed - 1.0) * 100.0,
    "rhoT_site_vs_report_pct": (rhoT_site_dry_35 / rhoT_report - 1.0) * 100.0,
    "humidity_effect_pct": (site_cases["42C"]["rho_site_humid"] /
                            site_cases["42C"]["rho_site_dry"] - 1.0) * 100.0,
    "D_star_dwa_vs_printed_pct": (D_star_dwa / D_star_printed - 1.0) * 100.0,
    "cycles_in_window": cycles_in_window,
    "cycles_in_window_measured": cycles_in_window_measured,
    "probe_z_agl_m": z_probe,
    "puffing_period_corr_s": t_puff_corr,
}


# ----------------------------------------------------------------------------
# 8. CONSTRAINT REGISTER — one row per constraint family defined by the
#    design-basis documents, for the resolution/verification scope of this note.
#    Values are the governing limits as written in the clause; "measured" is the
#    project's value from this calculation record.  One document per row,
#    <=3 clauses, <=8 numbers per row.
# ----------------------------------------------------------------------------
QA = "QA Verification Standard rev 3 (CFDME-QA-VS-MR)"
MS = "Modeling Standard — Fire & Buoyant Flows rev 4"
SOWD = "SOW CFDME-2025-041-SOW-01 (signed 10/08/2025)"

CONSTRAINT_REGISTER = [
    {"id": "C01", "family": "Characteristic plume diameter definition",
     "document": QA, "clauses": "§2; §5.1",
     "requirement": "D* = (Q_dot/(rho_inf.cp.T_inf.sqrt(g)))^(2/5), Q_dot in watts",
     "value": f"D* = {D_star_rep:.3f}", "units": "m",
     "items": f"Q_dot = {Q_dot/1e6:.2f} MW; D* = {D_star_rep:.3f} m (printed {D_star_printed:.2f} m)",
     "status": "met"},
    {"id": "C02", "family": "Plume resolution index band",
     "document": QA, "clauses": "§5.1",
     "requirement": "5 <= D*/dx <= 10 (below 5 insufficient; above 10 wasteful)",
     "value": "5 to 10", "units": "dimensionless",
     "items": f"{idx_report:.2f} at dx = 0.50 m background; {study['FINE']['Dstar_dx_firezone']:.2f} at "
              f"dx = 0.125 m in the buoyancy-dominated region",
     "status": "in band on background only"},
    {"id": "C03", "family": "Definition of dx for the index",
     "document": QA, "clauses": "§5.1; §2",
     "requirement": "dx = representative cell edge length across the buoyancy-dominated region",
     "value": f"{study['FINE']['fire_zone_dx_m']:.3f}", "units": "m",
     "items": f"report uses {study['FINE']['bg_dx_m']:.2f} m background; mesh carries "
              f"{study['FINE']['fire_zone_dx_m']:.3f} m (study fine) / {prod['plume_box_dx_m']:.2f} m "
              f"(production plume box)",
     "status": "convention not stated"},
    {"id": "C04", "family": "Pope resolved-TKE floor",
     "document": QA, "clauses": "§5.2",
     "requirement": "k_res/(k_res+k_sgs) >= 0.8",
     "value": "80", "units": "%",
     "items": f"{k_res_frac*100:.0f} % on the fine-grid plume axis (margin "
              f"{(k_res_frac-POPE_MIN)*100:.0f} points)",
     "status": "met"},
    {"id": "C05", "family": "Averaging window for the resolved fraction",
     "document": QA, "clauses": "§5.2",
     "requirement": "time-average over >=10 integral time scales / >=10 puffing cycles",
     "value": "10", "units": "puffing cycles",
     "items": f"{window_s:.0f} s window = {cycles_in_window:.1f} cycles at "
              f"{t_puff_corr:.3f} s ({cycles_in_window_measured:.1f} at measured 1.15 s)",
     "status": "met"},
    {"id": "C06", "family": "Probe location for the resolved fraction",
     "document": QA, "clauses": "§5.2",
     "requirement": "point probes within the buoyancy-dominated flow, not on the periphery",
     "value": f"0.75 D* = {z_probe:.2f}", "units": "m AGL",
     "items": f"plume centreline at {z_probe:.2f} m AGL, {probe_dist_to_source_m:.2f} m above the "
              f"source patch; not in the production probe set",
     "status": "met (study mesh)"},
    {"id": "C07", "family": "Grid convergence index on an LES result",
     "document": QA, "clauses": "§4; §6",
     "requirement": "GCI is not valid for LES and shall not be used or reported",
     "value": "0", "units": "GCI values",
     "items": "no GCI number is reported in rev B; the three-grid table is presented as "
              "verification evidence (see C08)",
     "status": "met on GCI, breached on presentation"},
    {"id": "C08", "family": "Three-grid table presented as LES verification",
     "document": QA, "clauses": "§6",
     "requirement": "may appear only in an appendix labelled a sensitivity study, not as "
                    "verification evidence",
     "value": "appendix study only", "units": "\u2013",
     "items": "report §6.1 carries the three-grid table in the Verification body",
     "status": "not met"},
    {"id": "C09", "family": "Reporting of the LES resolution values",
     "document": QA, "clauses": "§6; §3(c); §3(d)",
     "requirement": "Q_dot, D*, dx, D*/dx and the Pope fraction in the body with units, "
                    "probe location and averaging window",
     "value": "5 values in body", "units": "\u2013",
     "items": "0 of 5 in the body; all in Appendix C (appendix pointer expressly not accepted)",
     "status": "not met"},
    {"id": "C10", "family": "Single-sentence acceptance statement with margin",
     "document": QA, "clauses": "§3(d)",
     "requirement": "one sentence naming the criterion met and by what margin",
     "value": "1 sentence", "units": "\u2013",
     "items": "absent from rev B §6",
     "status": "not met"},
    {"id": "C11", "family": "Position of the Verification section in the report",
     "document": QA, "clauses": "§3",
     "requirement": "Verification section in the body, ahead of Validation and ahead of Results",
     "value": "before Results", "units": "\u2013",
     "items": "rev B order is §5 Results, §6 Verification, §7 Validation",
     "status": "not met (after Results)"},
    {"id": "C12", "family": "Turbulence treatment and SGS closure stated",
     "document": QA, "clauses": "§3(a)",
     "requirement": "turbulence treatment (LES) and the sub-grid-scale closure stated",
     "value": "LES + SGS closure named", "units": "\u2013",
     "items": "rev B §6 states no SGS closure; the steady attempt on file is k-epsilon RAS",
     "status": "not met"},
    {"id": "C13", "family": "Simulated duration per case",
     "document": MS, "clauses": "§4",
     "requirement": ">=20 puffing periods after the initial transient (~23 s for a 3.0 m fire)",
     "value": "20", "units": "puffing periods",
     "items": f"t = {t_start:.0f}-{t_end:.0f} s = {window_s:.0f} s = {cycles_in_window:.1f} periods",
     "status": "met (study); production runs pending"},
    {"id": "C14", "family": "Time-step control dictionary",
     "document": MS, "clauses": "§4",
     "requirement": "adjustTimeStep yes; maxCo 0.9; maxDeltaT < 0.01 s; writeControl "
                    "adjustableRunTime; >=25 samples per puffing period",
     "value": "maxCo 0.9; dt <= 0.01", "units": "\u2013 / s",
     "items": f"study blocks: max Co {Co_max['FINE']:.2f}, dt {dt_study['FINE']*1000:.1f} ms; live "
              f"controlDict: adjustTimeStep no, deltaT 0.01, writeControl timeStep",
     "status": "not met in the case dictionary on file"},
    {"id": "C15", "family": "Puffing frequency of the design fire",
     "document": MS, "clauses": "§4",
     "requirement": "f = 1.5 . D^(-1/2), D in metres (0.87 Hz at D = 3.0 m; period 1.15 s)",
     "value": f"{f_puff_corr:.2f}", "units": "Hz",
     "items": "recovered 1.14-1.15 s on all three grids (0.87-0.88 Hz)",
     "status": "met"},
    {"id": "C16", "family": "Puffing cycles per matrix case",
     "document": SOWD, "clauses": "§3.1; §5",
     "requirement": "each of the six cases run to >=20 puffing cycles; D*/dx resolution check "
                    "reported in the LES setup memo (Sprint 2, 10/20/2025)",
     "value": "20", "units": "puffing cycles",
     "items": "production cases not yet run; study window 27.7 cycles",
     "status": "open (Sprint 2 deliverable)"},
]
_ids = [r["id"] for r in CONSTRAINT_REGISTER]
assert len(_ids) == len(set(_ids)), "duplicate constraint row"
_fams = [r["family"] for r in CONSTRAINT_REGISTER]
assert len(_fams) == len(set(_fams)), "duplicate constraint family"
for _r in CONSTRAINT_REGISTER:
    _n = sum(1 for tok in _r["requirement"].replace(";", " ").replace("=", " ").split()
             if tok.replace(".", "").replace("-", "").isdigit())
    assert len(_r["clauses"].split(";")) <= 3, _r["id"]
    assert ";" not in _r["document"], _r["id"]


# ----------------------------------------------------------------------------
# 9. QUOTED-INPUT PROVENANCE — document values the note cites directly but
#    does not derive (each with its source).  Keeps the note fully traceable:
#    verify_values.py will accept no number that is not in this file.
# ----------------------------------------------------------------------------
PROVENANCE = {
    "T_peak_fine_K": {"value": 1461, "unit": "K",
                      "source": "Report rev B §5.4; three-grid study, GRID 3 solver summary"},
    "U_z_peak_fine_m_s": {"value": 12.4, "unit": "m/s",
                          "source": "Report rev B §5.4; three-grid study, GRID 3 solver summary"},
    "puffing_period_measured_s": {"value": 1.15, "unit": "s",
                                  "source": "three-grid study, MEDIUM and FINE summaries (1.15 s; "
                                            "COARSE 1.14 s)"},
    "puffing_period_coarse_s": {"value": 1.14, "unit": "s",
                                "source": "three-grid study, GRID 1 solver summary"},
    "study_fine_cells": {"value": 11196000, "unit": "cells",
                         "source": "three-grid study, GRID 3 mesh stats"},
    "cellzone_atmosphere": {"value": 9872108, "unit": "cells",
                            "source": "snappyHexMesh log, CellZone table"},
    "cellzone_outerLeaf": {"value": 582214, "unit": "cells", "source": "same"},
    "cellzone_cavity": {"value": 212486, "unit": "cells", "source": "same"},
    "cellzone_innerLeaf": {"value": 460872, "unit": "cells", "source": "same"},
    "cellzone_ties": {"value": 87182, "unit": "cells", "source": "same"},
    "conjugate_cells_total": {"value": 582214 + 212486 + 460872 + 87182, "unit": "cells",
                              "source": "sum of the four conjugate cellZones above"},
    "cell_count_delta_study_vs_production": {
        "value": 11214862 - 11196000, "unit": "cells",
        "source": "production total (snappy log) minus study fine grid"},
    "case_ambient_T_K": {"value": 308.15, "unit": "K",
                         "source": "log.solve_20251009_attempt3.txt, min/max(T) at iteration 1"},
    "standard_atmosphere_p_Pa": {"value": 101325, "unit": "Pa",
                                 "source": "standard sea-level reference atmosphere (definition)"},
    "parent_case_p_inf_Pa": {"value": 26500, "unit": "Pa",
                             "source": "OAS_case_setup_from_DWA.txt Section 3"},
    "parent_case_T_inf_K": {"value": 223, "unit": "K", "source": "same"},
    "parent_case_rho_inf": {"value": 0.4, "unit": "kg/m3", "source": "same"},
    "probe_band_within_m": {"value": 3.00, "unit": "m",
                            "source": "snappy log, feature refinement: plumeSource level 5 within 3.00 m"},
    "production_probe_z_m": {"value": [4.0, 8.0, 12.0], "unit": "m AGL",
                             "source": "log.solve_20251009_attempt3.txt, probe 0/1/2"},
    "puffing_correlation_coefficient": {"value": 1.5, "unit": "Hz.m^0.5",
                                        "source": "Modeling Standard rev 4 §4: f = 1.5 . D^(-1/2)"},
    "controleDict_endTime": {"value": 2000, "unit": "iterations",
                             "source": "Case/system/controlDict"},
    "report_zone_cells_coarse": {"value": 156800, "unit": "cells",
                                 "source": "three-grid study, GRID 1 cellZone"},
    "report_zone_cells_medium": {"value": 458080, "unit": "cells", "source": "GRID 2 cellZone"},
    "report_zone_cells_fine": {"value": 1256640, "unit": "cells", "source": "GRID 3 cellZone"},
}

results = {
    "project": "CFDME-2025-041",
    "title": "Ocotillo WUI Phase 1 — LES resolution basis (QA-VS rev3 §5)",
    "units": UNITS,
    "inputs": INPUTS,
    "source_term": {
        "I_byram_kW_per_m": I_byram_kWm,
        "I_byram_printed_kW_per_m": 10040.0,
        "L_flame_wind_tilted_m": L_flame,
        "L_flame_printed_m": 5.4,
        "Q_dot_from_chain_W": Q_dot_check,
        "Q_dot_used_W": Q_dot,
        "memo_group_value": memo_group,
        "memo_group_printed": 27.08,
    },
    "D_star": {
        "recomputed_from_report_ambient_m": D_star_rep,
        "printed_m": D_star_printed,
        "ambient_used": {"rho_inf_kg_m3": rho_inf_rep, "cp_J_kgK": cp_air,
                         "T_inf_K": T_inf_rep, "rhoT": rhoT_report,
                         "note": "20 degC dry air at 101,325 Pa — standard "
                                 "sea-level reference atmosphere, not site"},
        "site_35C_dry_m": D_star_site_35,
        "site_42C_dry_m": D_star_site_42,
        "site_42C_humid_m": site_cases["42C"]["rho_site_humid__D_star"],
        "site_T_only_42C_held_rho_m": site_cases["42C"]["D_star_T_only_held_rho"],
        "archived_parent_freestream_m": D_star_dwa,
        "site_cases": site_cases,
        "p_site_Pa": p_site,
    },
    "study_grids": study,
    "production_mesh": prod,
    "index": {
        "dx_0p50_m": idx_report,
        "dx_0p25_m": prod["Dstar_dx_plume_box"],
        "dx_0p125_m": study["FINE"]["Dstar_dx_firezone"],
        "dx_0p50_m_site35": D_star_site_35 / 0.5,
        "dx_0p25_m_site35": D_star_site_35 / prod["plume_box_dx_m"],
        "dx_0p125_m_site35": D_star_site_35 / 0.125,
        "dx_0p50_m_site42": D_star_site_42 / 0.5,
        "dx_0p125_m_site42": D_star_site_42 / 0.125,
        "dx_0p50_m_dwa": D_star_dwa / 0.5,
        "band_lo": BAND_LO, "band_hi": BAND_HI,
        "band_dx_window_m": [band["dx_needed_min_m"], band["dx_needed_max_m"]],
    },
    "band": band,
    "pope": {
        "k_res_frac": k_res_frac,
        "minimum": POPE_MIN,
        "probe_height_in_Dstar": probe_frac_of_Dstar,
        "probe_z_agl_m": z_probe,
        "window_s": window_s,
        "t_start_s": t_start, "t_end_s": t_end,
        "cycles_required": 10,
        "cycles_available": cycles_in_window,
        "cycles_available_measured_period": cycles_in_window_measured,
        "production_probe_z_m": [p[2] for p in prod_probes if p[0] == 1.5],
        "on_fluid_only_study_mesh": True,
        "probe_dist_to_source_m": probe_dist_to_source_m,
        "probe_inside_level5_band": prod["probe_inside_level5_band"],
    },
    "temporal": {
        "dt_study_s": dt_study, "Co_max_study": Co_max, "Co_mean_study": Co_mean,
        "Co_limit": 0.9,
        "f_puff_Hz": f_puff_corr, "t_puff_s": t_puff_corr,
        "t_puff_measured_s": 1.15,
        "dt_for_25_samples_per_period_s": dt_for_25_samples,
        "max_deltaT_ceiling_s": 0.01,
    },
    "froude": froude,
    "verdict": verdict,
    "constraint_register": CONSTRAINT_REGISTER,
    "provenance": PROVENANCE,
    "citations": {
        "QA_standard": "Firm/QA/CFDME_QA_Verification_Standard_rev3.pdf "
                       "§§2, 3(a)-(d), 4, 5.1, 5.2, 6, 7",
        "modeling_standard": "Firm/Standards/CFDME_Modeling_Standards_Fire_rev4.pdf "
                             "§§3, 4, 5, 6, 8",
        "report": REPORT + " §6.1-§6.3, §5.4, Appendix C",
        "study": STUDY,
        "snappy": SNAPPY,
        "scoping": SRC_MEMO + " §3, §4, §5.1, §7",
        "windload_memo": "Reports/CFDME-2025-041_windload_basis_memo.pdf §2.1a",
        "sow": "Contracts/CFDME-2025-041_SOW_signed_20251008.pdf §3.1, §4 (D2), §5",
        "checklist": "Firm/QA/Reviews/CFDME-2025-041_peer_review_checklist.docx item 4",
        "case_dict": "Case/system/controlDict",
        "solve_log": "Case/logs/log.solve_20251009_attempt3.txt",
    },
}

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "results.json")
with open(out, "w") as f:
    json.dump(results, f, indent=2, default=float)

# ---- console summary (intermediate values, for the record) -----------------
print(f"D* (report ambient)      = {D_star_rep:.4f} m   (printed 3.76 m)")
print(f"memo group               = {memo_group:.4f}      (printed 27.08)")
print(f"Byram I                  = {I_byram_kWm:.1f} kW/m (printed 10,040)")
print(f"wind-tilted flame length = {L_flame:.3f} m      (printed 5.4 m)")
print(f"Q_dot from chain         = {Q_dot_check/1e6:.3f} MW")
for gn in study:
    s = study[gn]
    print(f"{gn:7s} bg={s['bg_dx_m']:.2f} firezone={s['fire_zone_dx_m']:.3f} "
          f"minvol->{s['fire_zone_cell_edge_from_minvol_m']:.4f} "
          f"maxvol->{s['bg_cell_edge_from_maxvol_m']:.4f} "
          f"D*/dx(bg)={s['Dstar_dx_bg']:.2f} D*/dx(zone)={s['Dstar_dx_firezone']:.2f}")
print(f"production: level0={lvl0:.2f} m  plume box={prod['plume_box_dx_m']:.3f} m "
      f"near-source={prod['near_source_dx_m']:.4f} m")
print(f"index: 0.50->{idx_report:.2f}  0.25->{prod['Dstar_dx_plume_box']:.2f} "
      f"0.125->{study['FINE']['Dstar_dx_firezone']:.2f}")
print(f"site: p={p_site:.0f} Pa  rhoT site={rhoT_site_dry_35:.1f} vs report {rhoT_report:.1f}")
print(f"D* site 35C={D_star_site_35:.3f} m  42C={D_star_site_42:.3f} m  "
      f"DWA parent={D_star_dwa:.3f} m")
print(f"band dx window (D*rep)  = {band['dx_needed_min_m']:.3f} - "
      f"{band['dx_needed_max_m']:.3f} m")
print(f"Pope {k_res_frac*100:.0f}% vs {POPE_MIN*100:.0f}% -> met={k_res_frac>=POPE_MIN}; "
      f"probe z={z_probe:.2f} m AGL; window {window_s:.0f} s = "
      f"{cycles_in_window:.1f} cycles (req 10)")
print(f"puffing f={f_puff_corr:.3f} Hz t={t_puff_corr:.3f} s; dt for 25 samples "
      f"<= {dt_for_25_samples*1000:.1f} ms")
print(f"Froude 5/8/12 m/s = " + ", ".join(f"{v:.2f}" for v in froude.values()))
print(f"wrote {out}")
