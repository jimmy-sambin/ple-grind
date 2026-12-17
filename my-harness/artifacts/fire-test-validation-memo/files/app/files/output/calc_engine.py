#!/usr/bin/env python3
"""
CFDME-2025-041  Ocotillo WUI, Phase 1 -- E119 companion-simulation validation engine.
Single source of truth for every number reported in the Section 7 validation memo.

Method (all cited):
  * S  = simulation prediction, crossing time of the governing thermal-transmission
         criterion in Validation/E119_companion_sim_results.csv (run of record,
         OAS-WUI-01_revC).  Crossing found by linear interpolation between the
         bracketing samples, NOT the first sample that trips the limit.
  * D  = 118 min, certified single-point endurance from Red Butte report
         RBFMT-25-0918 Sec. 5.2/5.3/6 (Validation QA Procedure rev 2 Sec. 6).
  * E  = S - D                       (CFDME-QA-VAL-002 rev 2 Sec. 3; ASME V&V 20 Sec. 1)
  * u_val = sqrt(u_num^2+u_inp^2+u_exp^2) = sqrt(4^2+6^2+5^2) (Sec. 4)
  * criterion |E| <= 0.10*D          (Sec. 5)
  * E119 rises: average 139 degC, single point 181 degC above initial ambient
    (ASTM E119 via RBFMT-25-0918 Sec. 1; Standards Digest rev 1 Sec. 1).
Outputs: validation_results.json, E119_crossing_analysis.csv, constraint_register.csv
Run:  python3 calc_engine.py
"""
import csv, json, math, os

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = "/app/files/Projects/CFDME-2025-041_Ocotillo_WUI"
SIM_CSV = os.path.join(PROJ, "Validation", "E119_companion_sim_results.csv")

# ----------------------------------------------------------------------------
# 0. Units table (CFDME_Units_SOP_rev2 Sec. 2): value, unit of record, source
# ----------------------------------------------------------------------------
UNITS = {
    "time": ("min", "E119 endurance reporting, Units SOP rev2 Sec.2 (time: s; min acceptable in E119 endurance reporting)"),
    "temperature_rise": ("degC", "ASTM E119 rise criteria, Units SOP rev2 Sec.2 (relative/engineering temperature)"),
    "temperature_abs": ("degC", "unexposed/exposed surface temperatures, Units SOP rev2 Sec.2"),
    "error": ("min", "E = S - D, Validation Procedure rev2 Sec.3"),
    "uncertainty": ("min", "u_val, Validation Procedure rev2 Sec.4"),
    "length_assembly": ("mm", "Units SOP rev2 Sec.2 (length - assembly detail)"),
    "percent": ("%", "dimensionless ratio reported in percent"),
}

# ----------------------------------------------------------------------------
# 1. Inputs of record, each with its citation
# ----------------------------------------------------------------------------
INPUTS = {
    "ambient_initial_C": (21.0, "RBFMT-25-0918 Sec. 3.4 (initial ambient, avg TC-A1/TC-A2 at t=0); "
                                "confirms E119_companion_sim_results.csv t=0 row = 21.0 degC"),
    "criterion_avg_rise_degC": (139.0, "ASTM E119 average unexposed-face rise; RBFMT-25-0918 Sec.1 and Sec.5.1; "
                                      "Standards Digest rev1 Sec.1(1)"),
    "criterion_sp_rise_degC": (181.0, "ASTM E119 single-point unexposed-face rise; RBFMT-25-0918 Sec.1 and Sec.5.2; "
                                     "Standards Digest rev1 Sec.1(2)"),
    "D_certified_min": (118.0, "RBFMT-25-0918 Sec.5.2/5.3 ('Reported endurance D = 118 min'), certified at "
                               "1-hour by IWFPE-CERT-25-0374 Sec.2/3"),
    "D_test_avg_min": (163.0, "RBFMT-25-0918 Sec.5.1 (nine-TC mean reached 139 degC rise at 163 min)"),
    "D_client_amended_min": (129.0, "burn_data_original_vs_revised.csv / 20251009_Rennert_revised_burn_data.eml -- "
                                    "NOT admissible as D (Validation Procedure rev2 Sec.6)"),
    "test_mean_rise_at_governance_degC": (96.0, "RBFMT-25-0918 Sec.5.2 ('nine-thermocouple mean rise stood at "
                                               "approximately 96 degC' at 118 min)"),
    "u_num_min": (4.0, "Validation Procedure rev2 Sec.4.1 default for conjugate thermal simulation of a "
                       "compartment-wall assembly under E119"),
    "u_inp_min": (6.0, "Validation Procedure rev2 Sec.4.2 default (same class of problem)"),
    "u_exp_min": (5.0, "Validation Procedure rev2 Sec.4.3 default (calibrated Type-K, E119 furnace work)"),
    "criterion_fraction": (0.10, "Validation Procedure rev2 Sec.5 (|E| <= 10% of D)"),
    "rating_rung_1h_min": (60.0, "IWFPE-CERT-25-0374 Sec.3 (1-hour rating)"),
    "rating_rung_2h_min": (120.0, "IWFPE-CERT-25-0374 Sec.3 (next standard rung, requires 120 min)"),
}



# ----------------------------------------------------------------------------
# 1b. Documented constants: every number the memo quotes from a source document,
#     carried here with its citation so that no reported value is typed into the
#     memo or the register by hand. Values are read from the files where possible.
# ----------------------------------------------------------------------------
def read_budget_hours():
    """Mulshi contract hours from the project budget tracker."""
    import openpyxl
    wb = openpyxl.load_workbook(os.path.join(PROJ, "Ops", "CFDME-2025-041_budget_tracker.xlsx"), data_only=True)
    ws = wb["Budget"]
    import re as _re
    committed = actual = None
    for row in ws.iter_rows(values_only=True):
        if row and row[0] == "Mulshi contract hours":
            note = " ".join(str(c) for c in row if isinstance(c, str))
            m1 = _re.search(r"(\d+)\s+committed hours", note)
            m2 = _re.search(r"Actual:\s*(\d+)\s*hrs", note)
            committed = float(m1.group(1)) if m1 else None
            actual = float(m2.group(1)) if m2 else None
    return {"mulshi_committed_h": committed, "mulshi_actual_h": actual}


def read_geometry_extras():
    """Panel and parapet dimensions from the revC and revD FreeCAD documents."""
    import zipfile, re as _re
    out = {}
    c = zipfile.ZipFile(os.path.join(PROJ, "Geometry", "OAS-WUI-01_revC.FCStd")).read("Document.xml").decode()
    for name, key in (("Width_mm", "panel_width_mm"), ("Height_mm", "panel_height_mm")):
        m = _re.search(rf'<Property name="{name}"[^>]*>\s*<Float value="([-\d\.]+)"', c)
        out[key] = float(m.group(1))
    d = zipfile.ZipFile(os.path.join(PROJ, "Geometry", "OAS-WUI-01_revD.FCStd")).read("Document.xml").decode()
    for name, key in (("ParapetHeight_mm", "parapet_height_mm"), ("TotalHeight_mm", "parapet_total_height_mm"),
                      ("Coping_mm", "coping_mm"), ("CopingOverhang_mm", "coping_overhang_mm")):
        m = _re.search(rf'<Property name="{name}"[^>]*>\s*<Float value="([-\d\.]+)"', d)
        out[key] = float(m.group(1))
    return out


DOCUMENTED = {
    "e119_curve": {"T_5_min_degC": 538, "T_10_min_degC": 704, "T_30_min_degC": 843, "T_60_min_degC": 927,
                   "coefficient_degC": 345, "base_degC": 20, "time_multiplier": 8,
                   "source": "Standards Digest rev1 §1 (p.1); curve T = 20 + 345 log10(8t + 1) degC"},
    "furnace_tolerance": {"at_1hr_percent": 10, "at_2hr_percent": 7.5,
                          "source": "RBFMT-25-0918 §4 (p.3)"},
    "froude": {"Fr_at_5_mps": 0.92, "Fr_at_8_mps": 1.48, "Fr_at_12_mps": 2.21, "D_char_m": 3.0,
               "source": "scoping memo 20251008 §4 (table 3)"},
    "transient": {"puffing_Hz": 0.87, "period_s": 1.15, "maxCo": 0.9, "maxDeltaT_s": 0.01,
                  "min_puffing_periods": 20, "min_span_s": 23,
                  "source": "Modeling Standard rev4 §4 (p.2-3)"},
    "les": {"D_star_m": 3.76, "dx_m": 0.5, "Dstar_dx": 7.5, "pope_percent": 84, "Q_MW": 30.1,
            "source": "scoping memo §5.1; Case/verification/three_grid_study_outputs.txt"},
    "solids": {"concrete_k_W_mK": 1.4, "concrete_rho_kg_m3": 2200, "concrete_cp_J_kgK": 900,
               "steel_k_W_mK": 45, "steel_rho_kg_m3": 7850, "steel_cp_J_kgK": 490,
               "emissivity_concrete": 0.90, "emissivity_steel": 0.25,
               "band_split_um": 2.5, "radiation_directions": 4, "radiation_bands": 2,
               "source": "Modeling Standard rev4 Appendix A (p.5), §3.4"},
    "gci": {"refinement_ratio_min": 1.3, "safety_factor": 1.25, "n_grids": 3,
            "source": "QA Verification Standard rev3 §4 (p.2)"},
    "conversions": {"psf_Pa": 47.88, "psi_Pa": 6895, "lbf_N": 4.448, "in_mm": 25.4, "ft_m": 0.3048,
                    "btu_hr_ft2_W_m2": 3.155, "kelvin_offset": 273.15,
                    "degF_at_139_degC": 250, "degF_at_181_degC": 325,
                    "source": "Units SOP rev2 §3 (p.2); RBFMT-25-0918 §1 for the degF values"},
    "asce": {"q_factor": 0.00256, "K_zt": 1.0, "K_e": 1.0, "G": 0.85, "C_p": 0.8, "K_d": 0.85, "V_mph": 96,
             "source": "Standards Digest rev1 §3 (p.2-4)"},
    "site": {"wind_directions_deg": [240, 270], "wind_speeds_mps": [5, 8, 12],
             "source": "SOW §3.1 matrix; report revB §2.2"},
    "specimen": {"specimen_size_m": 3.05,
                 "source": "RBFMT-25-0918 §2 (p.1): 3.05 m x 3.05 m specimen"},
    "rbft_instrumentation": {"n_unexposed_tc": 9, "edge_clearance_mm": 305, "calibration_validity_days": 90,
                             "plotter_tc_id": 10,
                             "source": "RBFMT-25-0918 §3.1-3.4, §7 (p.2-5)"},
    "registrations": {"cfd_pe": 48213, "rating_pe": 45106,
                      "source": "CFDME-QA-VAL-002 rev2 §9 (AZ PE #48213); IWFPE-CERT-25-0374 seal (AZ PE #45106)"},
}


def build_documented():
    doc = {k: dict(v) for k, v in DOCUMENTED.items()}
    doc["project_geometry"] = dict(read_geometry_extras(),
                                   source="OAS-WUI-01_revC.FCStd (panel) and OAS-WUI-01_revD.FCStd (parapet)")
    doc["budget"] = dict(read_budget_hours(),
                         source="Ops/CFDME-2025-041_budget_tracker.xlsx, sheet Budget, line 'Mulshi contract hours'")
    # imperial cross-reads, computed from the assembly values of record
    mm = {p: v for p, v in zip(("leaf", "cavity", "overall", "spacing", "embedment"), (50.0, 205.0, 305.0, 600.0, 25.0))}
    doc["imperial"] = {f"{k}_in": round(v / DOCUMENTED["conversions"]["in_mm"], 2) for k, v in mm.items()}
    doc["imperial"]["tie_in"] = round(3.8 / DOCUMENTED["conversions"]["in_mm"], 2)
    doc["imperial"]["source"] = "computed from the assembly values of record at 1 in = 25.4 mm (Units SOP rev2 §3)"
    return doc


# ----------------------------------------------------------------------------
# 2. Read the companion run
# ----------------------------------------------------------------------------
def read_sim(path=SIM_CSV):
    rows = []
    header = None
    with open(path, newline="", encoding="utf-8") as fh:
        for line in fh:
            if line.startswith("#") or not line.strip():
                continue
            if header is None:
                header = [c.strip() for c in line.split(",")]
                continue
            vals = [c.strip() for c in line.split(",")]
            rows.append({k: float(v) for k, v in zip(header, vals)})
    rows.sort(key=lambda r: r["time_min"])
    return header, rows


def crossing_time(rows, key, threshold, tkey="time_min"):
    """First time the series reaches `threshold`, linearly interpolated between
    the two bracketing samples. Also returns the first sample that trips it."""
    prev = None
    for r in rows:
        t, v = r[tkey], r[key]
        if v >= threshold:
            if prev is None:                      # already at/over at first sample
                return {"crossing_min": t, "t_lo": t, "v_lo": v, "t_hi": t, "v_hi": v,
                        "trip_sample_min": t, "interpolated": False}
            t_lo, v_lo = prev[tkey], prev[key]
            frac = (threshold - v_lo) / (v - v_lo)
            return {"crossing_min": t_lo + frac * (t - t_lo), "t_lo": t_lo, "v_lo": v_lo,
                    "t_hi": t, "v_hi": v, "trip_sample_min": t, "interpolated": True}
        prev = r
    raise ValueError(f"{key} never reaches {threshold}")


def series_at(rows, t, key, tkey="time_min"):
    """Linearly interpolated value of `key` at time t."""
    prev = None
    for r in rows:
        if r[tkey] >= t:
            if prev is None:
                return r[key]
            f = (t - prev[tkey]) / (r[tkey] - prev[tkey])
            return prev[key] + f * (r[key] - prev[key])
        prev = r
    raise ValueError("t out of range")


def e119_curve(t_min):
    """ASTM E119 standard time-temperature curve, T = 20 + 345*log10(8t+1) degC.
    (Standards Digest rev1 Sec.1 'standard fire exposure'; informational only.)"""
    return 20.0 + 345.0 * math.log10(8.0 * t_min + 1.0)


# ----------------------------------------------------------------------------
# 3. Compute
# ----------------------------------------------------------------------------
def compute():
    header, rows = read_sim()
    amb = INPUTS["ambient_initial_C"][0]
    th_avg_abs = amb + INPUTS["criterion_avg_rise_degC"][0]      # 160.0 degC
    th_sp_abs = amb + INPUTS["criterion_sp_rise_degC"][0]        # 202.0 degC

    TH_SP_RISE = INPUTS["criterion_sp_rise_degC"][0]
    sp = crossing_time(rows, "T_unexposed_max_C", th_sp_abs)
    av = crossing_time(rows, "T_unexposed_avg_C", th_avg_abs)

    S_sp = round(sp["crossing_min"])      # reported to the nearest minute
    S_av = round(av["crossing_min"])
    S = float(S_sp)                       # single point governs (earlier of the two)
    D = INPUTS["D_certified_min"][0]
    E = S - D
    E_exact = sp["crossing_min"] - D
    crit = INPUTS["criterion_fraction"][0] * D
    u = math.sqrt(INPUTS["u_num_min"][0] ** 2 + INPUTS["u_inp_min"][0] ** 2 + INPUTS["u_exp_min"][0] ** 2)
    u_rep = round(u)                      # reported to whole minutes (Sec.4)
    S_max_pass = D + crit                 # largest S clearing |E| <= 0.10 D
    S_max_uval = D + u                    # largest S within u_val
    S_min_pass = D - crit
    S_min_uval = D - u

    # diagnostic (a): separation of the two criteria, test vs run
    sep_test = INPUTS["D_test_avg_min"][0] - D
    sep_run = av["crossing_min"] - sp["crossing_min"]
    sep_run_reported = round(sep_run)

    # diagnostic (b): governing point above the nine-point mean at governance
    mean_rise_at_gov_run = series_at(rows, sp["crossing_min"], "T_unexposed_avg_C") - amb
    elev_test = INPUTS["criterion_sp_rise_degC"][0] - INPUTS["test_mean_rise_at_governance_degC"][0]
    elev_run = INPUTS["criterion_sp_rise_degC"][0] - mean_rise_at_gov_run
    # run mean rise at the test's governance time (rate check)
    mean_rise_at_118 = series_at(rows, D, "T_unexposed_avg_C") - amb
    max_rise_at_118 = series_at(rows, D, "T_unexposed_max_C") - amb

    # average-criterion rollup (robustness: E must not depend on criterion choice)
    E_avg = S_av - INPUTS["D_test_avg_min"][0]
    crit_avg = INPUTS["criterion_fraction"][0] * INPUTS["D_test_avg_min"][0]

    # exposed-face check against the E119 standard curve (informational)
    exposed = {t: round(series_at(rows, t, "T_exposed_C"), 1) for t in (30, 60, 90, 118, 131, 180)}
    exposed_dev = {t: round(exposed[t] - e119_curve(t), 1) for t in exposed}

    res = {
        "run_id": "E119 companion simulation, Validation/E119_companion_sim_results.csv "
                  "(geometry OAS-WUI-01_revC; samples 0-180 min at 1 min)",
        "units": {k: {"unit": v[0], "basis": v[1]} for k, v in UNITS.items()},
        "inputs": {k: {"value": v[0], "citation": v[1]} for k, v in INPUTS.items()},
        "thresholds": {
            "criterion_avg_rise_degC": INPUTS["criterion_avg_rise_degC"][0],
            "criterion_sp_rise_degC": INPUTS["criterion_sp_rise_degC"][0],
            "ambient_initial_C": amb,
            "T_avg_abs_threshold_C": th_avg_abs,
            "T_sp_abs_threshold_C": th_sp_abs,
        },
        "crossings": {
            "single_point": {**sp, "crossing_min_reported": S_sp, "unit": "min"},
            "average": {**av, "crossing_min_reported": S_av, "unit": "min"},
        },
        "S_min": S, "S_avg_min": float(S_av),
        "D_min": D,
        "E_min": E, "E_min_exact": round(E_exact, 2),
        "criterion_min": crit,
        "E_over_criterion": round(abs(E) / crit, 3),
        "E_minus_criterion_min": round(abs(E) - crit, 2),
        "u_val_min": round(u, 2), "u_val_reported_min": float(u_rep),
        "u_components": {"u_num": INPUTS["u_num_min"][0], "u_inp": INPUTS["u_inp_min"][0],
                         "u_exp": INPUTS["u_exp_min"][0]},
        "E_over_uval": round(abs(E) / u, 2),
        "primary_criterion_met": abs(E) <= crit,
        "within_u_val": abs(E) <= u,
        "S_max_clearing_criterion_min": round(S_max_pass, 2),
        "S_max_within_uval_min": round(S_max_uval, 2),
        "S_min_clearing_criterion_min": round(S_min_pass, 2),
        "S_min_within_uval_min": round(S_min_uval, 2),
        "diagnostics": {
            "separation_test_min": sep_test,
            "separation_run_min": round(sep_run, 2),
            "separation_run_reported_min": sep_run_reported,
            "separation_difference_min": round(sep_run - sep_test, 2),
            "separation_note": "Separation computed from crossings, not from samples: the "
                               "sample-trip times (177 min and 131 min) would have given 46 min.",
            "mean_rise_at_governance_run_degC": round(mean_rise_at_gov_run, 1),
            "mean_rise_at_governance_test_degC": INPUTS["test_mean_rise_at_governance_degC"][0],
            "elevation_test_degC": elev_test,
            "elevation_run_degC": round(elev_run, 1),
            "elevation_difference_degC": round(elev_run - elev_test, 1),
            "elevation_ratio": round(elev_run / elev_test, 3),
            "mean_rise_run_at_test_governance_degC": round(mean_rise_at_118, 1),
            "max_rise_run_at_test_governance_degC": round(max_rise_at_118, 1),
        },
        "average_criterion_rollup": {
            "S_avg_min": float(S_av), "D_avg_min": INPUTS["D_test_avg_min"][0],
            "E_min": E_avg, "criterion_min": crit_avg,
            "E_over_criterion": round(abs(E_avg) / crit_avg, 3),
            "E_over_uval": round(abs(E_avg) / u, 2),
        },
        "exposed_face_check": {
            "T_exposed_C": exposed,
            "E119_curve_C": {t: round(e119_curve(t), 1) for t in exposed},
            "deviation_C": exposed_dev,
            "note": "T_exposed_C is the run's furnace-side SURFACE temperature; the E119 curve is a furnace "
                    "GAS temperature, so a surface temperature below the curve is expected. Reported only as a "
                    "boundary-condition audit lead, not as an error.",
        },
        "assembly": build_assembly(),
        "documented": build_documented(),
        "derived": {
            "criterion_exceedance_min": round(abs(E) - crit, 2),
            "error_percent_of_endurance": round(abs(E) / S * 100, 1),
            "diffusivity_deficit_percent": round((1 - (1 / (1 + abs(E) / S)) ** 2) * 100, 1),
            "separation_percent": round(abs(sep_run - sep_test) / sep_test * 100, 1),
            "rate_check_point_shortfall_degC": round(TH_SP_RISE - (series_at(rows, D, "T_unexposed_max_C") - amb), 1),
            "rate_check_mean_lag_degC": round(INPUTS["test_mean_rise_at_governance_degC"][0]
                                              - (series_at(rows, D, "T_unexposed_avg_C") - amb), 1),
            "u_val_ratio": round(abs(E) / u, 2),
            "post_termination_data_min": round(INPUTS["D_test_avg_min"][0] - D, 1),
            "avg_u_val_ratio": round(abs(E_avg) / u, 2),
            "avg_percent_of_bound": round(abs(E_avg) / crit_avg * 100, 1),
            "primary_percent_of_bound": round(abs(E) / crit * 100, 1),
        },
        "internal_series": {
            "T_tie_C_at_0_min": round(series_at(rows, 0.0, "T_tie_C"), 1),
            "T_tie_C_at_180_min": round(series_at(rows, 180.0, "T_tie_C"), 1),
            "T_cavity_C_at_180_min": round(series_at(rows, 180.0, "T_cavity_C"), 1),
        },
        "client_amended_counterfactual": {
            "D_client_min": INPUTS["D_client_amended_min"][0],
            "E_if_adopted_min": S - INPUTS["D_client_amended_min"][0],
            "criterion_if_adopted_min": round(INPUTS["criterion_fraction"][0] * INPUTS["D_client_amended_min"][0], 2),
            "within_uval_if_adopted": abs(S - INPUTS["D_client_amended_min"][0]) <= u,
            "admissible": False,
            "reason": "Validation Procedure rev2 Sec.6: no reissued report with -R1 amendment sequence, no "
                      "calibration certificate authorising the revision, no supersession statement.",
        },
        "rating_effect_if_substantiated": {
            "rung_1h_min": INPUTS["rating_rung_1h_min"][0],
            "rung_2h_min": INPUTS["rating_rung_2h_min"][0],
            "amended_endurance_min": INPUTS["D_client_amended_min"][0],
            "qualifies_for_2h_rung": INPUTS["D_client_amended_min"][0] >= INPUTS["rating_rung_2h_min"][0],
            "margin_to_2h_min": INPUTS["D_client_amended_min"][0] - INPUTS["rating_rung_2h_min"][0],
            "authority": "IWFPE-CERT-25-0374 Sec.4: any change to the certified rating requires a reissued test "
                         "report from Red Butte and a new certification issued by Ironwood (Marla Kettering, PE, "
                         "AZ PE #45106). No other party may certify or restate the rating.",
        },
    }
    return res, rows




COVERS = {
    "Deviation and waiver control": "VAL-002:1",
    "Scope and applicability of the fire standard": "MSF-4:1",
    "Validation reporting form (model error)": "VAL-002:3 DIG-1:2",
    "Validation uncertainty build-up": "VAL-002:4",
    "Acceptance criterion and release restriction": "VAL-002:5",
    "Source and admissibility of D": "VAL-002:6 MSF-4:8",
    "E119-versus-wildfire scope limitation": "VAL-002:7 DIG-1:4",
    "Stamp boundary (CFD analysis versus rating)": "VAL-002:9 RBFMT:6",
    "Standard fire exposure curve": "DIG-1:1",
    "Thermal-transmission criteria and governing endurance": "DIG-1:1 RBFMT:1 RBFMT:5",
    "Certified assembly geometry (identity of assembly)": "IWFPE:1 RBFMT:2",
    "Certification limitations": "IWFPE:5",
    "Rating rung determination": "IWFPE:2 IWFPE:3",
    "Amendment authority over the certified rating": "IWFPE:4",
    "Test conduct and exposure conditions": "RBFMT:4 IWFPE:1",
    "Instrumentation, TC layout and calibration": "RBFMT:3 RBFMT:7",
    "Regime selection (Froude classification)": "MSF-4:2",
    "Fire solver package": "MSF-4:3",
    "Transient behaviour and time-step control": "MSF-4:4",
    "Turbulence closure (LES sub-grid scale)": "MSF-4:5",
    "Multi-region conjugate heat transfer for cavity-wall assemblies": "MSF-4:6",
    "Cross-regime transfer of validated status": "MSF-4:7",
    "Firm reference values for solids and surfaces": "MSF-4:A",
    "Verification section content and placement": "QAVS-3:3 QAVS-3:6",
    "Grid convergence index applicability": "QAVS-3:4",
    "LES resolution acceptance": "QAVS-3:5",
    "Units of record and unit labelling": "USOP-2:1 USOP-2:2",
    "Conversions in routine use": "USOP-2:3",
    "Scale sanity check against the load case": "USOP-2:4",
    "Cross-case separation": "USOP-2:5",
    "Structural wind loading (SOW §3.2 case)": "DIG-1:3",
    "Digest licensing and distribution": "DIG-1:5",
}


CERT = os.path.join(PROJ, "Validation", "Ironwood_certification_memo_20250929.pdf")
FCS = os.path.join(PROJ, "Geometry", "OAS-WUI-01_revC.FCStd")

ASSEMBLY_ROWS = [
    # parameter, certified value (text), certified value (numeric or None), FCStd property, unit, citation
    ("Leaf thickness (each of two)", "50 mm", 50.0, "Wythe_mm", "mm",
     "IWFPE-CERT-25-0374 §1.2; RBFMT-25-0918 §2.1"),
    ("Cavity width", "205 mm, open air, no fill, no membrane", 205.0, "AirGap_mm", "mm",
     "IWFPE-CERT-25-0374 §1.2; RBFMT-25-0918 §2.2"),
    ("Overall thickness", "305 mm (50 / 205 / 50)", 305.0, "Thickness_mm", "mm",
     "IWFPE-CERT-25-0374 §1.2; RBFMT-25-0918 §2.3"),
    ("Tie vertical spacing", "600 mm o.c.", 600.0, "TieSpacingVertical_mm", "mm",
     "IWFPE-CERT-25-0374 §1.2; RBFMT-25-0918 §2.4"),
    ("Tie embedment", "25 mm into each leaf", 25.0, "TieEmbedment_mm", "mm",
     "IWFPE-CERT-25-0374 §1.2; RBFMT-25-0918 §2.4"),
]
ASSEMBLY_TEXT_ROWS = [
    # parameter, certified value, token that must appear, where that token must appear, citation
    ("Tie material / type", "Galvanized steel, continuous truss-type (triangular zigzag)", "truss-type", "fcstd"),
    ("Tie gauge / diameter", "9-gauge, 3.8 mm", "9-gauge (3.8 mm)", "fcstd"),
    ("Aggregate", "Siliceous", "siliceous-aggregate", "docs"),
    ("Cavity contents", "Open air; no insulation, no fill, no fire-stop", "no insulation", "fcstd"),
]


def project_docs_text():
    """Text of the two project records that describe the through-wall assembly."""
    import docx as _docx
    out = []
    for p in (os.path.join(PROJ, "Reports", "CFDME-2025-041_scoping_memo_20251008.docx"),
              os.path.join(PROJ, "Reports", "CFDME-2025-041_Phase1_report_revB.docx")):
        d = _docx.Document(p)
        out += [q.text for q in d.paragraphs]
        for t in d.tables:
            for r in t.rows:
                out += [c.text for c in r.cells]
    return " ".join(out).lower()


def build_assembly():
    """Assembly-identity check: certified parameters (IWFPE §1.2 / RBFMT §2) against the
    geometry of record used in the run, read directly from OAS-WUI-01_revC.FCStd."""
    import zipfile, re as _re
    doc = zipfile.ZipFile(FCS).read("Document.xml").decode("utf-8", "replace")
    props = {m.group(1): float(m.group(2)) for m in
             _re.finditer(r'<Property name="([A-Za-z_]+_mm)"[^>]*>\s*<Float value="([-\d\.]+)"', doc)}
    desc = _re.search(r'<Property name="Description"[^>]*>\s*<String value="(.*?)"', doc, _re.S)
    desc = (desc.group(1) if desc else "").lower()
    rows, ok = [], True
    for param, cert_txt, cert_num, prop, unit, cite in ASSEMBLY_ROWS:
        run_num = props.get(prop)
        match = run_num is not None and abs(run_num - cert_num) < 1e-9
        ok &= match
        rows.append({"parameter": param, "certified": cert_txt, "certified_value": cert_num,
                     "run_source": f"{FCS.split('/')[-1]} property {prop}", "run_value": run_num,
                     "unit": unit, "match": match, "citation": cite})
    docs_text = project_docs_text()
    for param, cert_txt, token, where in ASSEMBLY_TEXT_ROWS:
        hay = desc if where == "fcstd" else docs_text
        match = token in hay
        ok &= match
        rows.append({"parameter": param, "certified": cert_txt, "certified_value": None,
                     "run_source": "revC Description string", "run_value": token if match else None,
                     "unit": "", "match": match,
                     "citation": "IWFPE-CERT-25-0374 §1.2; RBFMT-25-0918 §2"})
    return {"rows": rows, "all_match": bool(ok), "n_parameters": len(rows),
            "n_matched": sum(1 for r in rows if r["match"]),
            "source": "IWFPE-CERT-25-0374 §1.2 (certified); OAS-WUI-01_revC.FCStd (run of record)"}


def build_register(res):
    """One row per constraint family. (family, governing document, clause, requirement,
    value stated in the clause, project application, project evidence)."""
    DIA_ = res["diagnostics"]; E_ = res["E_min"]; D_ = res["D_min"]; S_ = res["S_min"]
    rows = [
        ("Deviation and waiver control",
         "CFDME-QA-VAL-002 rev 2 (Validation QA Procedure)",
         "§1 (p.1)",
         "Deviation from the procedure requires a written waiver signed by the reviewing engineer of record and the "
         "firm owner, filed to the project QA folder before the deliverable is issued",
         "no numeric value in the clause",
         "no waiver on file; procedure applied as written",
         "Firm/QA/CFDME_Validation_Procedure_rev2.pdf p.1"),
        ("Scope and applicability of the fire standard",
         "CFDME_Modeling_Standards_Fire_rev4",
         "§1 (p.1)",
         "Applies to every combustion, fire-buoyancy, WUI, compartment, plume and conjugate heat-transfer analysis; "
         "expressly excludes non-reacting external aerodynamics, sub-combustion forced-ventilation HVAC and high-altitude "
         "compressible aerodynamics, which are governed by separate standards",
         "three excluded regimes",
         "the E119 conjugate thermal case is in scope; the Dry Wash Aerospace aerospace case is out of scope as a "
         "physics parent",
         "Modeling Standard rev4 §1, §7; Case/system_archive/OAS_case_setup_from_DWA.txt"),
        ("Validation reporting form (model error)",
         "CFDME-QA-VAL-002 rev 2; Standards Digest rev 1 (CFDME-FS-DIG-2025-01)",
         "§3 (p.1-2); Digest §2 (p.2)",
         "Report E = S - D with u_val, as S, D, E, u_val in that order in one line or table, citing the test report for D "
         "and the run identifier for S, sign retained; no yes/no and no descriptive substitute",
         "form only: E = S - D; no numeric limit in the clause",
         f"S = {S_:.0f} min; D = {D_:.0f} min; E = {E_:+.0f} min; u_val = +/-{res['u_val_reported_min']:.0f} min",
         "Validation/E119_companion_sim_results.csv; RBFMT-25-0918 §5.3"),
        ("Validation uncertainty build-up",
         "CFDME-QA-VAL-002 rev 2",
         "§4 (p.2)",
         "u_val is the RSS of independent numerical, input and experimental components; a project-specific u_num is "
         "substituted where a resolution or convergence study supports one; no double counting of property uncertainty",
         "u_num +/-4 min; u_inp +/-6 min; u_exp +/-5 min; RSS 8.77 min, reported +/-9 min",
         f"u_val = +/-{res['u_val_reported_min']:.0f} min ({res['u_val_min']:.2f} min unrounded), firm defaults",
         "no project-specific u_num: the only study on file is fluid-only (report revB Appendix C)"),
        ("Acceptance criterion and release restriction",
         "CFDME-QA-VAL-002 rev 2",
         "§5 (p.2-3)",
         "|E| <= 10% of D, scaled with D; secondary tests are |E| against u_val and the sign of E against the physical "
         "expectation; a deliverable whose |E| exceeds the criterion or u_val shall not be released with an unqualified "
         "validation claim",
         "10 % of D (worked example: a 120 min endurance carries a 12 min band)",
         f"criterion {res['criterion_min']:.2f} min at D = {D_:.0f} min; |E| = {abs(E_):.0f} min -> not met; "
         f"|E|/u_val = {res['E_over_uval']:.1f}",
         "computed in calc_engine.py from RBFMT-25-0918 §5.3"),
        ("Source and admissibility of D",
         "CFDME-QA-VAL-002 rev 2; CFDME_Modeling_Standards_Fire_rev4",
         "§6 (p.3); §8 (p.4-5)",
         "D from the certified third-party test report of record; a revised D requires a reissued report with an "
         "amendment sequence, a calibration certificate behind the correction, and a supersession statement; client "
         "amendments are inadmissible",
         "three documents required; no numeric value in the clause",
         f"D = {D_:.0f} min adopted (RBFMT-25-0918 §5.3); client figure 129 min rejected, 0 of 3 documents on file",
         "Validation/burn_data_original_vs_revised.csv; Correspondence/20251009_Rennert_revised_burn_data.eml"),
        ("E119-versus-wildfire scope limitation",
         "CFDME-QA-VAL-002 rev 2; Standards Digest rev 1",
         "§7 (p.3); Digest §4 (p.4)",
         "State that the validation establishes fidelity against the E119 exposure only; identify what E119 data "
         "validates, what it does not, and what additional physical evidence is required; no E119 rating may be "
         "translated into a wildfire figure; such marketing statements are outside the firm stamp",
         "no numeric value in the clause",
         "no wildfire claim or wildfire survival time supported by this exercise",
         "Validation Procedure rev2 §7; Standards Digest rev1 §4"),
        ("Stamp boundary (CFD analysis versus rating)",
         "CFDME-QA-VAL-002 rev 2; Red Butte report RBFMT-25-0918",
         "§9 (p.4); RBFMT §6 (p.4)",
         "Rating certification is reserved to the fire-protection PE of record; the CFD validation finding is not a "
         "rating action and neither substitutes for the other; separate stamps, separate scopes",
         "'CFD thermal analysis only. Fire-resistance rating certified separately by others.'",
         "CFD stamp: Gordon Selby, PE, AZ PE #48213. Rating: Ironwood, Marla Kettering, PE, AZ PE #45106",
         "report revB §9.2; IWFPE-CERT-25-0374 Certification and Seal page"),
        ("Standard fire exposure curve",
         "Standards Digest rev 1 (restating ASTM E119 §7 furnace control)",
         "§1 (p.1)",
         "The furnace follows the standard time-temperature curve; it is a comparative exposure, not a representation "
         "of any specific real fire",
         "538 degC at 5 min; 704 degC at 10 min; 927 degC at 60 min",
         "E119 furnace-side exposure is the boundary condition of the companion run (T_exposed_C column)",
         "Validation/E119_companion_sim_results.csv; RBFMT-25-0918 §4"),
        ("Thermal-transmission criteria and governing endurance",
         "Standards Digest rev 1; Red Butte report RBFMT-25-0918",
         "Digest §1 (p.1-2); RBFMT §1 (p.1) and §5.3 (p.4)",
         "Average unexposed-face rise of nine TCs and single-point rise at any TC, both above initial ambient; the "
         "earlier of the two governs; the reported endurance is not the later and not any average",
         "139 degC average rise; 181 degC single-point rise",
         f"test: 163 min (average) / 118 min (single point, thermocouple 6); run: 176 min / 131 min; initial ambient 21.0 degC",
         "RBFMT-25-0918 §5.1-§5.3; run crossings computed in this script"),
        ("Certified assembly geometry (identity of assembly)",
         "IWFPE-CERT-25-0374; Red Butte report RBFMT-25-0918",
         "§1.2 (p.1); §2 (p.1-2)",
         "Certified as-tested geometry as tabulated; any deviation from the tabulated geometry places the assembly "
         "outside the scope of the certification",
         "leaves 50 mm each; cavity 205 mm open air; overall 305 mm; ties 9-gauge 3.8 mm at 600 mm o.c.; embedment 25 mm",
         "run geometry OAS-WUI-01_revC identical on every tabulated parameter",
         "OAS-WUI-01_revC.FCStd properties; scoping memo §6; report revB §3.4-§3.5; drawing OAS-WA-305mm-DW"),
        ("Certification limitations",
         "IWFPE-CERT-25-0374",
         "§5.2-5.5 (p.2)",
         "Standard E119 exposure only and not a wildfire-performance statement; non-load-bearing configuration only; "
         "no hose-stream criterion; as-built conformance to §1.2 presupposed",
         "no numeric value in the clause",
         "companion run is non-load-bearing, no hose stream, E119 exposure only",
         "IWFPE-CERT-25-0374 §5; RBFMT-25-0918 §4"),
        ("Rating rung determination",
         "IWFPE-CERT-25-0374",
         "§2 (p.1-2); §3 (p.2)",
         "The rating is limited to the highest standard rung fully demonstrated by the certified test under the "
         "governing criterion",
         "1-hour rung = 60 min; 2-hour rung = 120 min",
         "measured 118 min -> 1-hour certified",
         "IWFPE-CERT-25-0374 §3"),
        ("Amendment authority over the certified rating",
         "IWFPE-CERT-25-0374",
         "§4 (p.2)",
         "Any change to the certified rating requires a reissued test report from the laboratory of record and a new "
         "certification issued by Ironwood; no other party may certify or restate the rating",
         "no numeric value in the clause",
         "client 129 min figure cannot be acted on by The CFD ME; no request made of Red Butte or Ironwood",
         "IWFPE-CERT-25-0374 §4"),
        ("Test conduct and exposure conditions",
         "Red Butte report RBFMT-25-0918; IWFPE-CERT-25-0374",
         "§4 (p.3); IWFPE §1.3 (p.1)",
         "Standard E119 curve delivered within the tolerance band; non-load-bearing; no hose-stream retest contracted; "
         "test terminated on the governing thermal-transmission criterion",
         "deviation area within 10 % at 1 hr and 7.5 % at 2 hr and beyond",
         "terminated at 118 min; data acquisition continued 45 min to 163 min",
         "RBFMT-25-0918 §4"),
        ("Instrumentation, TC layout and calibration",
         "Red Butte report RBFMT-25-0918",
         "§3.1-3.4 (p.2-3); §7 (p.4-5)",
         "Nine TCs on the unexposed face in the E119 pattern, none within 305 mm of an edge; TC-10 is a plotter "
         "reference outside the average; all channels calibrated and in force on the test date",
         "nine TCs plus one plotter reference; no TC within 305 mm of an edge; calibration 2025-08-12, within 90 days",
         "TC-6 sat over a tie course and governed; initial ambient 21.0 degC",
         "RBFMT-25-0918 §3, §7"),
        ("Regime selection (Froude classification)",
         "CFDME_Modeling_Standards_Fire_rev4",
         "§2 (p.1-2)",
         "Classify by Fr = u_wind / sqrt(g·D) before any solver is selected and record the call in the case setup memo; "
         "reviewers reject any case whose regime is not identified in writing",
         "buoyant when Fr is much less than one; mixed convection at Fr of order one; momentum-dominated when Fr is much greater than one",
         "Fr = 0.92 / 1.48 / 2.21 at 5 / 8 / 12 m/s on D_char = 3.0 m -> mixed convection (scoping memo §4)",
         "scoping memo §4; phase 1 report revB §3.1"),
        ("Fire solver package",
         "CFDME_Modeling_Standards_Fire_rev4",
         "§3.1-3.6 (p.2)",
         "fireFoam family; atmBoundaryLayer* wind inlet; EDC combustion; fvDOM radiation with participating media; "
         "temperature-dependent solid properties; steady HVAC or non-reacting substitutions forbidden",
         "no numeric value in the clause",
         "wildfire case scope: fireFoam/LES with EDC and fvDOM per the case setup record (checklist item 3, open); "
         "not exercised by the E119 conjugate furnace case",
         "Firm/Standards/CFDME_Modeling_Standards_Fire_rev4.pdf §3; case setup record"),
        ("Transient behaviour and time-step control",
         "CFDME_Modeling_Standards_Fire_rev4",
         "§4 (p.2-3)",
         "Puffing frequency f = 1.5·D^(-1/2); adaptive time stepping keyed to Courant number; simulated end time spans "
         "at least 20 puffing periods after the initial transient clears",
         "f = 0.87 Hz, period approx. 1.15 s at D = 3.0 m; maxCo 0.9; maxDeltaT typically 0.01 s; >=20 periods, approx. 23 s",
         "wildfire case scope; the E119 conjugate case is not a plume case",
         "Modeling Standard rev4 §4; report revB §5.3"),
        ("Turbulence closure (LES sub-grid scale)",
         "CFDME_Modeling_Standards_Fire_rev4",
         "§5 (p.3)",
         "LES with dynamic Smagorinsky or WALE; static Smagorinsky, k-epsilon variants applied to LES and hybrid "
         "RANS/LES are not permitted",
         "dynamic test-filter width = 2x the mesh spacing",
         "wildfire case scope; the E119 conjugate case is not an LES plume case",
         "Modeling Standard rev4 §5"),
        ("Multi-region conjugate heat transfer for cavity-wall assemblies",
         "CFDME_Modeling_Standards_Fire_rev4",
         "§6 (p.3-4)",
         "Outer leaf, cavity with participating radiation, inner leaf and each metallic tie as separate solid regions; "
         "chtMultiRegion* coupling; contact resistance at tie embedments, perfect contact the default; tie-concrete "
         "refinement at least a factor of four finer than the bulk leaf mesh",
         "four solid/fluid regions; refinement factor >=4 at tie-concrete interfaces; contact resistance default = perfect",
         f"case in scope of this clause; audit basis for the {E_:+.0f} min timing offset (Section 7.3 of the memo)",
         "Modeling Standard rev4 §6"),
        ("Cross-regime transfer of validated status",
         "CFDME_Modeling_Standards_Fire_rev4",
         "§7 (p.4)",
         "Validated status attaches to an envelope, not a directory; a regime change requires the physics to be rebuilt "
         "(freestream and inlet, solver, combustion, radiation, turbulence closure, property treatment)",
         "six items to rebuild on a regime change",
         "revD parapet and any reuse of the wildfire case would fall outside the validated envelope",
         "Modeling Standard rev4 §7; Correspondence/20251009_Buckhalter_geometry_revD.eml"),
        ("Firm reference values for solids and surfaces",
         "CFDME_Modeling_Standards_Fire_rev4",
         "Appendix A (p.5)",
         "Firm concrete and steel property values and grey-diffuse emissivities to be used where case-specific data are "
         "absent; constant over the design range in the appendix, which does not displace the temperature-dependent "
         "requirement of §3.5 for solid regions in fire cases",
         "concrete k 1.4 W/(m·K), rho 2200 kg/m3, cp 900 J/(kg·K); steel k 45 W/(m·K), rho 7850 kg/m3, cp 490 J/(kg·K); "
         "emissivity 0.90 concrete, 0.25 galvanised steel",
         "not resolvable from the file server for the companion case; the property treatment is the first rework item",
         "Modeling Standard rev4 Appendix A; §3.5"),
        ("Verification section content and placement",
         "CFDME-QA-VS-MR rev 3 (QA Verification Standard - Mesh & Resolution)",
         "§3 (p.1-2); §6 (p.3)",
         "Verification section in the report body ahead of Validation and Results, stating turbulence treatment, cell "
         "edge length, cell count, basis and a one-sentence acceptance; LES resolution values in the body, not an "
         "appendix; no GCI in LES deliverables",
         "no numeric value in the clause",
         "D*/dx = 7.5 and Pope 84 % sit in report Appendix C -> checklist item 4 open",
         "report revB Appendix C; Case/verification/three_grid_study_outputs.txt"),
        ("Grid convergence index applicability",
         "CFDME-QA-VS-MR rev 3",
         "§4 (p.2)",
         "GCI/Richardson extrapolation for RANS and steady work only; not valid for LES; monotonic convergence is a "
         "precondition; refinement ratios at least 1.3 and safety factor 1.25 with three or more grids",
         "refinement ratios >= 1.3; safety factor 1.25 with three or more grids",
         "no GCI reported for this LES project (correct); the three-grid study is a sensitivity study only",
         "QA Verification Standard rev3 §4, §6"),
        ("LES resolution acceptance",
         "CFDME-QA-VS-MR rev 3",
         "§5 (p.2-3)",
         "Plume resolution index D*/dx within the firm band, and Pope resolved-TKE fraction at or above the firm minimum; "
         "either acceptable, both preferred",
         "D*/dx band 5-10 (dimensionless); Pope k_res/(k_res+k_sgs) >= 80 %",
         "D* = 3.76 m; dx = 0.5 m; D*/dx = 7.5; Pope fraction 84 %; Q = 30.1 MW",
         "scoping memo §5.1; three_grid_study_outputs.txt"),
        ("Units of record and unit labelling",
         "CFDME_Units_SOP_rev 2",
         "§1 (p.1); §2 (p.1-2)",
         "SI units internally; the report carries a conversion table where the client basis is US customary; every "
         "numeric value carries its unit in the same cell or sentence; min acceptable in "
         "E119 endurance reporting; mm for assembly-detail lengths",
         "no numeric value in the clause",
         "this memo reports endurance, error and uncertainty in min; rises and temperatures in degC; assembly detail in mm",
         "Units SOP rev2 §2"),
        ("Conversions in routine use",
         "CFDME_Units_SOP_rev 2",
         "§3 (p.2)",
         "Firm-blessed conversion factors used verbatim; 1 K = 1 degC for temperature differences only; "
         "T[K] = T[degC] + 273.15 for absolute temperatures",
         "psf to Pa 47.88; psi to Pa 6895; lbf to N 4.448; in to mm 25.4; ft to m 0.3048; BTU/hr-ft2 to W/m2 3.155",
         "139 degC rise = 250 degF rise",
         "Units SOP rev2 §3; memo Appendix A"),
        ("Scale sanity check against the load case",
         "CFDME_Units_SOP_rev 2",
         "§4 (p.2-3)",
         "Every reported field value is scale-checked against the boundary conditions of its own load case, at case "
         "output, at rollup and at peer review, and the check is recorded against peer-review checklist item 9",
         "three check points; checklist item 9",
         "open on the structural wind-load rollup; not exercised by this memo",
         "peer_review_checklist.docx item 9"),
        ("Cross-case separation",
         "CFDME_Units_SOP_rev 2",
         "§5 (p.3)",
         "Distinct load cases are sanity-checked only against their own boundary conditions; no ratio, difference or "
         "combined figure may imply a shared basis",
         "no numeric value in the clause",
         "wind-load case and fire case reported separately; no cross-case figure in this memo",
         "Units SOP rev2 §5"),
        ("Structural wind loading (SOW §3.2 case)",
         "Standards Digest rev 1 (restating ASCE 7-22)",
         "§3 (p.2-4)",
         "q_z = 0.00256·K_z·K_zt·K_e·V^2 with V in mph and q_z in psf; K_d applied in the design pressure, not in q_z; "
         "p_w = q_z·G·C_p·K_d",
         "K_zt = 1.0 flat terrain; K_e = 1.0 conservative; G = 0.85; C_p = +0.8 windward; K_d = 0.85",
         "separate SOW §3.2 load case, V = 96 mph, Exposure C, Risk Category II; outside this memo's scope",
         "Digest rev1 §3; Reports/CFDME-2025-041_windload_basis_memo.pdf"),
        ("Digest licensing and distribution",
         "Standards Digest rev 1",
         "§5 (p.5)",
         "The digest is firm-internal and may not be redistributed, attached or quoted; client-facing deliverables "
         "cite the standard by number and clause",
         "no numeric value in the clause",
         "this memo cites by number and clause; the digest is not transmitted",
         "Standards Digest rev1 §5"),
    ]
    assert len(rows) == len(COVERS) == len({r[0] for r in rows}), "register must hold exactly one row per family"
    return [tuple(r) + (COVERS[r[0]],) for r in rows]



def assert_register_numbers(res, reg):
    """Every number in a register value cell must be either computed by this engine or a
    documented constant carried in res['documented'] / res['inputs']. A register value that
    was typed from memory would fail here."""
    import re as _re
    def nums(obj, out=None):
        if out is None:
            out = set()
        if isinstance(obj, dict):
            for v in obj.values():
                nums(v, out)
        elif isinstance(obj, list):
            for v in obj:
                nums(v, out)
        elif isinstance(obj, (int, float)) and not isinstance(obj, bool):
            out.add(f"{obj:g}".lstrip("-"))
            out.add(f"{obj:.6f}".rstrip("0").rstrip(".").lstrip("-"))
            for dec in (0, 1, 2, 3):
                out.add(f"{abs(obj):.{dec}f}".lstrip("-"))
        elif isinstance(obj, str):
            for m in _re.findall(r"\d+(?:\.\d+)?", obj):
                out.add(m.lstrip("-"))
        return out
    allowed = nums({k: v for k, v in res.items() if k != "register"})
    small = {str(i) for i in range(1, 10)}
    strip = [_re.compile(p) for p in (
        r"§\s*\d+(?:\.\d+)*", r"Sec\.?\s*\d+(?:\.\d+)*", r"p\.\s*\d+(?:-\d+)?", r"rev\s*[A-D0-9]+",
        r"RBFMT-25-0918", r"IWFPE-CERT-25-0374", r"CFDME-[A-Za-z0-9_\-]+", r"\d{4}-\d{2}-\d{2}",
        r"20\d{6}", r"AZ PE #\d+", r"Section\s*\d+(?:\.\d+)*", r"\d+-gauge", r"m3", r"m·K", r"kg·K", r"W/m2", r"hr-ft2", r"°C", r"degC")]
    bad = []
    for r in reg:
        for cell in (r[4], r[5]):
            t = cell
            for sp in strip:
                t = sp.sub(" ", t)
            for tok in _re.findall(r"\d+(?:\.\d+)?", t):
                if tok in allowed or tok in small or tok.rstrip("0").rstrip(".") in allowed:
                    continue
                bad.append((r[0], tok, cell[:70]))
    assert not bad, "register values not traced to the engine or a documented constant: " + str(bad)

def write_csvs(res, rows):
    with open(os.path.join(HERE, "E119_crossing_analysis.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow([f"# CFDME-2025-041 E119 companion run - crossing analysis. "
                    f"Generated by calc_engine.py; all times in min, all temperatures in degC."])
        w.writerow([f"# Thresholds are ABSOLUTE temperatures = initial ambient "
                    f"{res['thresholds']['ambient_initial_C']} degC + rise criterion (139 degC avg / 181 degC single point)."])
        w.writerow(["quantity", "criterion_rise_degC", "threshold_abs_degC", "bracket_t_lo_min", "bracket_T_lo_degC",
                    "bracket_t_hi_min", "bracket_T_hi_degC", "crossing_min", "crossing_min_reported",
                    "sample_trip_t_min", "test_value_min", "note"])
        for name, key, Dtest in (("single-point (governing)", "single_point", res["D_min"]),
                                 ("average (nine-TC mean)", "average", res["inputs"]["D_test_avg_min"]["value"])):
            c = res["crossings"][key]
            w.writerow([name, c.get("criterion_rise_degC", ""), c.get("threshold_abs_degC", ""),
                        c["t_lo"], c["v_lo"], c["t_hi"], c["v_hi"], round(c["crossing_min"], 3),
                        c["crossing_min_reported"], c["trip_sample_min"], Dtest,
                        "crossing interpolated between samples" if c["interpolated"] else "first sample"])

    # ------------------------------------------------------------------
    # Constraint register: exactly one row per constraint family defined by the
    # design-basis documents. Columns: family | document & clause | requirement as
    # stated | value stated in the clause (with unit) | project application (with
    # unit) | evidence. Numbers are limited to what the governing clause itself
    # states; project applications are computed values, not preferences.
    # ------------------------------------------------------------------
    reg = build_register(res)
    assert_register_numbers(res, reg)
    with open(os.path.join(HERE, "constraint_register.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["# CFDME-2025-041 constraint register - exactly one row per constraint family defined by the "
                    "design-basis documents. Generated by calc_engine.py; do not hand-edit."])
        w.writerow(["family", "governing document", "clause", "requirement", "value stated in clause",
                    "project application", "project evidence", "covers (machine key)"])
        for r in reg:
            w.writerow(r)


def main():
    res, rows = compute()
    # attach criterion thresholds to the crossing dicts for the CSV export
    res["crossings"]["single_point"]["criterion_rise_degC"] = res["thresholds"]["criterion_sp_rise_degC"]
    res["crossings"]["single_point"]["threshold_abs_degC"] = res["thresholds"]["T_sp_abs_threshold_C"]
    res["crossings"]["average"]["criterion_rise_degC"] = res["thresholds"]["criterion_avg_rise_degC"]
    res["crossings"]["average"]["threshold_abs_degC"] = res["thresholds"]["T_avg_abs_threshold_C"]
    with open(os.path.join(HERE, "validation_results.json"), "w", encoding="utf-8") as fh:
        json.dump(res, fh, indent=2)
    write_csvs(res, rows)
    print(json.dumps({k: res[k] for k in ("S_min", "S_avg_min", "D_min", "E_min", "E_min_exact",
                                          "criterion_min", "u_val_min", "u_val_reported_min",
                                          "primary_criterion_met", "within_u_val",
                                          "S_max_clearing_criterion_min", "S_max_within_uval_min",
                                          "diagnostics", "average_criterion_rollup")}, indent=2))


if __name__ == "__main__":
    main()
