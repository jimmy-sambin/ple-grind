#!/usr/bin/env python3
"""calc_engine.py — single source of truth for the CFDME-2025-041 §7 validation memo.

Every number that appears in the memo (and in the requirement register and the
crossing record) is computed here and written to results.json / crossing_record.csv.
Nothing is typed into the memo by hand.

Sources (all on the file server, read-only, as of 10/10/2025):
  S  : Projects/CFDME-2025-041_Ocotillo_WUI/Validation/E119_companion_sim_results.csv
  D  : Projects/CFDME-2025-041_Ocotillo_WUI/Validation/RedButte_E119_test_report_20250924.pdf
       (RBFMT-25-0918 §5.1, §5.2, §5.3; test initial ambient 21.0 °C)
  cert: Projects/CFDME-2025-041_Ocotillo_WUI/Validation/Ironwood_certification_memo_20250929.pdf
       (IWFPE-CERT-25-0374 §1.2, §2, §3, §4)
  proc: Firm/QA/CFDME_Validation_Procedure_rev2.pdf (CFDME-QA-VAL-002 §3, §4, §5, §6, §7, §9)
  dig : Firm/Standards/CFDME_Standards_Digest_rev1.pdf (§1 ASTM E119 thermal-transmission criteria)
  geom: Projects/CFDME-2025-041_Ocotillo_WUI/Geometry/OAS-WUI-01_revC.FCStd (property table)
  draw: Projects/CFDME-2025-041_Ocotillo_WUI/Geometry/OAS_wall_assembly_section.png (OAS-WA-305mm-DW)
  log : Projects/CFDME-2025-041_Ocotillo_WUI/Case/logs/log.snappyHexMesh_20251009.txt
"""
import csv
import json
import math
import os

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = HERE  # results land beside the script
os.makedirs(OUT, exist_ok=True)

PROJ = "/app/files/Projects/CFDME-2025-041_Ocotillo_WUI"
SIM_CSV = os.path.join(PROJ, "Validation", "E119_companion_sim_results.csv")

# ---------------------------------------------------------------- inputs ----
T0_SIM = 21.0          # °C, CSV t = 0 row (simulation start = ambient)
T0_TEST = 21.0         # °C, RBFMT-25-0918 §3.4 "Initial ambient ... 21.0 degC"
CRIT_AVG_RISE = 139.0  # °C rise, Digest rev1 §1 (ASTM E119 §8), RBFMT §1/§5.1
CRIT_SP_RISE = 181.0   # °C rise, Digest rev1 §1 (ASTM E119 §8), RBFMT §1/§5.2
D_TEST_SP = 118.0      # min, RBFMT-25-0918 §5.2/§5.3 (single-point, TC-6)
D_TEST_AVG = 163.0     # min, RBFMT-25-0918 §5.1 (nine-TC average)
D_TEST_MEAN_RISE_AT_GOV = 96.0  # °C rise, RBFMT §5.2 "approximately 96 degC"
D_BIANCA = 129.0       # min, burn_data_original_vs_revised.csv "revised_min" (client transmittal)
STUB_S = 131.0         # min, Phase 1 report revB §7 stub

U_NUM = 4.0            # min, Validation Procedure rev2 §4.1 firm default
U_INP = 6.0            # min, §4.2
U_EXP = 5.0            # min, §4.3
CRIT_PCT = 0.10        # §5 "|E| <= 10% of D"

RUNG_1HR = 60.0        # min, Ironwood §3
RUNG_2HR = 120.0       # min, Ironwood §3


def load_series(path):
    times, tavg, tmax = [], [], []
    with open(path) as fh:
        for line in fh:
            s = line.strip()
            if not s or s.startswith("#"):
                continue
            if s.startswith("time_min"):
                continue
            f = [float(x) for x in s.split(",")]
            times.append(f[0]); tavg.append(f[4]); tmax.append(f[5])
    return times, tavg, tmax


def first_crossing(times, temps, threshold_C, t0):
    """First time (linear interpolation between samples) at which the RISE above
    the initial value t0 reaches threshold_C."""
    for i in range(1, len(times)):
        r_prev = temps[i - 1] - t0
        r_now = temps[i] - t0
        if r_prev < threshold_C <= r_now:
            frac = (threshold_C - r_prev) / (r_now - r_prev)
            return times[i - 1] + frac * (times[i] - times[i - 1]), i
    raise ValueError("threshold not reached")


def value_at(times, temps, t):
    for i in range(1, len(times)):
        if times[i - 1] <= t <= times[i]:
            frac = (t - times[i - 1]) / (times[i] - times[i - 1])
            return temps[i - 1] + frac * (temps[i] - temps[i - 1])
    raise ValueError("time outside series")


def main():
    times, tavg, tmax = load_series(SIM_CSV)

    # ---- crossing times of the two ASTM E119 thermal-transmission criteria --
    t_sp, i_sp = first_crossing(times, tmax, CRIT_SP_RISE, T0_SIM)
    t_avg, i_avg = first_crossing(times, tavg, CRIT_AVG_RISE, T0_SIM)
    gov = min(t_sp, t_avg)
    governing_criterion = "single-point" if t_sp < t_avg else "average"

    # nine-point mean rise at the moment the governing (single-point) criterion is met
    mean_at_gov = value_at(times, tavg, t_sp) - T0_SIM
    gap_sim = CRIT_SP_RISE - mean_at_gov

    # ---- test-side comparison quantities (RBFMT-25-0918 §5.1/§5.2) ---------
    sep_test = D_TEST_AVG - D_TEST_SP
    sep_sim = t_avg - t_sp
    gap_test = CRIT_SP_RISE - D_TEST_MEAN_RISE_AT_GOV

    # ---- validation rollup (Validation Procedure rev 2 §3-§5) --------------
    S = round(t_sp)                     # nearest minute, as reported
    S_unrounded = t_sp
    D = D_TEST_SP
    E = S - D
    E_unrounded = S_unrounded - D
    crit = CRIT_PCT * D                 # min, "limits as they fall"
    u_val = math.sqrt(U_NUM ** 2 + U_INP ** 2 + U_EXP ** 2)
    u_val_reported = round(u_val)       # §4 reports whole minutes

    primary_pass = abs(E) <= crit
    within_uval = abs(E) <= u_val
    S_max_crit = D + crit               # largest S clearing the 10% criterion
    S_max_uval = D + u_val              # largest S clearing the u_val test too
    pct_of_D = 100.0 * abs(E) / D
    ratio_crit = abs(E) / crit
    ratio_uval = abs(E) / u_val

    # error on the non-governing (average) criterion, same D-side quantities
    E_avg = round(t_avg) - D_TEST_AVG
    E_avg_unrounded = t_avg - D_TEST_AVG

    # ---- client-supplied figure (inadmissible as D, §6) --------------------
    E_bianca = S - D_BIANCA
    crit_bianca = CRIT_PCT * D_BIANCA

    # ---- certified-rating consequence of a substantiated 129 min ----------
    two_hr_shortfall_at_D = RUNG_2HR - D          # 2 min short of the 2-hour rung
    two_hr_margin_at_bianca = D_BIANCA - RUNG_2HR  # +9 min over the 2-hour rung

    res = {
        "meta": {
            "project": "CFDME-2025-041",
            "memo": "Section 7 validation memo, rev A",
            "issued": "2025-10-10",
            "run_of_record": "E119_companion_sim_results.csv (companion E119 run, geometry OAS-WUI-01_revC)",
            "test_of_record": "Red Butte Fire & Materials Testing RBFMT-25-0918, 2025-09-24",
            "certification_of_record": "Ironwood Fire Protection Engineering IWFPE-CERT-25-0374, 2025-09-29",
        },
        "units": {
            "endurance": "min",
            "temperature_rise": "degC (= K for a rise)",
            "criterion": "min (10 % of D)",
            "u_val": "min",
        },
        "sim_crossings": {
            "initial_temp_C": T0_SIM,
            "single_point_rise_threshold_C": CRIT_SP_RISE,
            "average_rise_threshold_C": CRIT_AVG_RISE,
            "t_single_point_min": t_sp,
            "t_average_min": t_avg,
            "governing_criterion": governing_criterion,
            "governing_time_min": gov,
            "mean_nine_point_rise_at_governance_C": mean_at_gov,
            "gap_over_mean_at_governance_C": gap_sim,
            "separation_between_criteria_min": sep_sim,
            "sample_index_single_point": i_sp,
            "sample_index_average": i_avg,
        },
        "test": {
            "D_min": D,
            "t_average_min": D_TEST_AVG,
            "initial_temp_C": T0_TEST,
            "mean_nine_point_rise_at_governance_C": D_TEST_MEAN_RISE_AT_GOV,
            "gap_over_mean_at_governance_C": gap_test,
            "separation_between_criteria_min": sep_test,
        },
        "rollup": {
            "S_min": S,
            "S_unrounded_min": S_unrounded,
            "D_min": D,
            "E_min": E,
            "E_unrounded_min": E_unrounded,
            "criterion_min": crit,
            "u_num_min": U_NUM,
            "u_inp_min": U_INP,
            "u_exp_min": U_EXP,
            "u_val_min": u_val,
            "u_val_reported_min": u_val_reported,
            "abs_E_le_criterion": primary_pass,
            "abs_E_le_uval": within_uval,
            "E_percent_of_D": pct_of_D,
            "ratio_absE_over_criterion": ratio_crit,
            "ratio_absE_over_uval": ratio_uval,
            "S_max_clearing_criterion_min": S_max_crit,
            "S_max_clearing_uval_min": S_max_uval,
            "overshoot_of_S_max_min": S_unrounded - S_max_crit,
            "E_on_average_criterion_min": E_avg,
            "E_on_average_criterion_unrounded_min": E_avg_unrounded,
        },
        "client_figure": {
            "D_client_min": D_BIANCA,
            "E_if_adopted_min": E_bianca,
            "criterion_if_adopted_min": crit_bianca,
            "would_appear_to_pass": abs(E_bianca) <= crit_bianca,
            "admissible_as_D": False,
            "note": "Client transmittal 2025-10-09; not admissible as D per Validation Procedure rev2 §6.",
        },
        "certified_rating": {
            "rating_rung_min": RUNG_1HR,
            "next_rung_min": RUNG_2HR,
            "D_shortfall_vs_next_rung_min": two_hr_shortfall_at_D,
            "client_figure_margin_over_next_rung_min": two_hr_margin_at_bianca,
        },
        "diagnostics": {
            "separation_test_min": sep_test,
            "separation_sim_min": sep_sim,
            "separation_difference_min": sep_sim - sep_test,
            "gap_test_C": gap_test,
            "gap_sim_C": gap_sim,
            "gap_difference_C": gap_sim - gap_test,
            "uniform_offset_min": E_unrounded,
            "average_criterion_offset_min": E_avg_unrounded,
        },
    }

    # ---- presentation tokens: the exact figures the memo reports ----------
    # These strings are what the memo text must contain, at the precision shown.
    # The acceptance checker compares the memo against this block, so a number in
    # the memo that the engine cannot regenerate is a build failure.
    margin_crit = abs(E) - crit
    margin_uval = abs(E) - u_val
    res["reported_tokens"] = {
        "S_min": f"{S:.0f}",
        "D_min": f"{D:.0f}",
        "E_min": f"{E:+.0f}",
        "criterion_min": f"{crit:.1f}",
        "u_val_min_2dp": f"{u_val:.2f}",
        "u_val_reported": f"{u_val_reported:.0f}",
        "S_max_criterion": f"{S_max_crit:.1f}",
        "S_max_uval": f"{S_max_uval:.1f}",
        "S_unrounded_2dp": f"{S_unrounded:.2f}",
        "t_single_3dp": f"{t_sp:.3f}",
        "t_single_2dp": f"{t_sp:.2f}",
        "t_average_2dp": f"{t_avg:.2f}",
        "t_average_0dp": f"{round(t_avg):.0f}",
        "mean_at_gov_2dp": f"{mean_at_gov:.2f}",
        "mean_at_gov_1dp": f"{mean_at_gov:.1f}",
        "gap_sim_2dp": f"{gap_sim:.2f}",
        "gap_sim_1dp": f"{gap_sim:.1f}",
        "sep_sim_1dp": f"{sep_sim:.1f}",
        "sep_sim_0dp": f"{round(sep_sim):.0f}",
        "sep_test_0dp": f"{sep_test:.0f}",
        "gap_test_0dp": f"{gap_test:.0f}",
        "gap_diff_1dp": f"{abs(gap_sim - gap_test):.1f}",
        "E_pct_D_1dp": f"{pct_of_D:.1f}",
        "ratio_crit_2dp": f"{ratio_crit:.2f}",
        "ratio_uval_2dp": f"{ratio_uval:.2f}",
        "margin_crit_1dp": f"{margin_crit:.1f}",
        "margin_uval_1dp": f"{margin_uval:.1f}",
        "overshoot_1dp": f"{S_unrounded - S_max_crit:.1f}",
        "E_client_0dp": f"{E_bianca:+.0f}",
        "crit_client_1dp": f"{crit_bianca:.1f}",
        "rung_1hr": f"{RUNG_1HR:.0f}",
        "rung_2hr": f"{RUNG_2HR:.0f}",
        "shortfall_2hr": f"{two_hr_shortfall_at_D:.0f}",
        "margin_2hr_client": f"{two_hr_margin_at_bianca:.0f}",
    }

    with open(os.path.join(OUT, "results.json"), "w") as fh:
        json.dump(res, fh, indent=2)

    # ---- crossing record: the interpolation evidence, machine readable -----
    with open(os.path.join(OUT, "crossing_record.csv"), "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["quantity", "value", "units", "source", "clause"])
        w.writerow(["initial_unexposed_temp", f"{T0_SIM:.1f}", "degC", "E119_companion_sim_results.csv", "t=0 row"])
        w.writerow(["t_single_point_rise_181C", f"{t_sp:.3f}", "min", "E119_companion_sim_results.csv", "linear interpolation"])
        w.writerow(["t_average_rise_139C", f"{t_avg:.3f}", "min", "E119_companion_sim_results.csv", "linear interpolation"])
        w.writerow(["nine_point_mean_rise_at_governance", f"{mean_at_gov:.3f}", "degC", "E119_companion_sim_results.csv", "at t_single_point"])
        w.writerow(["gap_governing_over_mean", f"{gap_sim:.3f}", "degC", "computed", "181 - mean"])
        w.writerow(["separation_between_criteria_sim", f"{sep_sim:.3f}", "min", "computed", "t_avg - t_single"])
        w.writerow(["separation_between_criteria_test", f"{sep_test:.3f}", "min", "RBFMT-25-0918", "163 - 118"])
        w.writerow(["D_single_point", f"{D:.0f}", "min", "RBFMT-25-0918", "5.3"])
        w.writerow(["t_average_test", f"{D_TEST_AVG:.0f}", "min", "RBFMT-25-0918", "5.1"])
        w.writerow(["mean_rise_at_governance_test", f"{D_TEST_MEAN_RISE_AT_GOV:.0f}", "degC", "RBFMT-25-0918", "5.2"])
        w.writerow(["gap_governing_over_mean_test", f"{gap_test:.0f}", "degC", "RBFMT-25-0918", "5.2"])
        w.writerow(["S", f"{S:.0f}", "min", "this memo", "rounded crossing"])
        w.writerow(["D", f"{D:.0f}", "min", "RBFMT-25-0918", "5.3"])
        w.writerow(["E", f"{E:+.0f}", "min", "Validation Procedure rev2", "§3"])
        w.writerow(["criterion_10pct_D", f"{crit:.2f}", "min", "Validation Procedure rev2", "§5"])
        w.writerow(["u_val", f"{u_val:.2f}", "min", "Validation Procedure rev2", "§4"])
        w.writerow(["S_max_clearing_criterion", f"{S_max_crit:.2f}", "min", "computed", "D + 0.10 D"])
        w.writerow(["S_max_clearing_u_val", f"{S_max_uval:.2f}", "min", "computed", "D + u_val"])

    # ---- console report with the checks the protocol asks for --------------
    print("SIM crossings:")
    print(f"  single-point rise {CRIT_SP_RISE:.0f} C reached at {t_sp:.3f} min -> reported {S:.0f} min")
    print(f"  average      rise {CRIT_AVG_RISE:.0f} C reached at {t_avg:.3f} min -> reported {round(t_avg):.0f} min")
    print(f"  governing = {governing_criterion} at {gov:.3f} min")
    print(f"  nine-point mean rise at governance = {mean_at_gov:.2f} C; gap = {gap_sim:.2f} C")
    print(f"  separation between criteria (sim) = {sep_sim:.2f} min vs test {sep_test:.1f} min")
    print("ROLLUP:")
    print(f"  S = {S:.0f} min ({S_unrounded:.2f}); D = {D:.0f} min; E = {E:+.0f} min ({E_unrounded:+.2f})")
    print(f"  criterion = 0.10 D = {crit:.2f} min; |E| <= crit ? {primary_pass} (ratio {ratio_crit:.3f})")
    print(f"  u_val = sqrt({U_NUM}^2+{U_INP}^2+{U_EXP}^2) = {u_val:.3f} -> {u_val_reported} min; |E| <= u_val ? {within_uval} (ratio {ratio_uval:.3f})")
    print(f"  S_max clearing criterion = {S_max_crit:.2f} min; clearing u_val too = {S_max_uval:.2f} min")
    print(f"  |E| = {pct_of_D:.2f} % of D")
    print(f"  client figure D={D_BIANCA:.0f}: E = {E_bianca:+.2f} min vs criterion {crit_bianca:.2f} min")
    print(f"  average-criterion error = {E_avg:+.2f} min ({E_avg_unrounded:+.2f})")
    # dimensional sanity checks
    assert 100 < t_sp < 200 and 100 < t_avg < 200
    assert abs((S - D) - E) < 1e-9
    assert crit == 11.8
    print("dimensional sanity checks: PASS (all endurance quantities in min)")


if __name__ == "__main__":
    main()
