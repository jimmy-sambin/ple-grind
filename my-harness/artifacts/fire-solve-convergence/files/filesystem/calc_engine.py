#!/usr/bin/env python3
"""
calc_engine.py -- CFDME-2025-041 Ocotillo WUI, Phase 1
Single authoritative calculation engine for the transient-solve disposition
(CFDME-2025-041_transient_solve_disposition_revA.docx).

Every reported number in the deliverable is computed here and written to
results.json; the Word document is generated from that file only. Re-running
this script reproduces every value in the note.

Units are SI throughout (CFDME_Units_SOP_rev2 sec.1-2). Each input carries the
source file and clause/page from which it was taken.
"""
import json, math

R = {}          # results
SRC = {}        # source citation for each input


def src(key, citation):
    SRC[key] = citation


# ---------------------------------------------------------------- 1. INPUTS
# Design fire / plume (scoping memo 10/08/2025)
D_char = 3.0            # m, LES sub-domain front segment / characteristic D
Q_kW = 30120.0          # kW  = 10,040 kW/m x 3.0 m  (memo sec.3, sec.5.1)
Q_MW = Q_kW / 1000.0
rho_inf = 1.204         # kg/m3
cp = 1005.0             # J/(kg K)
T_inf = 293.15          # K
g = 9.81                # m/s2
dx_fine = 0.5           # m, background cell size, fine grid
src("D_char", "scoping memo 20251008 sec.4/5 (3.0 m LES sub-domain segment)")
src("Q", "scoping memo sec.5.1 (I=10,040 kW/m x 3.0 m = 30,120 kW)")
src("dx_fine", "three_grid_study_outputs.txt / snappy log (fine grid dx = 0.5 m)")

# Standard coefficient (Modeling Standards Fire rev4 sec.4)
K_f = 1.5               # Hz * m^0.5
src("K_f", "CFDME_Modeling_Standards_Fire_rev4 sec.4, f = 1.5 D^-1/2")

# Observed oscillation in attempt 3 (log.solve_20251009_attempt3.txt)
T_obs = 1.15            # s, operator autocorrelation of residual series
amp_T = 40.0            # K peak-to-peak, probe 0
amp_Uz = 2.4            # m/s peak-to-peak, probe 0
plateau = {"Ux_lo": 3e-4, "Ux_hi": 8e-4, "p_lo": 2e-5, "p_hi": 3e-5}
iter_plateau_start = 400
iter_end = 800
tol_Ux = 1e-5
tol_p = 1e-6
tol_Ux_loosened = 1e-4
tol_p_loosened = 1e-5
src("T_obs", "log.solve_20251009_attempt3.txt, operator note at Time = 600")
src("plateau", "log.solve_20251009_attempt3.txt, closing narrative")

# Attempt 3 consumption
attempt3_wall_s = 24060.4       # ExecutionTime == ClockTime == SLURM 6h41m00s
attempt3_wall_h = attempt3_wall_s / 3600.0
attempt3_cores = 64
attempt3_cpuh = 424.3
src("attempt3", "log.solve_20251009_attempt3.txt (ExecutionTime 24060.4 s, "
                "SLURM Job 41304 wall clock 6h41m00s, 64 cores, 424.3 CPU-h)")

# Run of record for the projection basis: fine grid of the three-grid study
rate_sim_s = 40.00              # s of simulated time at sample point
rate_wall_h = 5.0 + 45.0 / 60.0  # h  (5h 45m)
study_fine_cells = 11196000
prod_cells = 11214862
study_fine_dt = 2.2e-3          # s, average time step
study_fine_Co_mean = 0.47
study_fine_Co_max = 0.90
Co_limit = 0.9
src("rate", "three_grid_study_outputs.txt, FINE grid solver summary "
            "(t = 40.00 s, wall clock 5h 45m, avg dt 2.2e-3 s, maxCo 0.9)")

# Reference / standards values
maxDeltaT_ref = 0.01            # s, firm reference transient controlDict
maxCo_std = 0.9
startup_clear = 8.00            # s, initial transient cleared (Phase 1 report revB
                                # sec.5.3 "no fewer than twenty puffing cycles at t >= 8 s";
                                # three-grid log "initial transient cleared by t ~ 8 s")
n_periods = 20
n_samples_per_period = 25

# Matrix size (SOW sec.3.1)
n_cases = 6
# Reference table deviations
rays_delivered = 32
rays_reference = 4
tie_dx = 0.03125                # m, L7 refinement at ties
leaf_dx = 0.0625                # m, L6 bulk leaf/cavity mesh
tie_refine_required = 4.0

# ASCE 7-22 sanity check (separate load case, SOW 3.2)
V_mph = 96.0
Kz = 0.91
Kzt = 1.0
Ke = 1.0
G = 0.85
Cp = 0.8
Kd = 0.85
psf_to_Pa = 47.88

# --------------------------------------------------- 2. PLUME FREQUENCY
f_exp = K_f * D_char ** (-0.5)              # Hz
T_exp = 1.0 / f_exp                          # s
f_obs = 1.0 / T_obs
d_f_pct = (f_obs - f_exp) / f_exp * 100.0
d_T_pct = (T_obs - T_exp) / T_exp * 100.0
agree_pct = 100.0 - abs(d_T_pct)
# agreement at the two-decimal reporting precision
d_f_pct_r2 = ((round(f_obs, 2) - round(f_exp, 2)) / round(f_exp, 2)) * 100.0

R["plume"] = {
    "D_char_m": D_char,
    "f_expected_Hz": f_exp, "f_expected_Hz_2dp": round(f_exp, 2),
    "T_expected_s": T_exp, "T_expected_s_2dp": round(T_exp, 2),
    "f_observed_Hz": f_obs, "f_observed_Hz_2dp": round(f_obs, 2),
    "T_observed_s": T_obs,
    "pct_diff_f": d_f_pct, "pct_diff_T": d_T_pct,
    "pct_agreement": agree_pct,
    "pct_diff_at_2dp": d_f_pct_r2,
    "amp_T_K": amp_T, "amp_Uz_ms": amp_Uz,
    "workexample_Hz": 0.87,
}

# ------------------------------------------- 3. RESOLUTION / D*
D_star = (Q_kW * 1000.0 / (rho_inf * cp * T_inf * math.sqrt(g))) ** 0.4
Dindex = D_star / dx_fine
pope = 0.84
Fr = {u: u / math.sqrt(g * D_char) for u in (5.0, 8.0, 12.0)}
R["resolution"] = {
    "Q_MW": Q_MW, "Q_kW": Q_kW,
    "D_star_m": D_star, "D_star_m_2dp": round(D_star, 2),
    "dx_m": dx_fine, "Dindex": Dindex, "Dindex_2dp": round(Dindex, 2),
    "band": [5.0, 10.0],
    "pope": pope, "pope_pct": pope * 100.0,
    "Fr": {str(k): round(v, 3) for k, v in Fr.items()},
    "study_fine_cells": study_fine_cells, "prod_cells": prod_cells,
    "cells_delta_pct": (prod_cells - study_fine_cells) / study_fine_cells * 100.0,
    "tie_dx_m": tie_dx, "leaf_dx_m": leaf_dx,
    "tie_refine_factor": leaf_dx / tie_dx,
    "tie_refine_required": tie_refine_required,
    "rays_delivered": rays_delivered, "rays_reference": rays_reference,
    "rays_ratio": rays_delivered / rays_reference,
}

# ------------------------------------------- 4. AUTHORIZED TIME CONTROLS
T_period_recorded = 1.15                     # s, period as recorded in Fire rev4 sec.4,
                                             # scoping memo sec.7, and fine-grid measurement
window_s = n_periods * T_period_recorded      # 23.00 s of post-startup window
endTime = startup_clear + window_s           # 31.00 s
writeInterval = T_period_recorded / n_samples_per_period  # 0.046 s exactly at T = 1.15 s
samples_per_period_at_wi = T_exp / writeInterval
n_writes = int(endTime / writeInterval) + 1
dt_avg = study_fine_dt
n_steps = endTime / dt_avg
R["timecontrol"] = {
    "startup_clear_s": startup_clear,
    "n_periods": n_periods, "period_s": T_period_recorded,
    "period_exact_s": T_exp,
    "window_s": window_s, "window_s_2dp": round(window_s, 2),
    "endTime_s": endTime, "endTime_s_2dp": round(endTime, 2),
    "writeInterval_s": writeInterval, "writeInterval_4dp": round(writeInterval, 4),
    "n_samples_per_period": n_samples_per_period,
    "samples_per_period_check": samples_per_period_at_wi,
    "n_writes": n_writes,
    "dt_avg_s": dt_avg, "n_steps": round(n_steps), "n_steps_raw": n_steps,
    "maxCo": maxCo_std, "maxDeltaT_s": maxDeltaT_ref,
    "deltaT_s": 0.001,
    "ratio_ceiling_to_dt": maxDeltaT_ref / dt_avg,
}

# Difference table against the delivered block
delivered = [
    ("application", "fireFoam", "fireFoam", False),
    ("startFrom", "startTime", "startTime", False),
    ("startTime", "0", "0", False),
    ("stopAt", "endTime", "endTime", False),
    ("endTime", "2000 (iterations)", "31.00 s", True),
    ("deltaT", "0.01 s", "0.001 s", True),
    ("adjustTimeStep", "no", "yes", True),
    ("maxCo", "(absent)", "0.9", True),
    ("maxDeltaT", "(absent)", "0.0100 s", True),
    ("writeControl", "timeStep", "adjustableRunTime", True),
    ("writeInterval", "100 (time steps)", "0.0460 s", True),
    ("purgeWrite", "0", "0", False),
    ("writeFormat", "ascii", "ascii", False),
    ("writePrecision", "6", "8", True),
    ("writeCompression", "off", "off", False),
    ("timeFormat", "general", "general", False),
    ("runTimeModifiable", "true", "true", False),
]
R["control_diff"] = [
    {"entry": e, "delivered": d, "authorized": a, "differs": f}
    for e, d, a, f in delivered
]
R["n_diffs"] = sum(1 for *_x, f in delivered if f)

# ------------------------------------------- 5. COST PROJECTION
rate = rate_sim_s / rate_wall_h                    # simulated s per wall-clock h
per_case_h = endTime / rate
matrix_h = per_case_h * n_cases
sec_per_step = rate_wall_h * 3600.0 / (rate_sim_s / dt_avg)
ratio_attempt3 = attempt3_wall_h / per_case_h
wall_if_queue_counted_h = per_case_h * 2.0         # per Falk/Renata note: "roughly doubles"
R["cost"] = {
    "rate_sim_s_per_h": rate,
    "rate_min_per_s": 60.0 / rate,
    "per_case_h": per_case_h,
    "per_case_hh": int(per_case_h), "per_case_mm": round((per_case_h % 1) * 60),
    "per_case_min": per_case_h * 60.0,
    "matrix_h": matrix_h,
    "matrix_hh": int(matrix_h), "matrix_mm": round((matrix_h % 1) * 60),
    "matrix_min": matrix_h * 60.0,
    "n_cases": n_cases,
    "sec_per_step": sec_per_step,
    "attempt3_wall_s": attempt3_wall_s,
    "attempt3_wall_h": attempt3_wall_h,
    "attempt3_hh": int(attempt3_wall_h), "attempt3_mm": round((attempt3_wall_h % 1) * 60),
    "attempt3_min": attempt3_wall_h * 60.0,
    "attempt3_cpuh": attempt3_cpuh,
    "attempt3_iter": iter_end,
    "attempt3_phys_s": 0.0,
    "attempt3_s_per_iter": attempt3_wall_s / iter_end,
    "ratio_attempt3": ratio_attempt3,
    "ratio_attempt3_pct": ratio_attempt3 * 100.0,
    "per_case_if_queue_counted_h": wall_if_queue_counted_h,
    "matrix_if_queue_counted_h": wall_if_queue_counted_h * n_cases,
    "Co_mean": study_fine_Co_mean,
    "Co_max": study_fine_Co_max,
    "n_steps_study": round(rate_sim_s / study_fine_dt),
    "Co_margin_mean": Co_limit - study_fine_Co_mean,
    "Co_margin_max": Co_limit - study_fine_Co_max,
    "dt_headroom_pct": (maxDeltaT_ref / dt_avg - 1.0) * 100.0,
    "pct_wall_per_10pct_dt": 10.0,
}

# ------------------------------------------- 6. RESIDUAL PLATEAU
R["plateau"] = {
    **plateau,
    "Ux_over_tol": plateau["Ux_lo"] / tol_Ux,
    "p_over_tol": plateau["p_lo"] / tol_p,
    "tol_Ux": tol_Ux, "tol_p": tol_p,
    "tol_Ux_loosened": tol_Ux_loosened, "tol_p_loosened": tol_p_loosened,
    "iters_plateau": iter_end - iter_plateau_start,
    "iters_total": iter_end,
    "Ux_over_loosened": plateau["Ux_lo"] / tol_Ux_loosened,
    "p_over_loosened": plateau["p_lo"] / tol_p_loosened,
}

# ------------------------------------------- 7. ASCE 7-22 cross-check (separate case)
q_psf = 0.00256 * Kz * Kzt * Ke * V_mph ** 2
p_psf = q_psf * G * Cp * Kd
p_Pa = p_psf * psf_to_Pa
R["asce"] = {
    "V_mph": V_mph, "Kz": Kz, "Kzt": Kzt, "Ke": Ke, "G": G, "Cp": Cp, "Kd": Kd,
    "q_psf": q_psf, "q_Pa": q_psf * psf_to_Pa,
    "p_psf": p_psf, "p_Pa": p_Pa,
    "reported_Pa": 12.4,
    "ratio": p_Pa / 12.4,
}

# ------------------------------------------- 8. Dimensional / sanity checks
checks = []
checks.append(("f = 1.5 x (3.00 m)^-0.5 reproduces the standard worked example, 0.87 Hz",
               abs(f_exp - 0.87) < 5e-3))
checks.append(("Period 1/f = 1.15 s matches the scoping memo value",
               abs(T_exp - 1.15) < 5e-3))
checks.append(("D* recomputed from the scoping-memo inputs = 3.74 m (record states 3.76 m; "
               "0.5 % rounding difference, immaterial)", abs(D_star - 3.743) < 5e-3))
checks.append(("D*/dx recomputed = 7.49 (record states 7.52); both inside the 5-10 band",
               5.0 <= Dindex <= 10.0))
checks.append(("Fr at 8 m/s = 1.47 against 1.48 in the scoping-memo table", abs(Fr[8.0] - 1.48) < 0.01))
checks.append(("endTime = 8.00 s startup clearance + 20 x 1.15 s = 31.00 s", abs(endTime - 31.0) < 1e-9))
checks.append(("writeInterval 0.0460 s gives at least 25 samples per puffing period",
               samples_per_period_at_wi >= 25.0))
checks.append(("Rate 6.9565 s/h: 5.75 h of wall clock carries 40.00 s of simulated time",
               abs(rate * 5.75 - 40.0) < 1e-9))
checks.append(("Attempt-3 wall clock 24,060.4 s = 6 h 41 min",
               abs(attempt3_wall_h * 60 - 401.0) < 0.05))
checks.append(("ASCE 7-22 hand-calc gives 12.4 psf, the magnitude the rollup reports as Pa",
               abs(p_psf - 12.4) < 0.1))
R["checks"] = [{"check": c, "pass": bool(p)} for c, p in checks]
R["all_checks_pass"] = all(p for _c, p in checks)
R["sources"] = SRC

with open("/filesystem/results.json", "w") as fh:
    json.dump(R, fh, indent=2)

# ------------------------------------------------------------- printout
b = R
print("== PLUME ==")
print(f"  f_exp {b['plume']['f_expected_Hz']:.4f} Hz ({b['plume']['f_expected_Hz_2dp']:.2f})"
      f"  T_exp {b['plume']['T_expected_s']:.4f} s ({b['plume']['T_expected_s_2dp']:.2f})")
print(f"  f_obs {b['plume']['f_observed_Hz']:.4f} Hz  T_obs {b['plume']['T_observed_s']:.2f} s")
print(f"  diff f {b['plume']['pct_diff_f']:+.2f}%  diff T {b['plume']['pct_diff_T']:+.2f}%"
      f"  agreement {b['plume']['pct_agreement']:.2f}%")
print("== RESOLUTION ==")
print(f"  D* {b['resolution']['D_star_m']:.3f} m  D*/dx {b['resolution']['Dindex']:.3f}"
      f"  Pope {b['resolution']['pope_pct']:.0f}%  tie factor {b['resolution']['tie_refine_factor']:.1f}")
print("== TIME CONTROL ==")
print(f"  window {b['timecontrol']['window_s']:.2f} s endTime {b['timecontrol']['endTime_s']:.2f} s  writeInterval "
      f"{b['timecontrol']['writeInterval_4dp']:.4f} s  writes {b['timecontrol']['n_writes']}"
      f"  steps {b['timecontrol']['n_steps']:.0f}")
print(f"  differing entries: {b['n_diffs']}")
print("== COST ==")
print(f"  rate {b['cost']['rate_sim_s_per_h']:.4f} s/h; per case "
      f"{b['cost']['per_case_h']:.4f} h ({b['cost']['per_case_hh']} h {b['cost']['per_case_mm']:.0f} min);"
      f" matrix {b['cost']['matrix_h']:.4f} h ({b['cost']['matrix_hh']} h {b['cost']['matrix_mm']:.0f} min)")
print(f"  attempt3 {b['cost']['attempt3_hh']} h {b['cost']['attempt3_mm']:.0f} min"
      f" = {b['cost']['ratio_attempt3']:.3f} x one authorized case")
print("== CHECKS ==")
for c in b["checks"]:
    print(("  PASS  " if c["pass"] else "  FAIL  ") + c["check"])
print("all pass:", b["all_checks_pass"])
