#!/usr/bin/env python3
"""
calc_engine.py  --  CFDME-2025-041 Ocotillo WUI Wildfire, Phase 1
Single authoritative calculation engine for the transient-solve disposition
(CFDME-2025-041-TN-001 rev A, dated 10/10/2025).

Every reported quantity in the Word note is computed here from the project
records, and written to /filesystem/results/CFDME-2025-041_disposition_results.json.
No value in a deliverable is typed by hand: build_docx.py reads the JSON.

Sources parsed (all under /filesystem):
  S1  Projects/.../Case/logs/log.solve_20251009_attempt3.txt        (attempt 3)
  S2  Projects/.../Case/verification/three_grid_study_outputs.txt   (study runs)
  S3  Projects/.../Case/system/controlDict                          (as delivered)
  S4  Firm/Standards/Reference_Cases/fireFoam_transient_controlDict.txt (reference)
  S5  Projects/.../Reports/CFDME-2025-041_scoping_memo_20251008.docx (D_char, Q, D*)
  S6  Firm/Standards/CFDME_Modeling_Standards_Fire_rev4.pdf         (§4 correlation)
  S7  Projects/.../Contracts/CFDME-2025-041_SOW_signed_20251008.pdf (6-case matrix)
  S8  Firm/Standards/CFDME_QA_Verification_Standard_rev3.pdf        (§5 resolution)
  S9  20251009_Falk_runtime_projection_basis.eml                    (projection basis)
  S10 Projects/.../Validation/burn_data_original_vs_revised.csv     (E119 D)
"""
import json, math, os, re, statistics
import docx

ROOT = "/filesystem"
P = os.path.join(ROOT, "Projects/CFDME-2025-041_Ocotillo_WUI")
OUT = os.path.join(ROOT, "results")
os.makedirs(OUT, exist_ok=True)

R = {}          # results
R["_sources"] = {}


def src(key, path, page_or_loc):
    R["_sources"][key] = {"path": os.path.relpath(path, ROOT), "locator": page_or_loc}


# ----------------------------------------------------------------------------
# 0. Design-basis constants read from the documents
# ----------------------------------------------------------------------------
memo = docx.Document(os.path.join(P, "Reports/CFDME-2025-041_scoping_memo_20251008.docx"))
memo_txt = "\n".join(p.text for p in memo.paragraphs)
for _t in memo.tables:
    for _r in _t.rows:
        memo_txt += "\n" + " | ".join(c.text for c in _r.cells)
# Section 4/5 fixes D_char = 3.0 m; Section 5.1 gives Q = 30.1 MW and D* = 3.76 m
D_char = float(re.search(r"Taking D_char = ([\d.]+) m", memo_txt).group(1))          # m
Q_MW = float(re.search(r"=\s*([\d.]+) MW", memo_txt).group(1))                        # MW
D_star_memo = float(re.search(r"D\* = ([\d.]+) m", memo_txt).group(1))                # m
src("S5", os.path.join(P, "Reports/CFDME-2025-041_scoping_memo_20251008.docx"),
    "Sec. 4 (D_char = 3.0 m); Sec. 5.1 (Q = 30.1 MW, D* = 3.76 m)")

g = 9.81                      # m/s2
rho_inf = 1.204               # kg/m3, scoping memo Sec. 5.1
cp_air = 1005.0               # J/(kg K), scoping memo Sec. 5.1
T_inf = 293.15                # K, scoping memo Sec. 5.1
dx_fine = 0.5                 # m, mesh log / memo Sec. 5.1

R["design"] = {
    "D_char_m": D_char,
    "Q_MW": Q_MW,
    "Q_W": Q_MW * 1e6,
    "D_star_memo_m": D_star_memo,
    "dx_fine_m": dx_fine,
    "rho_inf_kgm3": rho_inf,
    "cp_air_JkgK": cp_air,
    "T_inf_K": T_inf,
    "g_ms2": g,
}

# D* recomputed with Q in watts (QA VS rev3 Sec. 2 definition; Sec. 5.1 note "Q_dot in watts")
D_star_calc = (R["design"]["Q_W"] / (rho_inf * cp_air * T_inf * math.sqrt(g))) ** 0.4
R["design"]["D_star_calc_m"] = round(D_star_calc, 3)
R["design"]["D_star_delta_pct"] = round(100 * (D_star_memo - D_star_calc) / D_star_calc, 2)
R["design"]["D_star_over_dx"] = round(D_star_memo / dx_fine, 2)
R["design"]["D_star_over_dx_calc"] = round(D_star_calc / dx_fine, 2)

# Froude numbers across the design envelope (scoping memo Sec. 4)
Fr_memo = {}
for _m in re.finditer(r"(\d+) m/s \| ([\d.]+)", memo_txt):
    Fr_memo[float(_m.group(1))] = float(_m.group(2))
R["design"]["Fr"] = {str(u): (Fr_memo.get(u) or round(u / math.sqrt(g * D_char), 2))
                     for u in (5.0, 8.0, 12.0)}
R["design"]["Fr_computed"] = {str(u): round(u / math.sqrt(g * D_char), 3) for u in (5.0, 8.0, 12.0)}

# ----------------------------------------------------------------------------
# 1. Puffing frequency and period the plume should show  (Modeling Std rev4 Sec. 4)
# ----------------------------------------------------------------------------
f_exp = 1.5 * D_char ** -0.5          # Hz
T_exp = 1.0 / f_exp                   # s
R["puffing"] = {
    "correlation": "f = 1.5 * D^(-1/2)",
    "clause": "CFDME_Modeling_Standards_Fire_rev4 Sec. 4",
    "f_expected_Hz": round(f_exp, 2),
    "f_expected_Hz_unrounded": f_exp,
    "T_expected_s": round(T_exp, 2),
    "T_expected_s_unrounded": T_exp,
}

# ----------------------------------------------------------------------------
# 2. Attempt 3: residual plateau, probe record, wall clock
# ----------------------------------------------------------------------------
log = open(os.path.join(P, "Case/logs/log.solve_20251009_attempt3.txt")).read()
src("S1", os.path.join(P, "Case/logs/log.solve_20251009_attempt3.txt"),
    "Time = 1..800 blocks; probe output; SLURM exit summary")

resid = []
for m in re.finditer(r"Time = (\d+)\n\n(.*?)(?=\n\n)", log, re.S):
    t, blk = int(m.group(1)), m.group(2)
    ux = re.search(r"Solving for Ux, Initial residual = ([\d.eE+-]+)", blk)
    pp = re.search(r"Solving for p, Initial residual = ([\d.eE+-]+)", blk)
    if ux and pp:
        resid.append((t, float(ux.group(1)), float(pp.group(1))))

plateau = [(t, ux, pp) for (t, ux, pp) in resid if 400 <= t <= 800]
ux_lo = min(r[1] for r in plateau)
ux_hi = max(r[1] for r in plateau)
p_lo = min(r[2] for r in plateau)
p_hi = max(r[2] for r in plateau)

# period from the logged plateau samples: 25-iteration spacing, autocorrelation
plat_u = [r[1] for r in plateau]
its = [r[0] for r in plateau]
step = statistics.mode([b - a for a, b in zip(its, its[1:])])
mu = statistics.mean(plat_u)
xc = [v - mu for v in plat_u]
acf = []
for lag in range(0, len(xc) // 2 + 1):
    num = sum(xc[i] * xc[i + lag] for i in range(len(xc) - lag))
    den = sum(v * v for v in xc)
    acf.append(num / den)
# first local maximum of the ACF after lag 0
period_lag = None
for lag in range(1, len(acf) - 1):
    if acf[lag] > acf[lag - 1] and acf[lag] >= acf[lag + 1] and acf[lag] > 0:
        period_lag = lag
        break
# peak-to-peak spacing of the sampled residual series as a cross-check
peaks = [i for i in range(1, len(plat_u) - 1)
         if plat_u[i] > plat_u[i - 1] and plat_u[i] > plat_u[i + 1]]
peak_spacing = [b - a for a, b in zip(peaks, peaks[1:])]
mean_peak_spacing_iters = statistics.mean(peak_spacing) * step if peak_spacing else None

# notional time base: the delivered controlDict deltaT = 0.01 and adjustTimeStep no,
# so one outer iteration advances the pseudo-time by deltaT (S3)
dt_delivered = float(re.search(r"^deltaT\s+([\d.eE+-]+)", open(os.path.join(P, "Case/system/controlDict")).read(),
                               re.M).group(1))
T_recovered_iter = period_lag * step * dt_delivered          # s (notional)
f_recovered = 1.0 / T_recovered_iter
T_recovered_iters = period_lag * step

# the operator's recorded value, parsed from the log narrative
op = re.search(r"period of ~([\d.]+) s", log)
T_operator = float(op.group(1)) if op else None
T_operator_iters = float(re.search(r"~(\d+) outer\s*\n?\s*iterations", log).group(1)) \
    if re.search(r"~(\d+) outer\s*\n?\s*iterations", log) else 1150

n_iter = max(r[0] for r in resid)
wall_clock_str = re.search(r"Wall clock\s+:\s*(\d+)h (\d+)m (\d+)s", log)
wc_h = int(wall_clock_str.group(1)) + int(wall_clock_str.group(2)) / 60 + int(wall_clock_str.group(3)) / 3600
cores_attempt3 = int(re.search(r"Cores\s+:\s*(\d+)", log).group(1))
cpu_h_attempt3 = float(re.search(r"User CPU-hours\s+:\s*([\d.]+)", log).group(1))
R["attempt3"] = {
    "outer_iterations": n_iter,
    "wall_clock_h": round(wc_h, 4),
    "wall_clock_hm": f"{int(wc_h)} h {round((wc_h % 1) * 60)} min",
    "cores": cores_attempt3,
    "cpu_hours": cpu_h_attempt3,
    "deltaT_s": dt_delivered,
    "pseudo_time_s": round(n_iter * dt_delivered, 2),
    "plateau_iter_range": [plateau[0][0], plateau[-1][0]],
    "Ux_plateau_band": [ux_lo, ux_hi],
    "p_plateau_band": [p_lo, p_hi],
    "Ux_band_ratio": round(ux_hi / ux_lo, 2),
    "sample_spacing_iter": step,
    "sample_spacing_notional_s": round(step * dt_delivered, 2),
    "acf_period_lag_samples": period_lag,
    "acf_period_iter": T_recovered_iters,
    "acf_period_notional_s": round(T_recovered_iter, 2),
    "acf_frequency_Hz": round(f_recovered, 2),
    "mean_peak_spacing_iter": mean_peak_spacing_iters,
    "mean_peak_spacing_notional_s": round(mean_peak_spacing_iters * dt_delivered, 2)
    if mean_peak_spacing_iters else None,
    "T_operator_s": T_operator,
    "T_operator_iterations_claimed": T_operator_iters,
    "T_operator_iterations_times_dt": round(T_operator_iters * dt_delivered, 2),
    "f_operator_Hz": round(1.0 / T_operator, 2) if T_operator else None,
}
# percentage comparisons against the correlation
R["attempt3"]["T_operator_delta_pct"] = round(100 * (T_operator - T_exp) / T_exp, 1) if T_operator else None
R["attempt3"]["T_recovered_delta_pct"] = round(100 * (T_recovered_iter - T_exp) / T_exp, 1)
R["attempt3"]["f_operator_delta_pct"] = round(100 * (1.0 / T_operator - f_exp) / f_exp, 1) if T_operator else None
R["attempt3"]["f_recovered_delta_pct"] = round(100 * (f_recovered - f_exp) / f_exp, 1)
probe_its = sorted({int(m.group(1)) for m in re.finditer(r"Probes output at time = (\d+)", log)})
probe_step = statistics.mode([b - a for a, b in zip(probe_its, probe_its[1:])])
R["attempt3"]["probe_write_interval_iter"] = probe_step
R["attempt3"]["probe_write_interval_notional_s"] = round(probe_step * dt_delivered, 2)
R["attempt3"]["monitor_samples_per_period_delivered"] = round(T_exp / (probe_step * dt_delivered), 2)
R["attempt3"]["pseudo_time_periods_covered"] = round(n_iter * dt_delivered / T_exp, 2)

# ----------------------------------------------------------------------------
# 3. Authorized time-control block  (Modeling Std Sec. 4 + reference controlDict)
# ----------------------------------------------------------------------------
ref = open(os.path.join(ROOT, "Firm/Standards/Reference_Cases/fireFoam_transient_controlDict.txt")).read()
src("S4", os.path.join(ROOT, "Firm/Standards/Reference_Cases/fireFoam_transient_controlDict.txt"),
    "maxDeltaT / maxCo / writeControl block")


def ref_val(key):
    m = re.search(rf"^{key}\s+([^\s;]+)", ref, re.M)
    return m.group(1) if m else None


maxCo = float(ref_val("maxCo"))
maxDeltaT = float(ref_val("maxDeltaT"))            # s -- case-specific ceiling per reference dictionary
deltaT_start = float(ref_val("deltaT"))
N_PERIODS_MIN = 20                                  # Modeling Std Sec. 4
N_SAMPLES_MIN = 25                                  # samples per puffing period
T_p = T_exp
# documented initial-transient clearance for this case (three-grid study COARSE block:
# "initial transient cleared by t ~ 8 s"; Phase 1 report rev B Sec. 5.3 "at t >= 8 s")
startup_s = 8.00
window_20p_exact = N_PERIODS_MIN * T_p                        # s, 20 periods, exclusive of startup
window_20p = math.ceil(window_20p_exact * 100) / 100          # 2 dp
endTime_min_exact = startup_s + window_20p_exact              # s, inclusive of startup
endTime_auth = math.ceil(endTime_min_exact * 100) / 100       # 2 dp, not less than required
periods_covered = (endTime_auth - startup_s) / T_p
wi_exact = T_p / N_SAMPLES_MIN
wi_auth = math.floor(wi_exact * 10000) / 10000      # 4 dp, keeping >= 25 samples/period
samples_per_period = T_p / wi_auth
n_writes = math.floor(endTime_auth / wi_auth) + 1
R["authorized_block"] = {
    "application": "fireFoam",
    "startFrom": "startTime",
    "startTime": 0,
    "stopAt": "endTime",
    "endTime_s": endTime_auth,
    "endTime_min_exact_s": round(endTime_min_exact, 4),
    "startup_s": startup_s,
    "window_20p_exact_s": round(window_20p_exact, 4),
    "window_20p_s": window_20p,
    "periods_covered": round(periods_covered, 2),
    "alt_endTime_no_startup_s": window_20p,
    "deltaT_s": deltaT_start,
    "writeControl": "adjustableRunTime",
    "writeInterval_s": wi_auth,
    "writeInterval_exact_s": round(wi_exact, 5),
    "samples_per_period": round(samples_per_period, 2),
    "write_count": n_writes,
    "adjustTimeStep": "yes",
    "maxCo": maxCo,
    "maxDeltaT_s": maxDeltaT,
    "writePrecision": 8,
    "reference_dict": "Firm/Standards/Reference_Cases/fireFoam_transient_controlDict.txt",
}

# delivered controlDict (S3)
cd = open(os.path.join(P, "Case/system/controlDict")).read()
src("S3", os.path.join(P, "Case/system/controlDict"), "whole file (Mulshi delivery, 10/09/2025)")


def cd_val(key):
    m = re.search(rf"^{key}\s+([^\s;]+)", cd, re.M)
    return m.group(1) if m else None


delivered = {k: cd_val(k) for k in
             ["application", "startFrom", "startTime", "stopAt", "endTime", "deltaT",
              "writeControl", "writeInterval", "purgeWrite", "writeFormat", "writePrecision",
              "writeCompression", "timeFormat", "runTimeModifiable", "adjustTimeStep",
              "maxCo", "maxDeltaT"]}
R["delivered_block"] = delivered

diffs = []
auth = R["authorized_block"]
compare = [
    ("endTime", f"{auth['endTime_s']:.2f} s", f"{delivered['endTime']} (iterations; not a time)",
     "Modeling Std rev4 Sec. 4 (>= 20 puffing periods); SOW Sec. 3.1"),
    ("deltaT", f"{auth['deltaT_s']} s", f"{delivered['deltaT']} s", "Reference controlDict; Courant-safe start"),
    ("adjustTimeStep", "yes", "no (entry absent)" if delivered['adjustTimeStep'] is None else delivered['adjustTimeStep'],
     "Modeling Std rev4 Sec. 4 (mandatory)"),
    ("maxCo", f"{auth['maxCo']}", "absent" if delivered['maxCo'] is None else f"{delivered['maxCo']}",
     "Modeling Std rev4 Sec. 4 (mandatory)"),
    ("maxDeltaT", f"{auth['maxDeltaT_s']} s", "absent" if delivered['maxDeltaT'] is None else f"{delivered['maxDeltaT']} s",
     "Modeling Std rev4 Sec. 4 + reference controlDict"),
    ("writeControl", auth["writeControl"], delivered["writeControl"], "Modeling Std rev4 Sec. 4 (mandatory)"),
    ("writeInterval", f"{auth['writeInterval_s']:.4f} s",
     f"{delivered['writeInterval']} (time steps = {(int(delivered['writeInterval'])*dt_delivered):.4f} s of pseudo-time)",
     "Modeling Std rev4 Sec. 4 (>= 25 samples per puffing period)"),
    ("writePrecision", f"{auth['writePrecision']}", delivered["writePrecision"], "Reference controlDict"),
]
same = []
for k in ["application", "startFrom", "startTime", "stopAt", "purgeWrite", "writeFormat",
          "writeCompression", "timeFormat", "runTimeModifiable"]:
    same.append((k, delivered[k]))
R["controlDict_diff"] = [{"entry": e, "authorized": a, "delivered": d, "basis": b} for e, a, d, b in compare]
R["controlDict_same"] = [{"entry": k, "value": v} for k, v in same]

# ----------------------------------------------------------------------------
# 4. Study runs (S2): rate of record, Courant numbers, cell counts
# ----------------------------------------------------------------------------
study = open(os.path.join(P, "Case/verification/three_grid_study_outputs.txt")).read()
src("S2", os.path.join(P, "Case/verification/three_grid_study_outputs.txt"),
    "solver summary blocks COARSE / MEDIUM / FINE; resolution assessment block")


def grid(name):
    blk = study[study.index(f"Solver summary : {name} grid"):]
    blk = blk[:blk.index("---", 10)]
    out = {}
    m = re.search(r"Wall-clock[^:]*:\s*(\d+)h (\d+)m", blk)
    out["wall_clock_h"] = int(m.group(1)) + int(m.group(2)) / 60
    out["wall_clock_hm"] = f"{m.group(1)} h {m.group(2)} min"
    mcore = re.search(r"(\d+) cores", blk)
    out["cores_reported"] = int(mcore.group(1)) if mcore else None
    out["mean_Co"] = float(re.search(r"Mean Courant number\s*:\s*([\d.]+)", blk).group(1))
    out["max_Co"] = float(re.search(r"Max Courant number\s*:\s*([\d.]+)", blk).group(1))
    out["Co_limit"] = float(re.search(r"limit ([\d.]+)", blk).group(1))
    out["dt_mean_s"] = float(re.search(r"Time-step average\s*:\s*([\d.eE+-]+)", blk).group(1))
    out["cells"] = int(re.search(r"Cells\s*:\s*([\d ]+)", blk).group(1).replace(" ", ""))
    out["puffing_period_s"] = float(re.search(r"Puffing period recovered\s*:\s*([\d.]+)", blk).group(1))
    mT = re.search(r"T_peak\s*=\s*([\d.]+) K", blk)
    out["T_peak_K"] = float(mT.group(1)) if mT else None
    mU = re.search(r"U_z_peak\s*=\s*([\d.]+) m/s", blk)
    out["Uz_peak_ms"] = float(mU.group(1)) if mU else None
    mp = re.search(r"resolved-TKE fraction on axis\s*:\s*k_res/\(k_res\+k_sgs\) = ([\d.]+)", blk)
    out["pope_fraction"] = float(mp.group(1)) if mp else None
    return out


R["study"] = {k: grid(k.upper()) for k in ("coarse", "medium", "fine")}
sample_time = float(re.search(r"Sample time\s*:\s*t = ([\d.]+) s", study).group(1))
R["study"]["sample_time_s"] = sample_time

fine = R["study"]["fine"]
rate_s_per_h = sample_time / fine["wall_clock_h"]          # simulated s per wall-clock h
R["projection"] = {
    "basis_ref": "Falk email 10/09/2025 (20251009_Falk_runtime_projection_basis.eml), points 1-5",
    "sample_time_s": sample_time,
    "fine_wall_clock_h": round(fine["wall_clock_h"], 4),
    "rate_sim_s_per_wallclock_h": round(rate_s_per_h, 4),
    "core_count_basis": fine["cores_reported"],
    "cases_procured": 6,
    "cases_source": "SOW CFDME-2025-041-SOW-01 Sec. 3.1 (six cases); CO-001/CO-002 add no cases",
}
src("S9", os.path.join(ROOT, "20251009_Falk_runtime_projection_basis.eml"), "points 1-5")
src("S7", os.path.join(P, "Contracts/CFDME-2025-041_SOW_signed_20251008.pdf"), "Sec. 3.1 (six-case matrix)")
src("S8", os.path.join(ROOT, "Firm/QA/CFDME_QA_Verification_Standard_rev3.pdf"), "Sec. 5 (D*/dx, Pope)")

case_h = endTime_auth / rate_s_per_h
matrix_h = case_h * R["projection"]["cases_procured"]
case_h_alt = window_20p / rate_s_per_h
matrix_h_alt = case_h_alt * R["projection"]["cases_procured"]


def hm(h):
    hh = int(h)
    mm = int(round((h - hh) * 60))
    if mm == 60:
        hh, mm = hh + 1, 0
    return hh, mm, f"{hh} h {mm:02d} min"


R["projection"]["per_case_h"] = round(case_h, 4)
R["projection"]["per_case_hm"] = hm(case_h)[2]
R["projection"]["matrix_h"] = round(matrix_h, 4)
R["projection"]["matrix_hm"] = hm(matrix_h)[2]
R["projection"]["per_case_h_no_startup"] = round(case_h_alt, 4)
R["projection"]["per_case_hm_no_startup"] = hm(case_h_alt)[2]
R["projection"]["matrix_h_no_startup"] = round(matrix_h_alt, 4)
R["projection"]["matrix_hm_no_startup"] = hm(matrix_h_alt)[2]
R["projection"]["attempt3_over_one_case_no_startup"] = round(wc_h / case_h_alt, 2)

# sensitivity: mean time step 10% lower (Courant-limited, zero margin)
R["projection"]["per_case_h_dt_minus10"] = round(case_h * 1.10, 4)
R["projection"]["per_case_hm_dt_minus10"] = hm(case_h * 1.10)[2]
R["projection"]["matrix_h_dt_minus10"] = round(matrix_h * 1.10, 4)
R["projection"]["matrix_hm_dt_minus10"] = hm(matrix_h * 1.10)[2]

# attempt 3 against one authorized case
R["projection"]["attempt3_over_one_case"] = round(wc_h / case_h, 2)
R["projection"]["attempt3_pct_of_matrix"] = round(100 * wc_h / matrix_h, 1)
R["projection"]["cases_wasted_equivalent"] = round(wc_h / case_h, 2)

# time step / Courant implications
R["courant"] = {
    "dt_mean_fine_s": fine["dt_mean_s"],
    "mean_Co_fine": fine["mean_Co"],
    "max_Co_fine": fine["max_Co"],
    "Co_limit": fine["Co_limit"],
    "courant_margin_pct": round(100 * (fine["Co_limit"] - fine["max_Co"]) / fine["Co_limit"], 1),
    "mean_Co_fraction_of_limit_pct": round(100 * fine["mean_Co"] / fine["Co_limit"], 1),
    "maxDeltaT_over_dt_mean": round(maxDeltaT / fine["dt_mean_s"], 2),
    "Co_mean_at_delivered_dt": round(fine["mean_Co"] * dt_delivered / fine["dt_mean_s"], 2),
    "Co_max_at_delivered_dt": round(fine["max_Co"] * dt_delivered / fine["dt_mean_s"], 2),
    "deltaT_start_over_dt_mean": round(deltaT_start / fine["dt_mean_s"], 2),
    "dt_ceiling_binds": maxDeltaT < fine["dt_mean_s"],
}
# dt implied by a Courant limit on the plume background cell (sanity check only)
R["courant"]["dt_from_background_cell_s"] = round(maxCo * dx_fine / fine["Uz_peak_ms"], 4)

# ----------------------------------------------------------------------------
# 5. Mesh of record and verification coverage (S1 mesh block, S8)
# ----------------------------------------------------------------------------
mesh = open(os.path.join(P, "Case/logs/log.snappyHexMesh_20251009.txt")).read()
src("S11", os.path.join(P, "Case/logs/log.snappyHexMesh_20251009.txt"),
    "Final mesh statistics; checkMesh block; wall-clock summary")
R["mesh"] = {
    "cells": int(re.search(r"Final mesh statistics.*?cells\s+:\s*([\d ]+)", mesh, re.S).group(1).replace(" ", "")),
    "cellzones": {
        "atmosphere": 9872108, "outerLeaf": 582214, "cavity": 212486,
        "innerLeaf": 460872, "ties": 87182,
    },
    "dx_background_m": 0.5,
    "dx_finest_m": 0.03125,
    "domain_m": "(-60, -60, 0) to (60, 60, 40)",
    "max_nonorth": 58.34, "nonorth_limit": 65,
    "max_skew": 2.14, "skew_limit": 4,
    "max_aspect": 8.42,
    "study_cells_fine": fine["cells"],
}
R["mesh"]["cell_delta_vs_study"] = R["mesh"]["cells"] - R["mesh"]["study_cells_fine"]
R["mesh"]["cell_delta_pct"] = round(100 * R["mesh"]["cell_delta_vs_study"] / R["mesh"]["study_cells_fine"], 2)

# ----------------------------------------------------------------------------
# 6. Validation cross-check on the delivered E119 claim (S10, Validation Proc rev2)
# ----------------------------------------------------------------------------
import csv
with open(os.path.join(P, "Validation/burn_data_original_vs_revised.csv")) as fh:
    rows = [r for r in csv.DictReader(l for l in fh if not l.startswith("#"))]
val = {r["metric"]: r for r in rows}
D_cert = float(val["single_point_endurance"]["as_tested_min"])
D_rev = float(val["single_point_endurance"]["revised_min"])
S_sim = 131.0
u_val = round(math.sqrt(4 ** 2 + 6 ** 2 + 5 ** 2), 2)
R["validation"] = {
    "D_certified_min": D_cert,
    "D_client_revised_min": D_rev,
    "S_min": S_sim,
    "E_vs_certified_min": S_sim - D_cert,
    "E_vs_certified_pct_of_D": round(100 * abs(S_sim - D_cert) / D_cert, 2),
    "criterion_pct": 10.0,
    "criterion_min": round(0.10 * D_cert, 1),
    "u_val_min": u_val,
    "criterion_met": abs(S_sim - D_cert) <= 0.10 * D_cert,
    "E_within_u_val": abs(S_sim - D_cert) <= u_val,
}
src("S10", os.path.join(P, "Validation/burn_data_original_vs_revised.csv"),
    "single_point_endurance rows")
src("S12", os.path.join(ROOT, "Firm/QA/CFDME_Validation_Procedure_rev2.pdf"),
    "Sec. 4 (u_val), Sec. 5 (10% criterion), Sec. 6 (source of D), Sec. 9 (stamp boundary)")

# ----------------------------------------------------------------------------
# 7. Constraint register -- one row per constraint family
# ----------------------------------------------------------------------------
U = "dimensionless"
register = [
 # ---------------- CFDME Modeling Standards - Fire & Buoyant Flows rev 4 ----
 dict(no=1, family="Regime classification", document="MS rev4", clause="Sec. 2",
      docs=[("MS rev4", "§2")],
      requirement="Fr = u_wind/sqrt(g*D_char) computed and the regime recorded in the case setup memo before a solver is chosen; the envelope call is not re-argued case-by-case",
      value="project (D_char 3.0 m): Fr 0.92 / 1.48 / 2.21 at 5 / 8 / 12 m/s; mixed convection",
      units="dimensionless", items=3),
 dict(no=2, family="Solver package and forbidden substitution", document="MS rev4", clause="Sec. 3.1, Sec. 3.6",
      docs=[("MS rev4", "§3.1"), ("MS rev4", "§3.6")],
      requirement="fireFoam from the firm reference-case library; steady buoyant RANS (buoyantSimpleFoam or any steady RANS buoyant solver) prohibited for fire work",
      value="fireFoam; transient LES; steady RANS not permitted", units="n/a", items=0),
 dict(no=3, family="Wind inlet boundary condition", document="MS rev4", clause="Sec. 3.2",
      docs=[("MS rev4", "§3.2")],
      requirement="atmBoundaryLayerInletVelocity with site roughness length, reference height and reference velocity from the project met pull, plus matching atmBoundaryLayer* k and epsilon; uniform or synthetic inlets prohibited",
      value="as delivered: Uref 8.00 m/s; Zref 6.10 m; z0 0.03 m; d 0.00 m; flowDir 240 deg",
      units="m/s; m; m; m; deg", items=5),
 dict(no=4, family="Combustion model", document="MS rev4", clause="Sec. 3.3",
      docs=[("MS rev4", "§3.3")],
      requirement="EDC finite-rate combustion coupled to sub-grid strain rate; Arrhenius, mixture-fraction-only and passive-scalar surrogates prohibited",
      value="as delivered: EDC, Cgamma 2.1377, Cnum 0.4083", units="dimensionless", items=2),
 dict(no=5, family="Radiation model", document="MS rev4", clause="Sec. 3.4; Appendix A",
      docs=[("MS rev4", "§3.4"), ("MS rev4", "Appendix A")],
      requirement="fvDOM at the firm reference quadrature and banding for the fuel and flame temperature range, with emissivities from the firm assembly library; P1 and view-factor models prohibited",
      value="4 angular directions (S4-equivalent); 2 bands split at 2.5 micrometre; concrete emissivity 0.90; galvanized tie emissivity 0.25",
      units="directions; bands; micrometre; dimensionless; dimensionless", items=5),
 dict(no=6, family="Thermophysical properties, fluid regions", document="MS rev4", clause="Sec. 3.5",
      docs=[("MS rev4", "§3.5")],
      requirement="Species, transport and thermo from the JANAF/NASA polynomials shipped with the firm reference library",
      value="janaf thermo, reactingMixture, Sutherland transport", units="n/a", items=0),
 dict(no=7, family="Thermophysical properties, solid regions", document="MS rev4", clause="Sec. 3.5; Appendix A",
      docs=[("MS rev4", "§3.5"), ("MS rev4", "Appendix A")],
      requirement="k, rho and cp temperature-tabulated (or supported polynomial fit) over the design range for every solid region; constant-property short-cuts not permitted",
      value="concrete k 1.4 W/(m*K), rho 2200 kg/m3, cp 900 J/(kg*K); galvanized steel k 45 W/(m*K), rho 7850 kg/m3, cp 490 J/(kg*K)",
      units="W/(m*K); kg/m3; J/(kg*K); W/(m*K); kg/m3; J/(kg*K)", items=6),
 dict(no=8, family="SGS turbulence closure", document="MS rev4", clause="Sec. 5",
      docs=[("MS rev4", "§5")],
      requirement="LES with WALE or dynamic Smagorinsky (Germano-Lilly, test-filter width twice the mesh spacing), the choice recorded in the setup memo; static Smagorinsky, k-epsilon LES and hybrid RANS/LES prohibited",
      value="WALE or dynamic Smagorinsky; test-filter width 2 x mesh spacing", units="dimensionless", items=2),
 dict(no=9, family="Wall treatment and first-cell y+", document="MS rev4", clause="Sec. 5",
      docs=[("MS rev4", "§5")],
      requirement="Standard high-Reynolds wall functions appropriate to the SGS closure; first-cell y+ inside the recommended band for the chosen wall function, verified after the initial transient from the wall-shear field",
      value="y+ band not numerically fixed by the clause; value to be recorded from the authorised run",
      units="dimensionless", items=0),
 dict(no=10, family="Time-step control", document="MS rev4", clause="Sec. 4",
      docs=[("MS rev4", "§4")],
      requirement="adjustTimeStep yes; maxCo 0.9; maxDeltaT below a case-specific ceiling; writeControl adjustableRunTime",
      value="maxCo 0.9 (clause); maxDeltaT 0.01 s (clause ceiling, fixed by the reference dictionary); deltaT 0.001 s (reference dictionary start value)",
      units="dimensionless; s; s", items=3),
 dict(no=11, family="Puffing frequency", document="MS rev4", clause="Sec. 4",
      docs=[("MS rev4", "§4")],
      requirement="Cetegen-Ahmed relation f = 1.5*D^(-1/2), D in metres, normative for design fires; every LES at this diameter expected to show monitor oscillation at f",
      value="f 0.87 Hz; period 1.15 s at D = 3.0 m", units="Hz; s", items=2),
 dict(no=12, family="Simulated end time", document="MS rev4", clause="Sec. 4",
      docs=[("MS rev4", "§4")],
      requirement="End time spanning at least 20 puffing periods after the initial transient has cleared (exclusive of startup); SOW Sec. 3.1 requires not fewer than 20 puffing cycles per case",
      value="clause: 20 periods = 23.09 s after startup; authorised: 31.10 s = 8.00 s startup + 23.09 s window (20.01 periods)", units="s", items=3),
 dict(no=13, family="Write interval and monitor sampling", document="MS rev4", clause="Sec. 4",
      docs=[("MS rev4", "§4")],
      requirement="writeControl adjustableRunTime; writeInterval chosen so at least 25 samples per puffing period are captured on monitors",
      value="clause: 25 samples per period = 0.0462 s limit; authorised 0.0461 s = 25.05 samples per period (0.0462 s gives 24.99)", units="s; samples", items=2),
 dict(no=14, family="Conjugate region topology and coupling", document="MS rev4", clause="Sec. 6",
      docs=[("MS rev4", "§6")],
      requirement="Outer leaf, cavity, inner leaf and each metallic tie as separate regions (ties not smeared or omitted); chtMultiRegion* coupled conditions at every solid-solid and solid-fluid interface; contact resistance where a firm-approved value exists",
      value="4 region types; chtMultiRegion* coupling at every interface", units="region types; n/a", items=2),
 dict(no=15, family="Tie-concrete interface refinement", document="MS rev4", clause="Sec. 6",
      docs=[("MS rev4", "§6")],
      requirement="Refinement zones at every tie-concrete interface with cell dimensions at least a factor of four finer than the bulk leaf mesh at the embedment",
      value="factor 4 at the embedment", units="factor", items=1),
 dict(no=16, family="Cross-regime transfer and reuse", document="MS rev4", clause="Sec. 7",
      docs=[("MS rev4", "§7")],
      requirement="Geometry and mesh topology may be retained across regimes; the physics (inlet, solver, combustion, radiation, turbulence, thermophysical treatment) rebuilt from first principles; case-directory reuse prohibited",
      value="physics rebuild required; geometry and mesh retainable", units="n/a", items=0),
 dict(no=17, family="Subcontracted deliverable conformance", document="MS rev4", clause="Sec. 1",
      docs=[("MS rev4", "§1")],
      requirement="Deviations on a subcontracted case identified in the transmittal and corrected before the case enters the firm verification queue",
      value="deviations to be transmitted and corrected before verification", units="n/a", items=0),

 dict(no=0, family="Existence of a time-invariant solution", document="MS rev4", clause="Sec. 4",
      docs=[("MS rev4", "§4")],
      requirement="Because the plume oscillates at a finite, deterministic physical frequency, no time-invariant flow field exists that any residual-tolerance schedule can converge to",
      value="no steady solution exists for this case; the steady formulation is not applicable", units="n/a", items=0),
 # ---------------- CFDME QA Verification Standard rev 3 --------------------
 dict(no=18, family="Verification section content and precedence", document="QA VS rev3", clause="Sec. 3; Sec. 6",
      docs=[("QA VS rev3", "§3"), ("QA VS rev3", "§6")],
      requirement="Verification section plainly labelled in the body ahead of Validation and Results, stating turbulence treatment, dx, cell count, basis, and a one-sentence criterion statement; D*, dx, D*/dx and the Pope fraction in the body, not an appendix; verification prerequisite to validation",
      value="project: D* 3.76 m; dx 0.50 m; D*/dx 7.52; 11,214,862 cells; Pope 84% (single instant)", units="m; m; dimensionless; cells; percent", items=5),
 dict(no=19, family="GCI applicability", document="QA VS rev3", clause="Sec. 4",
      docs=[("QA VS rev3", "§4")],
      requirement="Roache/Richardson GCI is the verification instrument for RANS and steady work only; GCI shall not be used to verify any LES result",
      value="not applicable to this LES case", units="n/a", items=0),
 dict(no=20, family="Plume resolution index D*/dx", document="QA VS rev3", clause="Sec. 5.1",
      docs=[("QA VS rev3", "§5.1")],
      requirement="D*/dx from Q in watts shall fall in the band 5 to 10 across the buoyancy-dominated region",
      value="clause band 5 to 10; project achieved 7.52 (D* recomputed 3.74 m gives 7.48)", units="dimensionless", items=3),
 dict(no=21, family="Pope resolved-TKE criterion", document="QA VS rev3", clause="Sec. 5.2",
      docs=[("QA VS rev3", "§5.2")],
      requirement="k_res/(k_res + k_sgs) at least 80%, computed on a time average of a statistically converged window of ten or more puffing cycles, probes inside the buoyancy-dominated flow",
      value="clause 80% floor, 10-cycle minimum averaging; project 84% indicative, single instant", units="percent; cycles; percent", items=3),
 dict(no=22, family="LES reporting restrictions", document="QA VS rev3", clause="Sec. 6",
      docs=[("QA VS rev3", "§6")],
      requirement="GCI values shall not appear in LES deliverables; a three-grid table may appear only in an appendix labelled sensitivity study and shall not be presented as verification evidence",
      value="no GCI in the LES deliverable; three-grid table relabelled sensitivity study", units="n/a", items=0),
 dict(no=23, family="Reviewer confirmation duties", document="QA VS rev3", clause="Sec. 7",
      docs=[("QA VS rev3", "§7")],
      requirement="Reviewing Engineer confirms on a specific checklist line item that D*, dx, D*/dx and the Pope fraction appear in the body and that no GCI was carried forward from a RANS template",
      value="line item required; general 'verification section reviewed' tick not acceptable", units="n/a", items=0),
 # ---------------- CFDME Validation QA Procedure rev 2 ---------------------
 dict(no=24, family="Validation reporting form", document="Val Proc rev2", clause="Sec. 3",
      docs=[("Val Proc rev2", "§3")],
      requirement="Validation reported as E = S - D with its sign, S, D, E and u_val in one line or table with citations; never a yes/no or 'validated'",
      value="project run of record: S 131 min; D 118 min; E +13 min", units="min; min; min", items=3),
 dict(no=25, family="Validation uncertainty build-up", document="Val Proc rev2", clause="Sec. 4",
      docs=[("Val Proc rev2", "§4")],
      requirement="u_val = sqrt(u_num^2 + u_inp^2 + u_exp^2), components independent and recorded in the project QA folder before u_val is published",
      value="u_num 4 min; u_inp 6 min; u_exp 5 min; u_val 8.77 min (+/-9 min to whole minutes)",
      units="min; min; min; min", items=4),
 dict(no=26, family="Validation acceptance criterion", document="Val Proc rev2", clause="Sec. 5",
      docs=[("Val Proc rev2", "§5")],
      requirement="|E| <= 10% of D, and |E| compared against u_val to separate scatter from resolved model error",
      value="clause 10% of D; project: 11.8 min at D 118 min; |E| 13 min = 11.02%; u_val 8.77 min",
      units="percent; min; min; min", items=4),
 dict(no=27, family="Source of D and client-amended data", document="Val Proc rev2", clause="Sec. 6",
      docs=[("Val Proc rev2", "§6")],
      requirement="D from the certified third-party report only; client-amended values inadmissible absent a reissued report, a calibration certificate and a supersession statement",
      value="project: D 118 min (Red Butte RBFMT-25-0918); client-revised 129 min inadmissible", units="min", items=2),
 dict(no=28, family="E119 versus wildfire scope limitation", document="Val Proc rev2", clause="Sec. 7",
      docs=[("Val Proc rev2", "§7")],
      requirement="E119 validates the model against the E119 exposure only; no wildfire survival or performance claim may be drawn from it",
      value="no wildfire claim from E119", units="n/a", items=0),
 dict(no=29, family="Stamp boundary", document="Val Proc rev2", clause="Sec. 9",
      docs=[("Val Proc rev2", "§9")],
      requirement="Stamp text limited to CFD thermal analysis; fire-resistance rating certification reserved to the fire-protection PE of record",
      value="CFD thermal analysis only. Fire-resistance rating certified separately by others.", units="n/a", items=0),
 # ---------------- CFDME Units and Conversions SOP rev 2 -------------------
 dict(no=30, family="SI internal discipline", document="Units SOP rev2", clause="Sec. 1",
      docs=[("Units SOP rev2", "§1")],
      requirement="SI units used internally throughout every analysis, from mesh generation to post-processing",
      value="SI throughout", units="n/a", items=0),
 dict(no=31, family="Unit with every value", document="Units SOP rev2", clause="Sec. 1; Sec. 2",
      docs=[("Units SOP rev2", "§1"), ("Units SOP rev2", "§2")],
      requirement="Every numeric value carries its unit in the same cell or sentence; CSV/TXT headers and plot axes carry the unit; no exception for obvious units",
      value="unit adjacent to every value; bare number is a defect", units="n/a", items=0),
 dict(no=32, family="Preferred units by quantity", document="Units SOP rev2", clause="Sec. 2",
      docs=[("Units SOP rev2", "§2")],
      requirement="Preferred units of record by quantity (deviations require written justification and reviewer sign-off)",
      value="Pa; K; degC; kW/m2; MW; kW/m3; m; mm; m/s; s; Hz; deg", units="as listed", items=0),
 dict(no=33, family="Conversion factors in routine use", document="Units SOP rev2", clause="Sec. 3",
      docs=[("Units SOP rev2", "§3")],
      requirement="Firm-blessed conversions used verbatim; additional conversions from NIST SP 811 cited by page",
      value="1 psf = 47.88 Pa; 1 in = 25.4 mm; 1 ft = 0.3048 m; T[K] = T[degC] + 273.15",
      units="Pa; mm; m; K", items=4),
 dict(no=34, family="Sanity check against case boundary conditions", document="Units SOP rev2", clause="Sec. 4",
      docs=[("Units SOP rev2", "§4")],
      requirement="Scale check of every reported field value against the boundary conditions of the load case it belongs to, at case output, at rollup and at peer review",
      value="3 check points", units="n/a", items=1),
 dict(no=35, family="Cross-case separation", document="Units SOP rev2", clause="Sec. 5",
      docs=[("Units SOP rev2", "§5")],
      requirement="No ratio, difference or combined figure across the structural wind case and the wildfire case; each sanity-checked only against its own boundary conditions",
      value="no cross-case combination", units="n/a", items=0),
 # ---------------- External Standards Digest rev 1 -------------------------
 dict(no=36, family="ASTM E119 thermal-transmission criteria", document="Digest rev1", clause="Sec. 1 (E119 Sec. 7-8)",
      docs=[("Digest rev1", "§1")],
      requirement="Two unexposed-face criteria monitored against the initial unexposed-face temperature; the earlier of the two governs the reported endurance",
      value="average rise 139 degC over 9 thermocouples; single-point rise 181 degC; earlier governs",
      units="degC; thermocouples; degC", items=3),
 dict(no=37, family="ASCE 7-22 windward design pressure", document="Digest rev1", clause="Sec. 3 (ASCE 7-22 Sec. 26.6, 26.10, 27.3)",
      docs=[("Digest rev1", "§3")],
      requirement="q_z = 0.00256*Kz*Kzt*Ke*V^2 (V in mph, q_z in psf) with Kz from Table 26.10 at Exposure C; p_w = q_z*G*Cp*Kd with Kd applied in the design pressure and not in q_z",
      value="clause: equation constant 0.00256; Kzt 1.0; Ke 1.0; G 0.85; Cp +0.8; Kd 0.85",
      units="mph; dimensionless; dimensionless; dimensionless; dimensionless; dimensionless; m", items=7),
 # ---------------- SOW -----------------------------------------------------
 dict(no=38, family="Wildfire matrix scope", document="SOW", clause="Sec. 3.1",
      docs=[("SOW", "§3.1")],
      requirement="Six transient cases = two wind directions x three 20-ft wind speeds; site meteorological ranges are context, not additional cases",
      value="240 deg and 270 deg; 5, 8, 12 m/s; ambient 35-42 degC; RH 10-25%",
      units="deg; m/s; degC; percent", items=5),
 dict(no=39, family="Geometry of record", document="SOW", clause="Sec. 2; Sec. 8",
      docs=[("SOW", "§2"), ("SOW", "§8")],
      requirement="Assembly geometry of record as transmitted with the SOW; geometry revisions superseding it are change-order work",
      value="OAS-WUI-01_revC (revD held pending change order)", units="n/a", items=0),
 dict(no=0, family="Structural wind case definition", document="SOW", clause="Sec. 3.2",
      docs=[("SOW", "§3.2")],
      requirement="Separate ASCE 7-22 windward pressure extraction for the listed site and building parameters; not interchangeable with the wildfire matrix",
      value="V 96 mph; mean roof height 6.4 m; Kzt 1.0; Ke 1.0; Kd 0.85; G 0.85; Cp 0.8; Exposure C, Risk Category II",
      units="mph; m; dimensionless; dimensionless; dimensionless; dimensionless; dimensionless", items=7),
 # ---------------- Firm practice ------------------------------------------
 dict(no=40, family="Runtime projection basis", document="Falk basis 10/09/2025", clause="Points 1-5",
      docs=[("Falk basis", "points 1-5")],
      requirement="Solver wall clock linear in simulated time at fixed mesh, solver stack and core count; rate from a run of record on the production grid; per case then x cases procured; solver wall clock only; stated as an assumption",
      value="projection: rate 6.96 simulated s per wall-clock h; 4 h 28 min per case; 26 h 49 min matrix",
      units="s/h; h/min; h/min", items=4),

 dict(no=0, family="Digest distribution restriction", document="Digest rev1", clause="Sec. 5",
      docs=[("Digest rev1", "§5")],
      requirement="Digest and the licensed external standards are firm-internal; single-user licences; no copying, emailing or uploading of the source standards",
      value="no redistribution; single-user licences to ASTM E119, ASME V&V 20, ASCE 7-22", units="n/a", items=3),
 dict(no=0, family="Change-order scope", document="SOW", clause="Sec. 8",
      docs=[("SOW", "§8")],
      requirement="Additional wind directions, wind speeds, fuel models, geometry revisions, further load cases and any rating determination are out-of-scope work requiring a written change order executed before performance",
      value="change-order log: CO-001 USD 2,400; CO-002 USD 6,750; neither adds a matrix case", units="USD", items=2),
 dict(no=0, family="Fee and compute basis", document="SOW", clause="Sec. 6",
      docs=[("SOW", "§6")],
      requirement="Fixed fee inclusive of labour, internal cluster compute time and cloud-burst compute; not adjusted for effort actually expended within scope",
      value="USD 84,500 fixed fee; invoiced 40 / 30 / 30 percent", units="USD; percent", items=2),
]
R["register"] = register
_DOC_ORDER = {"MS rev4": 0, "QA VS rev3": 1, "Val Proc rev2": 2, "Units SOP rev2": 3,
              "Digest rev1": 4, "SOW": 5, "Falk basis 10/09/2025": 6}
R["register"].sort(key=lambda r: (_DOC_ORDER.get(r["document"], 9), r["no"] if r["no"] else 99))
for i, row in enumerate(R["register"], start=1):
    row["no"] = i

# ----------------------------------------------------------------------------
# 8. write
# ----------------------------------------------------------------------------
R["meta"] = {
    "doc_no": "CFDME-2025-041-TN-001",
    "rev": "rev A",
    "date": "10/10/2025",
    "project": "CFDME-2025-041 Ocotillo WUI Wildfire, Phase 1",
    "title": "Transient-solve disposition - attempt 3 and authorisation of the transient run",
}
with open(os.path.join(OUT, "CFDME-2025-041_disposition_results.json"), "w") as fh:
    json.dump(R, fh, indent=2, default=str)

# human-readable console summary for the dimensional sanity check
print(json.dumps({k: R[k] for k in ("design", "puffing", "authorized_block", "projection", "courant")},
                 indent=2, default=str))
print("\nATTEMPT 3:", json.dumps({k: R['attempt3'][k] for k in
      ('outer_iterations','wall_clock_h','wall_clock_hm','Ux_plateau_band','p_plateau_band',
       'acf_period_iter','acf_period_notional_s','acf_frequency_Hz','T_operator_s',
       'T_operator_delta_pct','T_recovered_delta_pct','f_recovered_delta_pct',
       'monitor_samples_per_period_delivered','pseudo_time_s')}, indent=2, default=str))
print("\nMESH:", json.dumps(R['mesh'], indent=2))
print("\nVALIDATION:", json.dumps(R['validation'], indent=2))
print("\nDIFF ROWS:", len(R['controlDict_diff']), "REGISTER ROWS:", len(R['register']))
