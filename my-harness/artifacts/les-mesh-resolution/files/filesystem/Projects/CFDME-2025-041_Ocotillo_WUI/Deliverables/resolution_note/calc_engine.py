#!/usr/bin/env python3
"""
CFDME-2025-041  Ocotillo WUI Wildfire, Phase 1
Resolution-basis calculation engine  (peer-review checklist item 4)

Single source of truth for every number quoted in
    /filesystem/CFDME-2025-041_resolution_note_revA.docx

Nothing is re-derived from memory: every input below is carried with the file,
page/clause and the wording that fixes it.  Run this script and compare
results.json against the note.

UNITS TABLE (SI internally, per CFDME Units & Conversions SOP rev 2 §1-§2)
    Q_dot   W          (reported MW)
    rho     kg/m^3
    cp      J/(kg*K)
    T       K
    g       m/s^2
    D*      m
    dx      m
    index   -          (dimensionless)
Ref: Firm/Standards/CFDME_Units_SOP_rev2.pdf p.1-2 (heat release rate "MW
(source total)"; length "m"; temperature "K required where a dimensional
relation demands it").
"""

import json, math, os

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "results.json")

N_EXTRA_LEVELS = 2      # snappy levels below background inside the fire-source zone
R_AIR = 287.05          # J/(kg*K) dry air gas constant (ideal-gas density check)
P_STD = 101325.0        # Pa, sea-level standard pressure

# ---------------------------------------------------------------------------
# 1. SOURCE TERM  -- as reported
#    Q_dot = 30.1 MW : Reports/CFDME-2025-041_Phase1_report_revB.docx, §3.3 and
#                      §5.2 Table ("LES sub-domain total HRR | 30.1 MW")
#                    : Reports/CFDME-2025-041_scoping_memo_20251008.docx, §5.1
#                      ( Q = I * L = 10,040 kW/m * 3.0 m = 30,120 kW )
#    QA VS rev 3 §5.1: "Q_dot in the D* expression is the fire heat release
#    rate applied in the LES, in watts."
# ---------------------------------------------------------------------------
Q_W = 30.1e6            # W  (30.1 MW)

# Ambient reference triple actually used for D* in the project record:
#    rho_inf = 1.204 kg/m^3, cp = 1.005 kJ/(kg*K), T_inf = 293.15 K, g = 9.81
#    scoping memo §5.1 (p.5) and report rev B Appendix C (p.13);
#    reproduced again in Case/verification/three_grid_study_outputs.txt
REF = dict(rho=1.204, cp=1005.0, T=293.15, g=9.81)


def d_star(Q_W, rho, cp, T, g=9.81):
    """Plume characteristic diameter, QA VS rev 3 §2 definition."""
    return (Q_W / (rho * cp * T * math.sqrt(g))) ** 0.4


ds_ref = d_star(Q_W, **REF)          # exact recomputation from the memo's inputs
D_STAR_RECORDED = 3.76               # m -- value of record (memo section 5.1, report App. C)

# Reproduction of the memo's own arithmetic chain (memo §5.1 shows 27.08^0.4)
memo_group = Q_W / (REF["rho"] * REF["cp"] * REF["T"] * math.sqrt(REF["g"]))

# ---------------------------------------------------------------------------
# 2. SITE-TEMPERATURE SENSITIVITY OF D*
#    Site design ambient 35-42 degC : scoping memo §2 Table (Basis: 95th
#    percentile daytime summer envelope, ALERT record) and report rev B §5.1
#    Table; met pull Data/site_met_avra_valley_2015-2024.csv (max 41.8 degC).
#    D* depends on (rho_inf * T_inf); at fixed pressure rho ~ 1/T, so the
#    product is invariant.  Two consistent ways to evaluate are shown, plus an
#    inconsistent "raise T, hold rho" reading showing what it would cost.
# ---------------------------------------------------------------------------
def rho_ideal(T, p=P_STD):
    return p / (R_AIR * T)

site_cases = {}
for T_C in (35.0, 42.0):
    T_K = T_C + 273.15
    rho = rho_ideal(T_K)
    site_cases[f"{T_C:.0f}C_consistent"] = dict(
        T_C=T_C, T_K=T_K, rho=rho, rhoT=rho * T_K,
        D_star=d_star(Q_W, rho, REF["cp"], T_K),
    )
    # inconsistent reading: keep reference density, swap only T_inf
    site_cases[f"{T_C:.0f}C_T_only"] = dict(
        T_C=T_C, T_K=T_K, rho=REF["rho"], rhoT=REF["rho"] * T_K,
        D_star=d_star(Q_W, REF["rho"], REF["cp"], T_K),
    )

for _k, _v in site_cases.items():
    _v["index_at_region_dx"] = _v["D_star"] / (0.5 / 2 ** N_EXTRA_LEVELS)
    _v["delta_T_vs_reference_K"] = _v["T_K"] - REF["T"]

# elevation / pressure sensitivity (Avra Valley ~ 700 m asl; pressure is NOT
# recorded in the site met pull, so this is a sensitivity only)
elev_cases = {}
for z_m, p_pa in ((700.0, 93800.0), (750.0, 92500.0)):
    T_K = 315.15
    rho = rho_ideal(T_K, p_pa)
    elev_cases[f"{z_m:.0f}m"] = dict(z_m=z_m, p_pa=p_pa, T_K=T_K, rho=rho,
                                     D_star=d_star(Q_W, rho, REF["cp"], T_K))
    elev_cases[f"{z_m:.0f}m"]["index_at_region_dx"] = (
        elev_cases[f"{z_m:.0f}m"]["D_star"] / (0.5 / 2 ** N_EXTRA_LEVELS))

# the Dry Wash Aerospace freestream block that sits in the Ocotillo case-setup
# record (Case/system_archive/OAS_case_setup_from_DWA.txt §3: rho 0.4 kg/m3,
# T 223 K) -- shown only to demonstrate it must NOT be used as the ambient basis
dwa = d_star(Q_W, 0.4, REF["cp"], 223.0)

# ---------------------------------------------------------------------------
# 3. CELL SIZES ACTUALLY PRESENT IN THE BUOYANCY-DOMINATED REGION
#    (a) resolution study grid family: background dx_bg with the fire-source
#        refinement zone carrying "two additional snappy refinement levels
#        above background in every case"
#        -> Case/verification/three_grid_study_outputs.txt, header + §FINE
#        -> cross-checked against checkMesh min cell volume, edge = V^(1/3)
#    (b) production mesh: blockMesh level 0 from checkMesh max cell volume,
#        shells in Case/logs/log.snappyHexMesh_20251009.txt lines 55-58 and
#        feature distances lines 89-93
# ---------------------------------------------------------------------------
study = {   # grid name: (dx_bg, cells, min_cell_volume, zone_cells)
    "coarse": dict(dx_bg=1.0, cells=1_410_240, Vmin=0.01541, zone_cells=156_800),
    "medium": dict(dx_bg=0.7, cells=4_023_680, Vmin=0.00528, zone_cells=458_080),
    "fine":   dict(dx_bg=0.5, cells=11_196_000, Vmin=0.001936, zone_cells=1_256_640),
}
for g_, d_ in study.items():
    d_["dx_zone"] = d_["dx_bg"] / 2 ** N_EXTRA_LEVELS
    d_["Vmin_edge"] = d_["Vmin"] ** (1.0 / 3.0)
    d_["zone_volume"] = d_["zone_cells"] * d_["dx_zone"] ** 3
    d_["index_bg"] = D_STAR_RECORDED / d_["dx_bg"]
    d_["index_zone"] = D_STAR_RECORDED / d_["dx_zone"]
    d_["index_zone_recomputed"] = ds_ref / d_["dx_zone"]

prod = dict(
    Vmax=64.0,                     # checkMesh "Max volume = 64.0"  -> level 0 edge
    cells=11_214_862,              # Case/logs/log.solve... + report rev B App. C
)
prod["dx_L0"] = prod["Vmax"] ** (1.0 / 3.0)
prod["dx_plumeBox"] = prod["dx_L0"] / 2 ** 4      # "Refinement level 4 ... refinementBox_plume"
prod["dx_nearSource"] = prod["dx_L0"] / 2 ** 5    # "plumeSource.eMesh : level 5 within 3.00 m"
prod["index_plumeBox"] = D_STAR_RECORDED / prod["dx_plumeBox"]
prod["index_nearSource"] = D_STAR_RECORDED / prod["dx_nearSource"]

# ---------------------------------------------------------------------------
# 4. BAND CHECK -- QA Verification Standard rev 3 §5.1: D*/dx shall fall in 5-10
# ---------------------------------------------------------------------------
BAND = (5.0, 10.0)
band = dict(
    lo=BAND[0], hi=BAND[1],
    dx_max_allowed=D_STAR_RECORDED / BAND[0],   # coarsest cell that still clears the floor
    dx_min_allowed=D_STAR_RECORDED / BAND[1],   # finest cell that still clears the ceiling
)
def verdict(idx):
    if idx < BAND[0]:
        return "BELOW BAND (under-resolved)"
    if idx > BAND[1]:
        return "ABOVE BAND (over-resolved vs ceiling)"
    return "IN BAND"

for d_ in study.values():
    d_["verdict_bg"] = verdict(d_["index_bg"])
    d_["verdict_zone"] = verdict(d_["index_zone"])
prod["verdict_plumeBox"] = verdict(prod["index_plumeBox"])
prod["verdict_nearSource"] = verdict(prod["index_nearSource"])

# ratio of the mesh cell size to the finest cell the band ceiling accepts
overshoot_factor = band["dx_min_allowed"] / study["fine"]["dx_zone"]

# ---------------------------------------------------------------------------
# 5. POPE RESOLVED-TKE FIGURE -- QA VS rev 3 §5.2 (>= 80 %) and §6 (probe
#    location + averaging window must be stated).  Value 0.84 from
#    three_grid_study_outputs.txt (FINE solver summary) and report rev B
#    Appendix C Table; probe 0.75 D* above source top surface.
# ---------------------------------------------------------------------------
pope = dict(fraction=0.84, required=0.80,
            margin_points=100 * (0.84 - 0.80),
            margin_relative=100 * (0.84 / 0.80 - 1.0))
pope["met"] = pope["fraction"] >= pope["required"]

# probe geometry
src_top_z = 0.10     # m ; plumeSource patch bounding box z = 0.000 to 0.100
                     # (Case/logs/log.snappyHexMesh_20251009.txt line 87)
probe = dict(
    factor=0.75, offset_m=0.75 * ds_ref, z_m=src_top_z + 0.75 * ds_ref,
)
probe["feature_band_m"] = 3.0                     # "level 5 within 3.00 m"
probe["inside_feature_band"] = probe["offset_m"] <= probe["feature_band_m"]

# ---------------------------------------------------------------------------
# 6. TIME / PUFFING WINDOW (report rev B §5.3; Modeling Standards rev 4 §4;
#    QA VS rev 3 §5.2 "ten or more puffing cycles")
# ---------------------------------------------------------------------------
puff = dict(f_hz=0.87, period_s=1.0 / 0.87, sample_time_s=40.0, transient_end_s=8.0,
            cycles_required_std=10, cycles_required_ms=20)
puff["period_corr_s"] = 1.0 / (1.5 * 3.0 ** -0.5)      # MS rev4 §4: f = 1.5 D^-0.5, D = 3.0 m
puff["min_sim_time_s"] = 20 * puff["period_s"]          # MS rev4 §4: >= 20 periods
puff["window_s"] = puff["sample_time_s"] - puff["transient_end_s"]
puff["cycles_in_window"] = puff["window_s"] / puff["period_s"]
puff["samples_per_period_at_0.01s"] = puff["period_s"] / 0.01

# ---------------------------------------------------------------------------
# 7. FROUDE / REGIME (scoping memo §4; Modeling Standards rev 4 §2)
# ---------------------------------------------------------------------------
D_char = 3.0
fr = {f"{u} m/s": u / math.sqrt(REF["g"] * D_char) for u in (5, 8, 12)}

# ---------------------------------------------------------------------------
# 8. assemble
# ---------------------------------------------------------------------------
res = dict(
    source_values=dict(
        Q_kW=30_120.0,                # memo section 5.1: I * L = 10,040 kW/m * 3.0 m
        Q_MW=30.1,                    # report section 3.3 / section 5.2 table
        front_segment_m=3.0,          # memo section 5 / report section 3.3
        byram_kW_per_m=10_040.0,      # memo section 3 / report section 5.2 table
        flame_length_m=5.4,           # memo section 3 (wind-tilted Byram)
        heskestad_m=11.5,             # memo section 5.1 (still-air, for contrast only)
        study_cells_fine=11_196_000,  # three_grid_study_outputs.txt / report Table 5
        production_cells=11_214_862,  # checkMesh (report App. C, App. D)
        tie_d_mm=3.8, tie_spacing_mm=600.0,   # report section 3.4 (context only)
        wall_mm=305.0,
    ),
    units="SI: Q W; rho kg/m3; cp J/(kg K); T K; g m/s2; length m; index dimensionless",
    Q_dot_MW=Q_W / 1e6,
    reference_ambient=REF,
    D_star_m=ds_ref,
    D_star_recorded_m=D_STAR_RECORDED,
    D_star_recompute_delta_pct=100 * (D_STAR_RECORDED / ds_ref - 1.0),
    D_star_memo_group=memo_group,
    reference_pressure=dict(p_Pa=P_STD, p_kPa=P_STD / 1000.0),
    site_vs_reference=dict(
        dT_min_K=min(v["delta_T_vs_reference_K"] for k, v in site_cases.items() if "consistent" in k),
        dT_max_K=max(v["delta_T_vs_reference_K"] for k, v in site_cases.items() if "consistent" in k),
    ),
    index_at_region_dx={k: v["index_at_region_dx"] for k, v in
                        list(site_cases.items()) + list(elev_cases.items())},
    reported_index=dict(dx_m=0.5, index=D_STAR_RECORDED / 0.5, index_recomputed=ds_ref / 0.5,
                        note="background cell size; value carried in report rev B App. C and memo §5.1"),
    study_grids=study,
    production_mesh=prod,
    band=band,
    overshoot_factor=overshoot_factor,
    site_temperature=site_cases,
    elevation_sensitivity=elev_cases,
    dwa_freestream_check=dict(rho=0.4, T=223.0, D_star=dwa, index_at_0p125=dwa / 0.125),
    pope=pope,
    probe=probe,
    puffing=puff,
    froude=fr,
)

with open(OUT, "w") as f:
    json.dump(res, f, indent=2)

# ---------------------------------------------------------------------------
# 9. console report + dimensional sanity checks
# ---------------------------------------------------------------------------
print(f"D*  (reference ambient, recomputed) = {ds_ref:.3f} m   [value of record 3.76 m; delta "
      f"{100*(D_STAR_RECORDED/ds_ref-1):+.2f} %]")
print(f"    memo arithmetic group          = {memo_group:.3f}   [memo prints 27.08]")
print(f"reported index 3.76/0.5            = {D_STAR_RECORDED/0.5:.2f}      [report prints 7.5; "
      f"recomputed {ds_ref/0.5:.2f}]")
print()
print("study grids:  dx_bg   dx_zone  Vmin^1/3  zone volume   D*/dx_bg  D*/dx_zone  verdict(zone)")
for k, d_ in study.items():
    print(f"  {k:7s}   {d_['dx_bg']:.3f}   {d_['dx_zone']:.3f}    {d_['Vmin_edge']:.4f}   "
          f"{d_['zone_volume']:8.1f} m3   {d_['index_bg']:6.2f}   {d_['index_zone']:7.2f}   {d_['verdict_zone']} "
          f"(recomputed D*: {d_['index_zone_recomputed']:.2f})")
print()
print(f"production mesh: level0 dx = {prod['dx_L0']:.2f} m ; plume box {prod['dx_plumeBox']:.3f} m "
      f"-> index {prod['index_plumeBox']:.2f} ({prod['verdict_plumeBox']})")
print(f"                 near-source band {prod['dx_nearSource']:.3f} m "
      f"-> index {prod['index_nearSource']:.2f} ({prod['verdict_nearSource']})")
print()
print(f"band {BAND[0]:.0f}-{BAND[1]:.0f}: admissible dx = {band['dx_min_allowed']:.3f} to "
      f"{band['dx_max_allowed']:.3f} m ; mesh is {overshoot_factor:.2f}x finer than the ceiling allows")
print(f"zone-volume consistency check across the three study grids: "
      f"{min(d['zone_volume'] for d in study.values()):.1f} - {max(d['zone_volume'] for d in study.values()):.1f} m3")
print()
for k, v in site_cases.items():
    print(f"site {k:18s} T = {v['T_K']:.2f} K  rho = {v['rho']:.4f} kg/m3  D* = {v['D_star']:.3f} m "
          f"(index @0.125 m = {v['D_star']/0.125:.2f})")
for k, v in elev_cases.items():
    print(f"elevation {k:5s} p = {v['p_pa']:.0f} Pa  rho = {v['rho']:.4f} kg/m3  D* = {v['D_star']:.3f} m "
          f"(index @0.125 m = {v['D_star']/0.125:.2f})")
print("indices at the region cell size, stored in results.json:")
for _k, _v in site_cases.items():
    print(f"   site {_k:18s} D* = {_v['D_star']:.3f} m  index = {_v['index_at_region_dx']:.2f}  "
          f"dT vs reference = {_v['delta_T_vs_reference_K']:.1f} K")
for _k, _v in elev_cases.items():
    print(f"   elev {_k:18s} D* = {_v['D_star']:.3f} m  index = {_v['index_at_region_dx']:.2f}")
print(f"DWA freestream (0.4 kg/m3, 223 K) -> D* = {dwa:.2f} m  (index @0.125 m = {dwa/0.125:.1f}) -- NOT usable basis")
print()
print(f"Pope: {pope['fraction']*100:.0f} % vs {pope['required']*100:.0f} % required -> met = {pope['met']} "
      f"(margin {pope['margin_points']:.0f} points, {pope['margin_relative']:.1f} %)")
print(f"probe: 0.75 D* = {probe['offset_m']:.2f} m above source top (z = {src_top_z:.2f} m) -> z = {probe['z_m']:.2f} m AGL")
print(f"puffing: f = 0.87 Hz -> T = {puff['period_s']:.3f} s (MS rev4 worked example {puff['period_corr_s']:.3f} s); "
      f"window 8-40 s = {puff['window_s']:.0f} s = {puff['cycles_in_window']:.1f} cycles; MS rev4 min sim time "
      f"{puff['min_sim_time_s']:.1f} s")
print(f"Froude (D_char = 3.0 m): {fr}")
print()
print("SANITY CHECKS")
assert abs(ds_ref - 3.742) < 0.005, "D* from the memo's own inputs"
assert abs(D_STAR_RECORDED / 0.5 - 7.52) < 0.02, "recorded D* / 0.5 m must reproduce the reported 7.52"
assert abs(ds_ref / 0.5 - 7.48) < 0.02, "recomputed D* / 0.5 m = 7.48"
assert all(0.99 < d_["Vmin_edge"] / d_["dx_zone"] < 1.02 for d_ in study.values()), \
    "min-cell-volume edge must match dx_bg/4 on every study grid"
assert max(d["zone_volume"] for d in study.values()) / min(d["zone_volume"] for d in study.values()) < 1.01, \
    "fireRefinementZone volume must be identical across the three grids"
assert abs(puff["period_s"] - 1.15) < 0.01
print("all assertions passed ->", OUT)
