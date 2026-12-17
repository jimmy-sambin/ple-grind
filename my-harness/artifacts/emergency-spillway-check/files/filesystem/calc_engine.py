#!/usr/bin/env python3
"""
calc_engine.py -- Desert Sage Ranch Phase 3, Job 2201-03
Single source of truth for the emergency-spillway (CC-PW comment G-4) engineering memo
dated 10/31/2026.

Every input below carries the record it was taken from (file + page/clause). Every
computed quantity is written to results.json; the memo is generated FROM results.json only.

Discipline: detention-basin / emergency-spillway hydraulics.
Method: broad-crested weir discharge (Q = C L H^1.5, U.S. customary units), specific-energy
solution for the apron (energy equation between crest and apron with critical depth at the
control), hydraulic-jump conjugate depth, Isbash stone-stability velocity, and the standard
triangular-gutter spread equation (Izzard / HEC-22 form) for the overflow path.

NOTES ON WHAT IS NOT IN THE RECORD SET (flagged, not assumed away):
  * The CCRFCD Hydrologic Criteria and Drainage Design Manual itself is not in the project
    file. The basin freeboard criterion (1.0 ft) is therefore taken from the criterion the
    design documents themselves state and apply (Sheet C-9 Basin Note 4; CC-PW Phase 2
    comment G-3 of 09/28/2022), and the weir coefficient is taken as the lower end of the
    conventional broad-crested range (C = 3.0), with C = 3.3 carried as a sensitivity.
  * The vertical profile of Windmill Lane is not in the record set; gutter spread is
    therefore reported over a range of longitudinal grades (0.5% / 1.0% / 2.0%).
"""

import json
import math

FT = 1.0                      # all geometry in feet
ACRE = 43560.0                # sf per acre
ACFT = 43560.0                # sf-ft per acre-ft
G = 32.2                      # ft/s^2 (as used in the project HGL worksheet)
SF_PER_ACRE = 43560.0

# ----------------------------------------------------------------------------------
# 1. INPUTS  (value, units, source record)
# ----------------------------------------------------------------------------------
IN = {}


def inp(key, value, units, source):
    IN[key] = {"value": value, "units": units, "source": source}


# --- basin geometry and stage data (Sheet C-9, pages 16-18; Sheet C-6, page 11)
inp("el_basin_bottom", 2851.00, "ft", "Sheet C-9 Storage Summary Table; Sheet C-6 basin plan callouts")
inp("el_wsel_100", 2857.91, "ft", "Sheet C-9 Storage Summary Table (100-yr WSEL); MDS Rev.1 App. D-1/D-2")
inp("el_spillway_crest", 2858.50, "ft", "Sheet C-9 Detail - Emergency Spillway (Weir); Sheet C-6 plan callout")
inp("el_top_of_berm", 2859.20, "ft", "Sheet C-9 Storage Summary Table / Basin Note 4; Sheet C-6 plan callout")
inp("el_apron_outfall", 2853.00, "ft", "Sheet C-9 Detail - Emergency Spillway, downstream apron callout")
inp("weir_length", 20.0, "ft", "Sheet C-9 Detail - Emergency Spillway, 'Weir length: 20 ft (along berm)'")
inp("weir_width_flow", 6.0, "ft", "Sheet C-9 Detail - Emergency Spillway, 'Weir width: 6 ft (in direction of flow)'")
inp("apron_length_flow", 15.0, "ft", "Sheet C-9 Detail - Emergency Spillway, '15 ft x 20 ft grouted rip-rap'")
inp("apron_width", 20.0, "ft", "Sheet C-9 Detail - Emergency Spillway, '15 ft x 20 ft grouted rip-rap'")
inp("apron_d50", 12.0, "in", "Sheet C-9 Detail - Emergency Spillway, 'D50 = 12 in'")
inp("basin_top_width_ns", 195.0, "ft", "Sheet C-9 Section B-B', basin width at top of berm")
inp("basin_bottom_width_ns", 129.0, "ft", "Sheet C-9 Section B-B', basin width at basin bottom")
inp("basin_top_length_ew", 293.0, "ft", "Sheet C-6 basin plan callout, 'approximately 293 ft x 195 ft at top-of-berm'")
inp("side_slope_interior_hv", 4.0, "H:1V", "Sheet C-6; Sheet C-9 Section B-B'")
inp("basin_top_area", 57180.0, "sf", "Sheet C-9 Storage Summary Table, contour 2,859.20")

# --- storage table (Sheet C-9, page 16)
STORAGE_TABLE = [
    (2851.00, 29450.0, 0.00, 0.00),
    (2852.00, 32380.0, 0.71, 0.71),
    (2853.00, 35420.0, 0.78, 1.49),
    (2854.00, 38600.0, 0.85, 2.34),
    (2855.00, 41910.0, 0.92, 3.26),
    (2856.00, 45340.0, 1.00, 4.26),
    (2857.00, 48900.0, 1.08, 5.34),
    (2857.91, 52250.0, 1.06, 6.40),
    (2858.50, 54480.0, 0.72, 7.12),
    (2859.20, 57180.0, 0.90, 8.02),
]

# --- hydrology / routing (MDS Rev.1, accepted 02/28/2022)
inp("q_phase3_peak_inflow", 88.4, "cfs",
    "MDS Rev.1 (02/2022) Appendix C-2 'Routed peak to basin' Phase 3; Phase 3 Hydrology Worksheet, Peak Flows cell B13")
inp("q_phase3_peak_outflow", 27.9, "cfs",
    "MDS Rev.1 Appendix D-1 'Peak outflow' Phase 3; Appendix D-2 at el. 2,857.91")
inp("q_outlet_at_crest", 41.5, "cfs",
    "MDS Rev.1 Appendix D-2, el. 2,858.50 (Emergency spillway crest) row")
inp("q_outfall_cap", 78.0, "cfs", "MDS Rev.1 Section 5.2; CCRFCD acceptance letter 02/28/2022 (Shared Outfall Allowance)")
inp("storage_allocated", 6.40, "ac-ft", "MDS Rev.1 Table 4-1; CCRFCD acceptance letter 02/28/2022 (Detention Allocations)")
inp("impervious_phase3", 42.0, "%", "MDS Rev.1 Table 3-1 / Table 4-1; Sheet C-1 note (42%)")
inp("phase3_area", 40.0, "ac", "MDS Rev.1 Table 4-1 (40.0 ac); Sheet C-1 Phase 3 area note; Sheet C-4 note")
inp("depth_100_6", 2.38, "in", "MDS Rev.1 Section 3.1 and Appendix A; Sheet C-1 General Note 3")
inp("depth_100_24", 3.18, "in", "MDS Rev.1 Section 3.1 and Appendix A; Sheet C-1 General Note 3")

# --- stated freeboard / crest-offset statements on the sheet (for the consistency check)
STATED_OFFSETS = [
    ("Sheet C-9 Basin Note 5 - 'crest set at 2,858.50, 0.60 ft above the 100-year water surface'", 0.60),
    ("Sheet C-9 Detail - Emergency Spillway - 'Weir crest elevation 2,858.50 (0.71 ft above 100-year water surface)'", 0.71),
]
STATED_FREEBOARD_TO_TOB = 1.29          # Sheet C-9 Basin Note 4
STATED_BERM_TO_CREST = 0.70             # Sheet C-9 Basin Note 5 ('0.70 ft below the top of berm')

# --- criteria
CRIT = {}
CRIT["freeboard_min"] = {"value": 1.00, "units": "ft",
    "source": "Sheet C-9 Basin Note 4 (CCRFCD minimum freeboard requirement of 1.0 ft); "
              "CC-PW Phase 2 first-round comment G-3 dated 09/28/2022 ('Freeboard shall be a minimum of 1.0 ft above the design HGL and shall be dimensioned')"}
CRIT["weir_C"] = {"value": 3.0, "units": "dimensionless",
    "source": "Broad-crested weir, Q = C L H^1.5 in U.S. customary units; C = 3.0 adopted (lower end of the "
              "conventional 3.0-3.3 range). CCRFCD manual edition itself is not in the project file - to be cited at resubmittal."}
CRIT["weir_C_hi"] = {"value": 3.3, "units": "dimensionless", "source": "upper-end sensitivity for the same relation"}
CRIT["sg_stone"] = {"value": 2.65, "units": "dimensionless",
    "source": "specific gravity of rip-rap stone, engineering practice value (not stated in the record set)"}
CRIT["isbash_C"] = {"value": 0.86, "units": "dimensionless",
    "source": "Isbash stone-stability coefficient for rock on a slope (engineering practice)"}
CRIT["gutter_n"] = {"value": 0.016, "units": "dimensionless",
    "source": "gutter roughness, concrete curb and gutter (engineering practice)"}
CRIT["gutter_Sx"] = {"value": 0.02, "units": "ft/ft",
    "source": "Sheet C-4 grading callout, 'Cross-slope of streets set at 2% from crown to gutter'"}
CRIT["gutter_K"] = {"value": 0.56, "units": "dimensionless",
    "source": "triangular gutter spread equation Q = (K/n) Sx^(5/3) S^(1/2) T^(8/3), K = 0.56 (U.S. customary)"}
inp("windmill_half_street", 20.0, "ft",
    "Sheet C-2 boundary callout, Windmill Ln. 'existing 40-foot half right-of-way' (20 ft of pavement per half-street)")

# ----------------------------------------------------------------------------------
# 2. CALCULATIONS
# ----------------------------------------------------------------------------------
R = {}
S = {}


def rec(key, value, units, note=""):
    R[key] = {"value": value, "units": units, "note": note}


# ---- 2.1 freeboard chain -----------------------------------------------------------
fb_wsel_tob = IN["el_top_of_berm"]["value"] - IN["el_wsel_100"]["value"]
fb_crest_wsel = IN["el_spillway_crest"]["value"] - IN["el_wsel_100"]["value"]
head_above_crest = IN["el_top_of_berm"]["value"] - IN["el_spillway_crest"]["value"]
crest_above_bottom = IN["el_spillway_crest"]["value"] - IN["el_basin_bottom"]["value"]
drop_crest_apron = IN["el_spillway_crest"]["value"] - IN["el_apron_outfall"]["value"]
tob_above_bottom = IN["el_top_of_berm"]["value"] - IN["el_basin_bottom"]["value"]

rec("freeboard_wsel_to_tob", fb_wsel_tob, "ft", "top of berm 2,859.20 - 100-yr WSEL 2,857.91")
rec("freeboard_wsel_to_crest", fb_crest_wsel, "ft", "spillway crest 2,858.50 - 100-yr WSEL 2,857.91")
rec("head_available_above_crest", head_above_crest, "ft", "top of berm 2,859.20 - spillway crest 2,858.50")
rec("crest_above_basin_bottom", crest_above_bottom, "ft", "spillway crest 2,858.50 - basin bottom 2,851.00")
rec("drop_crest_to_apron", drop_crest_apron, "ft", "spillway crest 2,858.50 - apron 2,853.00")
rec("tob_above_basin_bottom", tob_above_bottom, "ft", "2,859.20 - 2,851.00")
rec("freeboard_criterion", CRIT["freeboard_min"]["value"], "ft", CRIT["freeboard_min"]["source"])
rec("freeboard_margin", fb_wsel_tob - CRIT["freeboard_min"]["value"], "ft", "provided minus required")
rec("freeboard_compliant", bool(fb_wsel_tob >= CRIT["freeboard_min"]["value"]), "-", "against 1.00 ft criterion")

# stated-offset consistency
offset_errors = []
for text, val in STATED_OFFSETS:
    offset_errors.append({"statement": text, "stated_ft": val,
                          "error_ft": val - fb_crest_wsel,
                          "error_in": (val - fb_crest_wsel) * 12.0})
rec("crest_offset_stated_max", max(v for _, v in STATED_OFFSETS), "ft", "largest stated crest offset on C-9")
rec("crest_offset_error_max", max(abs(e["error_ft"]) for e in offset_errors), "ft",
    "largest departure of a stated crest offset from the elevation difference")
rec("berm_to_crest_stated", STATED_BERM_TO_CREST, "ft", "Sheet C-9 Basin Note 5")
rec("berm_to_crest_stated_ok", bool(abs(STATED_BERM_TO_CREST - head_above_crest) < 1e-9), "-",
    "stated 0.70 ft vs computed 0.70 ft")

# ---- 2.2 weir capacity -------------------------------------------------------------
def weir_q(C, L, H):
    return C * L * H ** 1.5


C = CRIT["weir_C"]["value"]
L = IN["weir_length"]["value"]
q_cap_drawn = weir_q(C, L, head_above_crest)
q_cap_drawn_hi = weir_q(CRIT["weir_C_hi"]["value"], L, head_above_crest)
q_cap_drawn_at_fb = weir_q(C, L, fb_crest_wsel)          # if the water surface sat at the crest only
q_req = IN["q_phase3_peak_inflow"]["value"]

rec("weir_C", C, "-", "adopted broad-crested coefficient")
rec("weir_length_drawn", L, "ft", "Sheet C-9")
rec("weir_capacity_drawn", q_cap_drawn, "cfs", "Q = C L H^1.5 with H = 0.70 ft (top of berm)")
rec("weir_capacity_drawn_C33", q_cap_drawn_hi, "cfs", "same with C = 3.3 sensitivity")
rec("weir_capacity_ratio_drawn", q_cap_drawn / q_req, "-", "drawn capacity / required capacity")
rec("weir_capacity_deficit", q_req - q_cap_drawn, "cfs", "required minus drawn capacity")
rec("weir_capacity_deficit_ratio", (q_req - q_cap_drawn) / q_req, "-", "deficit as a fraction of the requirement")
rec("weir_capacity_ratio_drawn_C33", q_cap_drawn_hi / q_req, "-", "sensitivity ratio with C = 3.3")

# alternative (less conservative) required-capacity bases, for the sensitivity table
req_bases = [
    ("Spillway passes the full Phase 3 peak inflow, principal outlet inoperable (basis adopted)",
     q_req, "MDS App. C-2 'Routed peak to basin' 88.4 cfs"),
    ("Spillway makes up the difference between the design inflow and the outlet works capacity at the 100-yr WSEL",
     q_req - IN["q_phase3_peak_outflow"]["value"], "88.4 - 27.9 = 60.5 cfs (MDS App. C-2 / D-1)"),
    ("Spillway makes up the difference at the crest elevation",
     q_req - IN["q_outlet_at_crest"]["value"], "88.4 - 41.5 = 46.9 cfs (MDS App. C-2 / D-2)"),
]
sens = []
for name, qr, basis in req_bases:
    Lreq = qr / (C * head_above_crest ** 1.5)
    sens.append({"basis": name, "q_required_cfs": qr, "basis_value": basis,
                 "L_required_ft": Lreq, "L_required_round2_ft": math.ceil(Lreq / 2.0) * 2.0,
                 "drawn_capacity_cfs": q_cap_drawn, "deficit_cfs": qr - q_cap_drawn,
                 "drawing_adequate": bool(q_cap_drawn >= qr)})
R["required_capacity_sensitivity"] = sens

# adopted fix: lengthen the weir, crest elevation unchanged
L_req = q_req / (C * head_above_crest ** 1.5)
L_adopt = math.ceil(L_req / 2.0) * 2.0
q_cap_adopt = weir_q(C, L_adopt, head_above_crest)
rec("weir_length_required", L_req, "ft", "L = Q/(C H^1.5), Q = 88.4 cfs, H = 0.70 ft")
rec("weir_length_adopted", L_adopt, "ft", "rounded up to the next 2 ft above L_required")
rec("weir_capacity_adopted", q_cap_adopt, "cfs", "C L H^1.5 at L = adopted length")
rec("weir_capacity_adopted_margin", q_cap_adopt - q_req, "cfs", "adopted capacity minus required")
rec("weir_capacity_adopted_ratio", q_cap_adopt / q_req, "-", "adopted capacity / required")
rec("weir_length_increase", L_adopt - L, "ft", "adopted minus drawn length")
rec("east_berm_top_length", IN["basin_top_width_ns"]["value"], "ft",
    "east berm length at top of berm (basin width N-S, Sheet C-9 Section B-B'); adopted weir fits within it")
rec("weir_fits_east_berm", bool(L_adopt < IN["basin_top_width_ns"]["value"]), "-", "adopted length vs 195 ft berm")

# ---- 2.3 freeboard reserve and how fast it is consumed ------------------------------
reserve_volume = (7.12 - 6.40) * ACFT     # ac-ft -> sf-ft, from the C-9 table (2,857.91 -> 2,858.50)
net_at_peak = q_req - IN["q_outlet_at_crest"]["value"]
t_fill_s = reserve_volume / net_at_peak
rec("freeboard_reserve_volume", 7.12 - 6.40, "ac-ft", "Sheet C-9 storage table: 7.12 at crest less 6.40 at 100-yr WSEL")
rec("freeboard_reserve_volume_sfft", reserve_volume, "sf-ft", "same volume converted")
rec("net_inflow_at_crest", net_at_peak, "cfs", "88.4 cfs inflow less 41.5 cfs outlet works at crest (MDS App. D-2)")
rec("reserve_fill_time", t_fill_s, "s", "instantaneous worst case at peak net inflow (not a routing result)")
rec("reserve_fill_time_min", t_fill_s / 60.0, "min", "same in minutes")

# ---- 2.4 combined discharge at top of berm ----------------------------------------
q_combined_tob = IN["q_outlet_at_crest"]["value"] + q_cap_drawn
rec("q_combined_at_tob", q_combined_tob, "cfs",
    "outlet works at crest 41.5 cfs (MDS App. D-2; no value is rated above 2,858.50) + drawn spillway capacity")
rec("q_combined_at_tob_shortfall", q_req - q_combined_tob, "cfs", "88.4 cfs inflow less combined discharge")

# ---- 2.5 apron / energy dissipation (adopted 52-ft weir) ---------------------------
q_unit = q_req / L_adopt                      # cfs per ft of crest
yc = (q_unit ** 2 / G) ** (1.0 / 3.0)         # critical depth at the crest (control)
vc = q_unit / yc
E_apron = yc + vc ** 2 / (2 * G) + drop_crest_apron

# solve q = y * sqrt(2 g (E - y)) on the supercritical branch.
# f(y) = y sqrt(2g(E-y)) rises from 0 to its maximum at y = 2E/3, so bisect on (0, 2E/3].
lo, hi = 1e-9, (2.0 / 3.0) * E_apron
assert q_unit <= hi * math.sqrt(2 * G * (E_apron - hi)), "unit discharge exceeds critical-flow capacity"
for _ in range(300):
    mid = (lo + hi) / 2.0
    val = mid * math.sqrt(2 * G * (E_apron - mid)) - q_unit
    if val < 0:
        lo = mid
    else:
        hi = mid
y1 = (lo + hi) / 2.0
v1 = q_unit / y1
Fr1 = v1 / math.sqrt(G * y1)
y2 = y1 / 2.0 * (math.sqrt(1.0 + 8.0 * Fr1 ** 2) - 1.0)
L_jump = 6.9 * (y2 - y1)
L_apron_req = L_jump + y2                    # jump length plus one conjugate depth of protection

rec("unit_discharge_adopted", q_unit, "cfs/ft", "88.4 cfs / 52 ft crest")
rec("crest_critical_depth", yc, "ft", "yc = (q^2/g)^(1/3)")
rec("crest_critical_velocity", vc, "fps", "q/yc")
rec("specific_energy_apron", E_apron, "ft", "yc + vc^2/2g + (crest - apron elevation)")
rec("apron_entry_depth", y1, "ft", "energy-equation solution q = y sqrt(2g(E-y))")
rec("apron_entry_velocity", v1, "fps", "q/y1")
rec("apron_entry_froude", Fr1, "-", "v1/sqrt(g y1)")
rec("apron_conjugate_depth", y2, "ft", "y2 = y1/2 (sqrt(1+8F1^2)-1)")
rec("apron_required_tailwater", y2, "ft", "minimum tailwater for a stable jump = conjugate depth")
rec("jump_length", L_jump, "ft", "6.9 (y2 - y1)")
rec("apron_length_required", L_apron_req, "ft", "jump length + one conjugate depth")
rec("apron_length_drawn", IN["apron_length_flow"]["value"], "ft", "Sheet C-9, 15 ft in the direction of flow")
rec("apron_length_shortfall", L_apron_req - IN["apron_length_flow"]["value"], "ft", "required minus drawn")
rec("apron_length_adequate", bool(IN["apron_length_flow"]["value"] >= L_apron_req), "-", "drawn vs required")
rec("apron_is_stilling_basin", False, "-",
    "Sheet C-9 detail is a flat 15 ft x 20 ft grouted rip-rap apron: no depression, no end sill, no baffle, no defined tailwater")
rec("apron_basin_length_min", max(IN["apron_length_flow"]["value"], L_apron_req), "ft",
    "required depressed-basin length = greater of the drawn 15 ft and the computed 10.50 ft")
rec("apron_basin_width_min", L_adopt, "ft", "basin/apron width to match the adopted 52 ft crest between training walls")
rec("apron_width_drawn", IN["apron_width"]["value"], "ft", "Sheet C-9, 20 ft across")
rec("apron_width_shortfall", L_adopt - IN["apron_width"]["value"], "ft", "adopted crest length less drawn apron width")

# stone stability (Isbash)
d50_ft = IN["apron_d50"]["value"] / 12.0
v_allow = CRIT["isbash_C"]["value"] * math.sqrt(
    2 * G * (CRIT["sg_stone"]["value"] - 1.0) * d50_ft)
d50_req = (v1 ** 2) / (CRIT["isbash_C"]["value"] ** 2 * 2 * G * (CRIT["sg_stone"]["value"] - 1.0))
rec("d50_drawn", IN["apron_d50"]["value"], "in", "Sheet C-9")
rec("d50_allowable_velocity", v_allow, "fps", "Isbash, C = 0.86, SG = 2.65, D50 = 1.0 ft")
rec("velocity_demand_ratio", v1 / v_allow, "-", "apron entry velocity / allowable for the drawn stone")
rec("d50_required_unbounded", d50_req, "ft", "D50 to hold the computed velocity as loose rock")
rec("d50_required_unbounded_in", d50_req * 12.0, "in", "same in inches")
rec("stone_adequate", bool(v1 <= v_allow), "-", "drawn D50 vs computed velocity")

# ---- 2.6 storage-table cross-check from basin geometry -----------------------------
a0 = IN["basin_top_width_ns"]["value"] - 2.0 * IN["side_slope_interior_hv"]["value"] * tob_above_bottom
b0 = IN["basin_top_length_ew"]["value"] - 2.0 * IN["side_slope_interior_hv"]["value"] * tob_above_bottom
rec("basin_bottom_width_computed", a0, "ft", "195 - 2 x 4 x 8.20 (4H:1V interior slopes)")
rec("basin_bottom_width_stated", IN["basin_bottom_width_ns"]["value"], "ft", "Sheet C-9 Section B-B'")
rec("basin_bottom_width_diff", a0 - IN["basin_bottom_width_ns"]["value"], "ft", "computed minus stated")


def vol_acft(z):
    """frustum storage from basin bottom, 4H:1V both axes, z in ft."""
    v = (a0 * b0 * z + 4.0 * (a0 + b0) * z ** 2 + (64.0 / 3.0) * z ** 3)
    return v / ACFT


vol_geom_wsel = vol_acft(IN["el_wsel_100"]["value"] - IN["el_basin_bottom"]["value"])
vol_geom_crest = vol_acft(crest_above_bottom)
vol_geom_tob = vol_acft(tob_above_bottom)
rec("storage_geom_wsel", vol_geom_wsel, "ac-ft", "frustum integration 2,851.00 to 2,857.91 (4H:1V)")
rec("storage_geom_crest", vol_geom_crest, "ac-ft", "frustum integration to 2,858.50")
rec("storage_geom_tob", vol_geom_tob, "ac-ft", "frustum integration to 2,859.20")
rec("storage_table_wsel", 6.40, "ac-ft", "Sheet C-9 storage table at 2,857.91")
rec("storage_geom_wsel_diff_pct", (vol_geom_wsel - 6.40) / 6.40 * 100.0, "%", "geometry check vs table")
rec("storage_table_tob", 8.02, "ac-ft", "Sheet C-9 storage table at 2,859.20")
rec("storage_geom_tob_diff_pct", (vol_geom_tob - 8.02) / 8.02 * 100.0, "%", "geometry check vs table")
rec("storage_allocated", IN["storage_allocated"]["value"], "ac-ft", "MDS Table 4-1 / CCRFCD letter")
rec("storage_table_design_volume_ok", bool(abs(6.40 - IN["storage_allocated"]["value"]) < 1e-9), "-",
    "table volume at the 100-yr WSEL equals the accepted Phase 3 allocation")

# ---- 2.7 overflow path -- gutter spread on Windmill Lane ---------------------------
def gutter_spread(Q, S_long):
    K, n, Sx = CRIT["gutter_K"]["value"], CRIT["gutter_n"]["value"], CRIT["gutter_Sx"]["value"]
    # Q = (K/n) Sx^(5/3) S^(1/2) T^(8/3)  ->  T = [ Q n / (K Sx^(5/3) S^0.5) ]^(3/8)
    return (Q * n / (K * Sx ** (5.0 / 3.0) * math.sqrt(S_long))) ** (3.0 / 8.0)


spreads = []
for S_long in (0.005, 0.010, 0.020):
    T = gutter_spread(q_req, S_long)
    spreads.append({"grade": S_long, "spread_ft": T,
                    "pavement_half_street_ft": IN["windmill_half_street"]["value"],
                    "ratio_to_half_street": T / IN["windmill_half_street"]["value"],
                    "within_half_street": bool(T <= IN["windmill_half_street"]["value"])})
R["gutter_spread"] = spreads
rec("gutter_spread_1pct", spreads[1]["spread_ft"], "ft", "88.4 cfs, n=0.016, Sx=2%, S=1.0%")
rec("gutter_half_street", IN["windmill_half_street"]["value"], "ft",
    "Sheet C-2: Windmill Ln. existing 40-ft half right-of-way")
rec("gutter_spread_ratio_1pct", spreads[1]["ratio_to_half_street"], "-",
    "required spread / available half-street pavement")

# ---- 2.8 record-integrity items ----------------------------------------------------
rec("q_outfall_cap", IN["q_outfall_cap"]["value"], "cfs", "MDS Section 5.2 / CCRFCD letter 02/28/2022")
rec("q_spillway_vs_cap", q_req / IN["q_outfall_cap"]["value"], "-",
    "design spillway discharge / accepted shared-outfall allowance")
rec("q_inflow_vs_cap", q_req / IN["q_outfall_cap"]["value"], "-", "Phase 3 peak inflow / outfall allowance")

# preliminary detention calc departures (record conflict)
PRELIM = [
    ("Impervious cover assumption", "65 %", "DSR_Ph3_Detention_Calc_prelim.xlsx, Inputs cell B30, 09/25/2026",
     "42 %", "MDS Table 4-1 / Table 3-1; C-1 note"),
    ("100-yr 6-hr rainfall depth", "2.42 in", "Detention_Calc_prelim Inputs cell C25",
     "2.38 in", "MDS Section 3.1 / Appendix A"),
    ("Composite tributary area", "66.5 ac", "Detention_Calc_prelim Detention Sizing cell B7",
     "40.0 ac", "MDS Table 4-1; C-1 note"),
    ("Design release rate", "6.0 cfs", "Detention_Calc_prelim Detention Sizing cell B15",
     "27.9 cfs routed / 78 cfs cap", "MDS Appendix D-1; Section 5.2"),
    ("Required detention volume", "8.1 ac-ft", "Detention_Calc_prelim Detention Sizing cell C41",
     "6.4 ac-ft", "MDS Table 4-1; CCRFCD letter"),
]
R["prelim_departures"] = [dict(zip(("item", "prelim", "prelim_source", "accepted", "accepted_source"), p))
                          for p in PRELIM]
rec("prelim_volume_over_allocation", 8.1 - 6.40, "ac-ft",
    "preliminary worksheet requirement less the accepted Phase 3 allocation")
rec("prelim_volume_ratio", 8.1 / 6.40, "-", "preliminary requirement / accepted allocation")

# ---- 2.8b record values cited in the memo (each with its source, so every printed number is engine-held)
rec("crest_offset_error_in", max(abs(e["error_ft"]) for e in offset_errors) * 12.0, "in",
    "largest stated-offset error converted to inches")
rec("weir_capacity_ratio_drawn_pct", q_cap_drawn / q_req * 100.0, "%", "drawn capacity as a percentage of requirement")
rec("weir_capacity_deficit_pct", (q_req - q_cap_drawn) / q_req * 100.0, "%", "deficit as a percentage of requirement")
rec("weir_capacity_adopted_pct", q_cap_adopt / q_req * 100.0, "%", "adopted capacity as a percentage of requirement")
rec("q_spillway_pct_of_cap", q_req / IN["q_outfall_cap"]["value"] * 100.0, "%",
    "spillway discharge as a percentage of the accepted shared-outfall allowance")
rec("wsel_above_bottom", IN["el_wsel_100"]["value"] - IN["el_basin_bottom"]["value"], "ft",
    "100-yr WSEL 2,857.91 less basin bottom 2,851.00")
rec("hgl_freeboard_criterion", 0.50, "ft", "Phase 3 Storm Drain HGL worksheet, Inputs row 32 (CCRFCD minimum at junction structures)")
rec("hgl_velocity_limit", 15.0, "fps", "Phase 3 Storm Drain HGL worksheet, HGL Summary row 31 (CCRFCD limit for RCP)")
rec("parcel_e_area", 2.04, "ac", "FM-26-100290 Sheet 4, Common-Area Parcel 'E' detention facility")
rec("outfall_stub_invert", 2850.75, "ft", "Sheet C-6 note (cited to the Phase 2 as-builts; not found in RD-1 through RD-5)")
rec("sd1_outfall_invert", 2830.67, "ft", "Phase 2 Record Drawings RD-2 as-built invert table, structure SD-1")
rec("sb_area_sum", 42.05, "ac", "Phase 3 Hydrology Worksheet, Tributary Area Breakdown note 5 (SB-1 to SB-12)")
rec("sb_row_excess", 2.05, "ac", "same note: half-width right-of-way included in the SB drainage areas")
rec("orifice_height", 12.0, "in", "Sheet C-9 outlet detail (12 in x 18 in orifice plate)")
rec("orifice_width", 18.0, "in", "Sheet C-9 outlet detail")
rec("orifice_center", 2851.50, "ft", "Sheet C-9 outlet detail (centre of opening)")
rec("trash_rack_spacing", 6.0, "in", "Sheet C-9 outlet detail (5/8 in bars at 6 in o.c.)")
rec("fill_compaction", 95.0, "%", "Geotechnical report Section 6.2 (95% of ASTM D1557)")
rec("fill_lift", 8.0, "in", "Geotechnical report Section 6.2 (8 in loose lifts)")
rec("prelim_impervious", 65.0, "%", "DSR_Ph3_Detention_Calc_prelim.xlsx, Inputs cell B30")
rec("prelim_depth_6hr", 2.42, "in", "same workbook, Inputs cell C25")
rec("prelim_area", 66.5, "ac", "same workbook, Detention Sizing cell B7")
rec("prelim_release", 6.0, "cfs", "same workbook, Detention Sizing cell B15")
rec("prelim_volume", 8.1, "ac-ft", "same workbook, Detention Sizing cell C41")

# ---- 2.9 installed cost of the revision, priced line-for-line off the County schedule ----
# unit prices: Clark County Uniform Unit Cost Schedule, effective 01/01/2026 (Cost Estimates/CC_Unit_Cost_Schedule.pdf)
U = {
    "2.39": (1150.0, "$/CY", "Junction structure, cast-in-place, sized per plan - used for the cast-in-place stilling-basin concrete"),
    "2.40": (5400.0, "$/EA", "Headwall, cast-in-place, up to 48-inch pipe - used for the two crest training walls"),
    "2.42": (86.0, "$/SY", "Riprap, D50 = 12 inches, on filter fabric"),
    "2.43": (128.0, "$/SY", "Grouted riprap, D50 = 18 inches - used as the priced proxy for the 12 in x 18 in articulated concrete block (no ACB item in the schedule)"),
    "2.44": (9.75, "$/CY", "Detention basin excavation, in unclassified material"),
}
apron_sy_drawn = (IN["apron_length_flow"]["value"] * IN["apron_width"]["value"]) / 9.0
apron_sy_adopted = (L_apron_req * L_adopt) / 9.0
weir_sy = (L_adopt - L) * IN["weir_width_flow"]["value"] / 9.0
mean_basin_depth = 0.75 * y2                     # basin depth tapers from y2 at the sill to 0.5 y2 at entry
excav_cy = L_adopt * IN["apron_length_flow"]["value"] * mean_basin_depth / 27.0
sill_cf = L_adopt * 0.75 * 1.0                   # end sill 52 ft x 0.75 ft2
n_baffle = 13                                    # blocks per row at 4 ft centres over 52 ft
baffle_cf = 2 * n_baffle * 1.0                   # two rows, 1.0 cf per block
conc_cy = (sill_cf + baffle_cf) / 27.0
COST_LINES = [
    ("Weir crest extension: articulated concrete block, 32 ft x 6 ft", "SY", weir_sy, "2.43"),
    ("Stilling-basin apron protection increase (grouted riprap D50 = 18 in)", "SY", apron_sy_adopted - apron_sy_drawn, "2.43"),
    ("Stilling-basin excavation, depressed to the conjugate depth", "CY", excav_cy, "2.44"),
    ("Stilling-basin end sill and two rows of baffle blocks, cast-in-place", "CY", conc_cy, "2.39"),
    ("Crest training walls / headwalls at each end of the 52 ft weir", "EA", 2.0, "2.40"),
]
cost_rows = []
for name, unit, qty, item in COST_LINES:
    price, punit, desc = U[item]
    cost_rows.append({"line": name, "unit": unit, "quantity": qty, "item": item,
                      "unit_price": price, "price_unit": punit, "extended": qty * price,
                      "price_basis": desc})
cost_total = sum(r["extended"] for r in cost_rows)
R["cost_lines"] = cost_rows
rec("apron_area_drawn", apron_sy_drawn, "SY", "15 ft x 20 ft detail")
rec("apron_area_adopted", apron_sy_adopted, "SY", "required length x adopted crest length")
rec("apron_area_increase", apron_sy_adopted - apron_sy_drawn, "SY", "increase in protected area")
rec("weir_crest_extension_area", weir_sy, "SY", "32 ft of added crest x 6 ft width")
rec("stilling_basin_mean_depth", mean_basin_depth, "ft", "0.75 x conjugate depth (tapers y2 at sill to 0.5 y2 at entry)")
rec("stilling_basin_excavation", excav_cy, "CY", "52 ft x 15 ft x mean depth")
rec("stilling_basin_concrete", conc_cy, "CY", "end sill 52 ft x 0.75 ft2 + 2 rows x 13 blocks x 1.0 cf")
rec("unit_cost_riprap", U["2.42"][0], "$/SY", "Clark County Uniform Unit Cost Schedule eff. 01/01/2026, item 2.42")
rec("unit_cost_grouted_riprap", U["2.43"][0], "$/SY", "same schedule, item 2.43")
rec("unit_cost_cip_concrete", U["2.39"][0], "$/CY", "same schedule, item 2.39")
rec("unit_cost_headwall", U["2.40"][0], "$/EA", "same schedule, item 2.40")
rec("unit_cost_basin_excavation", U["2.44"][0], "$/CY", "same schedule, item 2.44")
rec("cost_revision_total", cost_total, "$", "sum of the five priced lines, before mobilization/bond/contingency markups")
rec("cost_estimate_total", 5357000.0, "$", "DSR_Ph3_Engineers_Estimate.xlsx, Summary cell C18 (bond basis, 10/10/2026)")
rec("cost_estimate_section2", 1276934.0, "$", "same estimate, Summary cell C8 / Estimate cell F33 (Storm Drain and Detention)")
rec("cost_estimate_contingency", 150000.0, "$", "same estimate, Summary cell C17 (lump-sum contingency allowance)")
rec("cost_pct_of_contingency", cost_total / 150000.0 * 100.0, "%", "revision cost as a percentage of the estimate contingency")
rec("cost_pct_of_section2", cost_total / 1276934.0 * 100.0, "%", "revision cost as a percentage of Storm Drain and Detention")
rec("cost_pct_of_estimate", cost_total / 5357000.0 * 100.0, "%", "revision cost as a percentage of the bond basis")
rec("cost_within_contingency", bool(cost_total <= 150000.0), "-", "revision cost against the estimate contingency allowance")
rec("cost_contingency_remaining", 150000.0 - cost_total, "$",
    "estimate contingency less the revision cost (headroom remaining)")
rec("cost_cap_stated_in_task", 0.0, "$", "no cost cap is stated in the project record for this task; the controls used are the bond basis and its contingency")
rec("basin_cost_estimate_date", "10/10/2026", "-",
    "DSR_Ph3_Engineers_Estimate.xlsx (bond basis $5,357,000); items 2.42 (500 SY) and 2.45 only, no dedicated spillway line item")

# ----------------------------------------------------------------------------------
# 3. Dimensional / arithmetic self-checks
# ----------------------------------------------------------------------------------
checks = []
checks.append(("Storage table increments sum to the cumulative column at 2,857.91",
               abs(sum(r[2] for r in STORAGE_TABLE[1:8]) - 6.40) < 0.005,
               sum(r[2] for r in STORAGE_TABLE[1:8])))
checks.append(("Freeboard to top of berm equals 2,859.20 - 2,857.91",
               abs(fb_wsel_tob - 1.29) < 1e-9, fb_wsel_tob))
checks.append(("Head above crest plus crest offset equals freeboard to top of berm",
               abs(head_above_crest + fb_crest_wsel - fb_wsel_tob) < 1e-9,
               head_above_crest + fb_crest_wsel))
checks.append(("Drawn weir capacity is a discharge in cfs at H = 0.70 ft",
               q_cap_drawn > 0 and q_cap_drawn < 200, q_cap_drawn))
checks.append(("Adopted weir capacity exceeds the required 88.4 cfs",
               q_cap_adopt >= q_req, q_cap_adopt))
checks.append(("Adopted weir length fits within the 195 ft east berm",
               L_adopt < IN["basin_top_width_ns"]["value"], L_adopt))
checks.append(("Froude number at the apron is supercritical (jump exists)",
               Fr1 > 1.0, Fr1))
checks.append(("Conjugate depth exceeds the entry depth (a jump is required)",
               y2 > y1, y2 - y1))
checks.append(("Frustum storage at the 100-yr WSEL agrees with the C-9 table within 2%",
               abs(vol_geom_wsel - 6.40) / 6.40 < 0.02, vol_geom_wsel))
checks.append(("Phase 3 peak inflow exceeds the accepted shared-outfall allowance",
               q_req > IN["q_outfall_cap"]["value"], q_req - IN["q_outfall_cap"]["value"]))
R["checks"] = [{"check": c, "pass": bool(p), "value": v} for c, p, v in checks]

# ----------------------------------------------------------------------------------
# 4. Constraint-family register (one row per family) and its enumeration
# ----------------------------------------------------------------------------------
REGISTER = [
    dict(family="Design storms and rainfall depths",
         document="MDS Rev.1 (02/2022), accepted 02/28/2022",
         clause="Section 3.1 and Appendix A; restated Sheet C-1 General Note 3",
         requirement="100-yr 6-hr depth governs storm drain sizing; 100-yr 24-hr depth governs detention volume",
         value="2.38 / 3.18", units="in", items="2"),
    dict(family="Phase 3 detention allocation",
         document="MDS Rev.1 Table 4-1; CCRFCD acceptance letter 02/28/2022",
         clause="Table 4-1; letter 'Detention Allocations by Phase'",
         requirement="Phase 3 storage provided shall be at least the accepted allocation",
         value="6.4", units="ac-ft", items="3"),
    dict(family="Detention volume provided at the 100-yr water surface (storage table)",
         document="Phase 3 Improvement Plans, Sheet C-9",
         clause="Storage Summary Table; Basin Note 1",
         requirement="Volume between basin bottom 2,851.00 and 100-yr WSEL 2,857.91 equals the allocation",
         value="6.40", units="ac-ft", items="3"),
    dict(family="Basin freeboard to top of berm",
         document="Phase 3 Improvement Plans, Sheet C-9",
         clause="Basin Note 4 (states CCRFCD minimum 1.0 ft)",
         requirement="Freeboard 100-yr WSEL to top of berm not less than 1.0 ft",
         value="1.29 vs 1.00", units="ft", items="2"),
    dict(family="Emergency spillway crest elevation and freeboard reserve",
         document="Phase 3 Improvement Plans, Sheet C-9",
         clause="Detail - Emergency Spillway (Weir); Basin Note 5",
         requirement="Crest set above the 100-yr WSEL with the reserve tabulated",
         value="2858.50 / 0.59 / 0.70", units="ft", items="3"),
    dict(family="Emergency spillway weir geometry",
         document="Phase 3 Improvement Plans, Sheet C-9",
         clause="Detail - Emergency Spillway (Weir)",
         requirement="Broad-crested weir over compacted fill with articulated concrete block surface",
         value="20 / 6 / 0.70", units="ft", items="3"),
    dict(family="Emergency spillway discharge capacity",
         document="MDS Rev.1 Appendix C-2 and D-1/D-2",
         clause="Appendix C-2 (Phase 3 routed peak to basin); Appendix D-1/D-2",
         requirement="Spillway passes the design peak inflow with the principal outlet inoperable",
         value="88.4 / 41.5 / 35.14", units="cfs", items="3"),
    dict(family="Emergency spillway apron and erosion protection",
         document="Phase 3 Improvement Plans, Sheet C-9",
         clause="Detail - Emergency Spillway (Weir), downstream apron callout",
         requirement="Apron from the weir toe to natural grade, D50 = 12 in grouted rip-rap, per CC Standard Drawing SD-402",
         value="15 / 20 / 12 / 2853.00", units="ft / ft / in / ft", items="4"),
    dict(family="Basin outflow control (orifice plate and trash rack)",
         document="Phase 3 Improvement Plans, Sheet C-9",
         clause="Detail - Outlet Control Structure and Orifice Plate",
         requirement="12 in x 18 in orifice, centre 2,851.50, trash rack 6 in o.c.; 30 in RCP to the shared outfall stub",
         value="12 / 18 / 2851.50 / 30", units="in / in / ft / in", items="4"),
    dict(family="Shared outfall allowance (Q100 cap)",
         document="MDS Rev.1 Section 5.2; CCRFCD acceptance letter 02/28/2022",
         clause="Section 5.2; letter 'Shared Outfall Allowance'",
         requirement="100-yr peak discharge at the shared outfall shall not exceed the cap for the full 140 acres",
         value="78", units="cfs", items="3"),
    dict(family="Tributary area and impervious cover basis",
         document="MDS Rev.1 Table 4-1 and Section 3.3; Phase 3 Hydrology Worksheet",
         clause="Table 4-1; Hydrology Worksheet Tributary Area Breakdown note 5",
         requirement="Phase 3 tributary 40.0 ac at 42% impervious; the 42.05 ac SB sum includes half-width right-of-way",
         value="40.0 / 42 / 42.05 / 2.05", units="ac / % / ac / ac", items="4"),
    dict(family="Amendment trigger for the accepted master drainage study",
         document="MDS Rev.1 Section 7.3; CCRFCD acceptance letter 02/28/2022",
         clause="Section 7.3; letter 'Amendments'",
         requirement="Amendment required for changes to Table 4-1 allocations, the outfall allowance, tributary breakdown or phase boundaries",
         value="—", units="—", items="3"),
    dict(family="Detention basin side slopes",
         document="Phase 3 Improvement Plans, Sheets C-6 and C-9",
         clause="C-6 basin plan callouts; C-9 Sections A-A' and B-B'",
         requirement="Interior side slopes 4H:1V; exterior berm slopes 3H:1V",
         value="4 / 3", units="H:1V", items="2"),
    dict(family="Basin bottom drainage and drawdown",
         document="Phase 3 Improvement Plans, Sheet C-9",
         clause="Basin Note 6 (minimum longitudinal slope); Basin Note 7 (no standing water within 72 hours)",
         requirement="Basin bottom graded to the outlet at a minimum slope; no standing water 72 hours after a design event",
         value="0.5 / 72", units="% / hours", items="2"),
    dict(family="Basin maintenance access ramp",
         document="Phase 3 Improvement Plans, Sheets C-6 and C-9",
         clause="C-6 note 4 (H-20); C-9 Detail - Access Ramp",
         requirement="Ramp to support an H-20 vehicle, 15 ft wide at 6% grade, 6 in aggregate base",
         value="15 / 6 / 6", units="ft / % / in", items="3"),
    dict(family="Embankment and engineered fill compaction",
         document="Geotechnical report, Desert Sage Ranch",
         clause="Section 6.2 Site Preparation and Earthwork",
         requirement="Engineered fill in 8 in lifts, moisture-conditioned, compacted to 95% of ASTM D1557 maximum dry density",
         value="95 / 8", units="% / in", items="2"),
    dict(family="Detention facility ownership and maintenance",
         document="Phase 3 Improvement Plans, Sheet C-9",
         clause="Basin Note 3; Sheet C-6 note 3",
         requirement="Basin, outlet control, emergency spillway, ramp and maintenance path owned and maintained by the HOA",
         value="HOA", units="-", items="1"),
    dict(family="Storm drain hydraulic grade line freeboard and velocity",
         document="Phase 3 Storm Drain HGL worksheet (07/2026), Line A",
         clause="Inputs row 32 (freeboard criterion); HGL Summary rows 28-31",
         requirement="HGL below rim with 0.5 ft minimum; velocity not more than 15 fps",
         value="0.50 / 15", units="ft / fps", items="2"),
]
R["register"] = REGISTER
R["register_families"] = [r["family"] for r in REGISTER]
R["register_row_count"] = len(REGISTER)

# ----------------------------------------------------------------------------------
# 5. Write results
# ----------------------------------------------------------------------------------
OUT = {"job": "2201-03", "memo_date": "2026-10-31",
       "inputs": IN, "criteria": CRIT, "results": R,
       "storage_table": [{"el_ft": e, "area_sf": a, "inc_acft": di, "cum_acft": dc}
                         for e, a, di, dc in STORAGE_TABLE],
       "stated_crest_offsets": offset_errors,
       "sensitivity_required_capacity": sens}

with open("/filesystem/results.json", "w") as f:
    json.dump(OUT, f, indent=2)

with open("/filesystem/calc_report.txt", "w") as f:
    f.write("CALCULATION REPORT - Desert Sage Ranch Phase 3 - comment G-4 emergency spillway\n")
    f.write("Generated by calc_engine.py - all values reproduced by re-running this script\n\n")
    for k, v in R.items():
        if isinstance(v, dict) and "value" in v:
            f.write(f"{k:42s} {v['value']!s:>22} {v['units']:<14} {v.get('note','')}\n")
    f.write("\n-- required capacity sensitivity --\n")
    for s in sens:
        f.write(f"{s['basis_value']:70s} L_req = {s['L_required_ft']:.2f} ft  adequate = {s['drawing_adequate']}\n")
    f.write("\n-- gutter spread --\n")
    for s in spreads:
        f.write(f"grade {s['grade']*100:.1f}%: spread {s['spread_ft']:.2f} ft, half-street {s['pavement_half_street_ft']:.1f} ft\n")
    f.write("\n-- checks --\n")
    for c in R["checks"]:
        f.write(f"[{'PASS' if c['pass'] else 'FAIL'}] {c['check']} -> {c['value']}\n")
    f.write(f"\n-- constraint register: {len(REGISTER)} families, one row each --\n")
    for r in REGISTER:
        f.write(f"  {r['family']}\n")

print("results.json and calc_report.txt written")
print(f"freeboard to TOB {fb_wsel_tob:.2f} ft | crest offset {fb_crest_wsel:.2f} ft | head {head_above_crest:.2f} ft")
print(f"weir capacity drawn {q_cap_drawn:.2f} cfs vs required {q_req} cfs -> ratio {q_cap_drawn/q_req:.4f}")
print(f"L_required {L_req:.2f} ft -> adopt {L_adopt:.0f} ft -> capacity {q_cap_adopt:.2f} cfs")
print(f"apron: y1 {y1:.4f} ft, v1 {v1:.2f} fps, Fr1 {Fr1:.2f}, y2 {y2:.3f} ft, L_jump {L_jump:.2f} ft, L_req {L_apron_req:.2f} ft")
print(f"stone: allowable {v_allow:.2f} fps vs {v1:.2f} fps -> ratio {v1/v_allow:.2f}")
print(f"gutter spread @1% {spreads[1]['spread_ft']:.1f} ft vs 20 ft half-street")
print(f"all checks pass: {all(c['pass'] for c in R['checks'])}")
