#!/usr/bin/env python3
"""
calc_engine.py -- Desert Sage Ranch Phase 3, Job 2201-03
Emergency spillway (CCPW comment G-4) sizing and freeboard verification.

Single source of truth. Every number in the memo is read from
results.json written by this script. Re-run:  python3 calc_engine.py

All inputs are taken from the project record and carry a source tag.
U.S. customary units throughout (ft, cfs, fps, ac-ft, in).
No intermediate value is rounded; rounding happens only at formatting.
"""
import json
import math

G = 32.2  # ft/s^2

# ----------------------------------------------------------------------------
# INPUTS -- each with the record it comes from
# ----------------------------------------------------------------------------
IN = {
    # Sheet C-9, storage summary / cross-sections / weir detail
    "z_bottom": 2851.00,        # ft  basin bottom (C-9 storage table, p.16)
    "z_ws100": 2857.91,         # ft  100-yr WSEL (C-9 p.16; MDS App. D-2)
    "z_crest_asdrawn": 2858.50,  # ft  weir crest as drawn (C-9 p.17; C-6)
    "z_berm": 2859.20,          # ft  top of berm (C-9 p.16/17)
    "z_toe_grade": 2853.00,     # ft  natural grade beyond east berm (C-9 p.17)
    "weir_L_asdrawn": 20.0,     # ft  weir length along berm (C-9 p.17)
    "weir_W": 6.0,              # ft  crest width in flow direction (C-9 p.17)
    "apron_L": 15.0,            # ft  apron dimension in flow direction (C-9 p.17)
    "apron_W": 20.0,            # ft  apron dimension along berm (C-9 p.17)
    "apron_D50_in": 12.0,       # in  grouted riprap D50 (C-9 p.17)
    "slope_ext": 3.0,           # H:V exterior berm slope (C-9 p.17, C-6 p.11)
    "slope_int": 4.0,           # H:V interior side slope (C-9 p.17)
    # Master Drainage Study Rev 1 (Feb 2022), CCRFCD accepted 02/28/2022
    "q_in_100": 88.4,           # cfs Phase 3 routed peak inflow (MDS App. C-2 p.12)
    "q_out_ws100": 27.9,        # cfs routed outflow at 100-yr WSEL (MDS App. D-1 p.13)
    "q_out_crest": 41.5,        # cfs MDS App. D-2 outflow at 2,858.50 (p.13)
    "alloc_acft": 6.4,          # ac-ft Phase 3 allocation, Table 4-1 (p.6)
    "q_cap": 78.0,              # cfs shared-outfall Q100 cap, Section 5.2 (p.7)
    # Sheet C-9 storage summary table (elevation, contour area sf)
    "storage_table": [
        (2851.00, 29450.0), (2852.00, 32380.0), (2853.00, 35420.0),
        (2854.00, 38600.0), (2855.00, 41910.0), (2856.00, 45340.0),
        (2857.00, 48900.0), (2857.91, 52250.0), (2858.50, 54480.0),
        (2859.20, 57180.0),
    ],
    # criteria
    "cw": 3.0,                  # broad-crested weir coefficient, US customary
    "cw_low": 2.6,              # lower end of the broad-crested range (sensitivity)
    "fb_min": 1.0,              # ft  minimum freeboard to top of berm
    "K_rock": 0.86,             # Isbash turbulence coefficient, angular/quarry stone
    "Sg": 2.65,                 # specific gravity of stone
    "man_n": 0.013,             # Manning n, RCP (HGL worksheet Inputs)
    # adopted revision
    "L_adopt": 60.0,            # ft  revised weir length
    "z_berm_adopt": 2860.20,    # ft  revised top of east berm at the spillway
}
SQFT_PER_ACRE = 43560.0


def weir_q(cw, L, H):
    """Broad-crested weir, H in ft, returns cfs. H<=0 -> 0."""
    return 0.0 if H <= 0 else cw * L * H ** 1.5


def weir_H(cw, L, Q):
    """Head required on a broad-crested weir for discharge Q."""
    return (Q / (cw * L)) ** (2.0 / 3.0)


def storage_table_check(rows):
    """Average-end-area recomputation of the C-9 storage summary."""
    out = []
    cum = 0.0
    for i in range(1, len(rows)):
        (z0, a0), (z1, a1) = rows[i - 1], rows[i]
        inc_cf = 0.5 * (a0 + a1) * (z1 - z0)
        inc_af = inc_cf / SQFT_PER_ACRE
        cum += inc_af
        out.append({"from": z0, "to": z1, "dz": z1 - z0, "a_mean": 0.5 * (a0 + a1),
                    "inc_cf": inc_cf, "inc_af": inc_af, "cum_af": cum})
    return out


def normal_depth_trapz(Q, b, z, n, S):
    """Normal depth in a trapezoidal channel by bisection."""
    def q_of(y):
        A = b * y + z * y * y
        P = b + 2.0 * y * math.sqrt(1.0 + z * z)
        R = A / P
        return (1.486 / n) * A * R ** (2.0 / 3.0) * math.sqrt(S)
    lo, hi = 1e-4, 20.0
    for _ in range(300):
        mid = 0.5 * (lo + hi)
        if q_of(mid) < Q:
            lo = mid
        else:
            hi = mid
    y = 0.5 * (lo + hi)
    A = b * y + z * y * y
    P = b + 2.0 * y * math.sqrt(1.0 + z * z)
    R = A / P
    v = Q / A
    return {"y": y, "A": A, "P": P, "R": R, "V": v,
            "Fr": v / math.sqrt(G * y)}


R = {}

# ----------------------------------------------------------------------------
# 1. Geometry and dimension checks against C-9 as drawn
# ----------------------------------------------------------------------------
geom = {}
geom["freeboard_100"] = IN["z_berm"] - IN["z_ws100"]
geom["crest_above_ws100"] = IN["z_crest_asdrawn"] - IN["z_ws100"]
geom["berm_above_crest"] = IN["z_berm"] - IN["z_crest_asdrawn"]
geom["basin_depth"] = IN["z_berm"] - IN["z_bottom"]
geom["apron_drop"] = IN["z_crest_asdrawn"] - IN["z_toe_grade"]
geom["apron_slope_pct"] = 100.0 * geom["apron_drop"] / IN["apron_L"]
geom["apron_len_needed_3h1v"] = IN["slope_ext"] * geom["apron_drop"]
geom["apron_len_shortfall"] = geom["apron_len_needed_3h1v"] - IN["apron_L"]
geom["crest_flow_len_needed"] = IN["weir_W"] + geom["apron_len_needed_3h1v"]
geom["freeboard_100_check"] = geom["freeboard_100"] >= IN["fb_min"]
geom["detail_callout_above_ws_claimed"] = 0.71   # C-9 p.17 detail callout
geom["basin_note_above_ws_claimed"] = 0.60       # C-9 p.18 basin notes
geom["callout_error"] = geom["detail_callout_above_ws_claimed"] - geom["crest_above_ws100"]
R["geometry"] = geom

# ----------------------------------------------------------------------------
# 2. Stage-storage verification (C-9 storage summary, average end area)
# ----------------------------------------------------------------------------
st = storage_table_check(IN["storage_table"])
R["storage"] = {
    "rows": st,
    "cum_at_ws100": st[6]["cum_af"],
    "cum_at_crest": st[7]["cum_af"],
    "cum_at_berm": st[8]["cum_af"],
    "alloc": IN["alloc_acft"],
    "alloc_diff": st[6]["cum_af"] - IN["alloc_acft"],
    "residual_to_crest": st[7]["cum_af"] - st[6]["cum_af"],
    "residual_to_berm": st[8]["cum_af"] - st[6]["cum_af"],
    "excess_inflow_at_peak": IN["q_in_100"] - IN["q_out_ws100"],
}
R["storage"]["t_to_crest_s"] = R["storage"]["residual_to_crest"] * SQFT_PER_ACRE / R["storage"]["excess_inflow_at_peak"]
R["storage"]["t_to_berm_s"] = R["storage"]["residual_to_berm"] * SQFT_PER_ACRE / R["storage"]["excess_inflow_at_peak"]

# ----------------------------------------------------------------------------
# 3. Weir capacity, as drawn (L = 20 ft) and required
# ----------------------------------------------------------------------------
w = {}
L0 = IN["weir_L_asdrawn"]
H_toberm = IN["z_berm"] - IN["z_crest_asdrawn"]
w["H_max_asdrawn"] = H_toberm
w["Q_crest_at_berm_cw3"] = weir_q(IN["cw"], L0, H_toberm)
w["Q_crest_at_berm_cw2.6"] = weir_q(IN["cw_low"], L0, H_toberm)
w["Q_total_at_berm_cw3"] = w["Q_crest_at_berm_cw3"] + IN["q_out_crest"]
w["deficit_cw3"] = IN["q_in_100"] - w["Q_total_at_berm_cw3"]
w["deficit_frac_cw3"] = w["deficit_cw3"] / IN["q_in_100"]
# head needed, outlet blocked
w["H_req_L20_blocked_cw3"] = weir_H(IN["cw"], L0, IN["q_in_100"])
w["ws_req_L20_blocked_cw3"] = IN["z_crest_asdrawn"] + w["H_req_L20_blocked_cw3"]
w["overtop_L20_blocked_cw3"] = w["ws_req_L20_blocked_cw3"] - IN["z_berm"]
w["H_req_L20_blocked_cw2.6"] = weir_H(IN["cw_low"], L0, IN["q_in_100"])
w["ws_req_L20_blocked_cw2.6"] = IN["z_crest_asdrawn"] + w["H_req_L20_blocked_cw2.6"]
w["overtop_L20_blocked_cw2.6"] = w["ws_req_L20_blocked_cw2.6"] - IN["z_berm"]
# head needed, outlet credited at 41.5 cfs
w["Q_residual_credited"] = IN["q_in_100"] - IN["q_out_crest"]
w["H_req_L20_credited_cw3"] = weir_H(IN["cw"], L0, w["Q_residual_credited"])
w["ws_req_L20_credited_cw3"] = IN["z_crest_asdrawn"] + w["H_req_L20_credited_cw3"]
w["overtop_L20_credited_cw3"] = w["ws_req_L20_credited_cw3"] - IN["z_berm"]
# weir lengths that would be required at the available head of 0.70 ft
w["L_req_at_H070_cw3"] = IN["q_in_100"] / (IN["cw"] * H_toberm ** 1.5)
w["L_req_at_H070_cw2.6"] = IN["q_in_100"] / (IN["cw_low"] * H_toberm ** 1.5)
w["L_req_at_H070_credited_cw3"] = w["Q_residual_credited"] / (IN["cw"] * H_toberm ** 1.5)
# with the 1.0-ft freeboard criterion, the usable head at the crest as drawn
w["H_usable_with_fb"] = IN["z_berm"] - IN["fb_min"] - IN["z_crest_asdrawn"]
# capacity curve as drawn, H = 0.10 .. 0.70
w["curve_asdrawn"] = [{"H": round(h / 100.0, 2),
                       "Q_cw3": weir_q(IN["cw"], L0, h / 100.0),
                       "Q_cw2.6": weir_q(IN["cw_low"], L0, h / 100.0)}
                      for h in range(10, 75, 10)]

# Adopted revision: crest held at 2,858.50, L = 60 ft
La = IN["L_adopt"]
ad = {}
ad["L"] = La
ad["crest"] = IN["z_crest_asdrawn"]
ad["H_req_cw3"] = weir_H(IN["cw"], La, IN["q_in_100"])
ad["ws_cw3"] = ad["crest"] + ad["H_req_cw3"]
ad["H_req_cw2.6"] = weir_H(IN["cw_low"], La, IN["q_in_100"])
ad["ws_cw2.6"] = ad["crest"] + ad["H_req_cw2.6"]
ad["berm_req_cw3"] = ad["ws_cw3"] + IN["fb_min"]
ad["berm_req_cw2.6"] = ad["ws_cw2.6"] + IN["fb_min"]
ad["berm_req_governing"] = max(ad["berm_req_cw3"], ad["berm_req_cw2.6"])
ad["berm_adopt"] = IN["z_berm_adopt"]
ad["raise"] = IN["z_berm_adopt"] - IN["z_berm"]
ad["fb_at_ws_cw3"] = IN["z_berm_adopt"] - ad["ws_cw3"]
ad["fb_at_ws_cw2.6"] = IN["z_berm_adopt"] - ad["ws_cw2.6"]
ad["freeboard_100_adopt"] = IN["z_berm_adopt"] - IN["z_ws100"]
ad["crest_above_ws_adopt"] = ad["crest"] - IN["z_ws100"]
ad["berm_above_crest_adopt"] = IN["z_berm_adopt"] - ad["crest"]
ad["fill_height_new"] = IN["z_berm_adopt"] - IN["z_toe_grade"]
ad["fill_height_asdrawn"] = IN["z_berm"] - IN["z_toe_grade"]
ad["fill_increase"] = ad["fill_height_new"] - ad["fill_height_asdrawn"]
w["adopted"] = ad
R["weir"] = w

# ----------------------------------------------------------------------------
# 4. Downstream apron: velocity, rock size, stilling basin
# ----------------------------------------------------------------------------
ap = {}
q = IN["q_in_100"] / La                      # cfs/ft at the adopted weir length
ap["q_unit_adopted"] = q
ap["q_unit_asdrawn"] = IN["q_in_100"] / L0
ap["yc"] = (q * q / G) ** (1.0 / 3.0)        # critical depth at the crest
ap["vc"] = q / ap["yc"]
ap["drop_ws_to_grade"] = ad["ws_cw3"] - IN["z_toe_grade"]
ap["v_ideal"] = math.sqrt(2 * G * ap["drop_ws_to_grade"])
ap["v_design"] = math.sqrt(2 * G * 0.90 * ap["drop_ws_to_grade"])   # 10% loss allowance
ap["d50_req_ft"] = ap["v_design"] ** 2 / (2 * G * IN["K_rock"] ** 2 * (IN["Sg"] - 1))
ap["d50_req_in"] = ap["d50_req_ft"] * 12.0
ap["v_allow_12in"] = IN["K_rock"] * math.sqrt(2 * G * (IN["Sg"] - 1) * (IN["apron_D50_in"] / 12.0))
ap["v_ratio"] = ap["v_design"] / ap["v_allow_12in"]
ap["d50_req_asdrawn_ft"] = ap["v_design"] ** 2 / (2 * G * IN["K_rock"] ** 2 * (IN["Sg"] - 1))
ap["v_ideal_asdrawn"] = math.sqrt(2 * G * (IN["z_berm"] - IN["z_toe_grade"]))
# hydraulic jump / stilling basin (USBR)
y1 = q / ap["v_design"]
ap["y1"] = y1
ap["Fr1"] = ap["v_design"] / math.sqrt(G * y1)
ap["y2"] = (y1 / 2.0) * (math.sqrt(1.0 + 8.0 * ap["Fr1"] ** 2) - 1.0)
ap["basin_len_calc"] = 4.3 * ap["y2"]      # USBR Type III/IV basin length
ap["basin_len_adopt"] = 10.0
ap["basin_width_adopt"] = La
ap["basin_wall_h"] = 2.5
ap["basin_floor_t"] = 1.0
ap["sill_b"] = 1.5
ap["basin_floor_elev"] = IN["z_toe_grade"] - 0.5
ap["sill_height"] = 2.0
ap["drop_ws_to_basin_floor"] = ad["ws_cw3"] - ap["basin_floor_elev"]
ap["v_basin_entry"] = math.sqrt(2 * G * 0.90 * ap["drop_ws_to_basin_floor"])
ap["v_chute_exit"] = ap["v_design"]




# ----------------------------------------------------------------------------
# 5. Spillway return channel (adopted disposition: back to shared outfall)
# ----------------------------------------------------------------------------
ch = {}
run = 350.0                                  # ft, east berm to SW outfall corner
fall = IN["z_toe_grade"] - IN["z_bottom"]     # 2853.00 -> 2851.00
ch["length_assumed"] = run
ch["fall"] = fall
ch["slope"] = fall / run
ch["slope_pct"] = 100.0 * ch["slope"]
ch["b"] = 4.0
ch["z"] = 2.0
ch["n"] = 0.035
nd = normal_depth_trapz(IN["q_in_100"], ch["b"], ch["z"], ch["n"], ch["slope"])
ch.update({"y": nd["y"], "A": nd["A"], "P": nd["P"], "R": nd["R"],
           "V": nd["V"], "Fr": nd["Fr"]})
ch["d50_req_ft"] = nd["V"] ** 2 / (2 * G * IN["K_rock"] ** 2 * (IN["Sg"] - 1))
ch["d50_req_in"] = ch["d50_req_ft"] * 12.0
ch["d50_spec_in"] = 12.0   # schedule item 2.42, only riprap size published
R["return_channel"] = ch

# ----------------------------------------------------------------------------
# 6. Outfall pipe capacity flag (30-in RCP, 0.25% slope)
# ----------------------------------------------------------------------------
op = {}
d = 30.0 / 12.0
A = math.pi * d * d / 4.0
Rh = d / 4.0
op["diameter_in"] = 30.0
op["A"] = A
op["R"] = Rh
op["S_pct"] = 0.25
op["Q_full"] = (1.486 / IN["man_n"]) * A * Rh ** (2.0 / 3.0) * math.sqrt(0.0025)
op["Q_routed_100"] = IN["q_out_ws100"]
op["deficit"] = op["Q_routed_100"] - op["Q_full"]
R["outfall_pipe"] = op

# ----------------------------------------------------------------------------
# 4B. COST OF THE REVISION against the bonded estimate
#     Unit prices: Clark County Uniform Unit Cost Schedule, effective 01/01/2026
#     Baseline: Engineer's Estimate of Probable Cost dated 10/10/2026 (Rev 0)
# ----------------------------------------------------------------------------
c = {}
P = {"2.39": 1150.0,   # junction structure / cast-in-place concrete structure, per CY
     "2.42": 86.0,     # riprap D50 = 12 in on filter fabric, per SY
     "2.43": 128.0,    # grouted riprap D50 = 18 in, per SY
     "2.44": 9.75,     # detention basin excavation, unclassified, per CY
     "1.09": 8.75}     # embankment, on-site borrow, compacted, per CY
CF_PER_CY = 27.0
SF_PER_SY = 9.0

# quantities taken from the adopted geometry
weir_crest_sf = La * IN["weir_W"]
face_slope_len = IN["slope_ext"] * (IN["z_crest_asdrawn"] - IN["z_toe_grade"])
face_sf = La * face_slope_len
chute_cy = face_sf * (12.0 / 12.0) / CF_PER_CY          # 12-in concrete slab
basin_floor_cf = La * ap["basin_len_adopt"] * ap["basin_floor_t"] * (12.0 / 12.0) * (1.0 / 1.0)
basin_floor_cf = La * ap["basin_len_adopt"] * 1.0        # 12-in floor
basin_walls_cf = 2.0 * ap["basin_len_adopt"] * ap["basin_wall_h"] * 1.0
basin_sill_cf = La * ap["sill_height"] * ap["sill_b"]
basin_cy = (basin_floor_cf + basin_walls_cf + basin_sill_cf) / CF_PER_CY
basin_exc_cy = (La * ap["basin_len_adopt"] * (IN["z_toe_grade"] - ap["basin_floor_elev"])) / CF_PER_CY
ch_area = ch["A"]
ch_area_top = ch["b"] * (ch["y"] + 1.0) + ch["z"] * (ch["y"] + 1.0) ** 2
ch_exc_cy = 0.5 * (ch_area + ch_area_top) * ch["length_assumed"] / CF_PER_CY
ch_lining_sy = ch["P"] * ch["length_assumed"] / SF_PER_SY
berm_len = La + 20.0
berm_fill_cy = (berm_len * (12.0 * ad["raise"] + 2.0 * IN["slope_ext"] * ad["raise"] ** 2 / 2.0)) / CF_PER_CY
apron_sy = IN["apron_L"] * IN["apron_W"] / SF_PER_SY

lines = [
    ("Spillway crest surface — grouted riprap D50 = 18 in on geotextile (60 ft x 6 ft)",
     weir_crest_sf / SF_PER_SY, "SY", "2.43", P["2.43"], +1),
    ("Spillway chute slab — cast-in-place concrete, 12 in, on 3H:1V face "
     f"(60 ft x {face_slope_len:.2f} ft)", chute_cy, "CY", "2.39", P["2.39"], +1),
    ("Stilling basin — cast-in-place concrete floor, walls and end sill",
     basin_cy, "CY", "2.39", P["2.39"], +1),
    ("Stilling basin excavation", basin_exc_cy, "CY", "2.44", P["2.44"], +1),
    ("Return channel — riprap D50 = 12 in on filter fabric "
     f"({ch['b']:.0f} ft bottom, {ch['z']:.0f}H:1V, {ch['length_assumed']:.0f} ft)",
     ch_lining_sy, "SY", "2.42", P["2.42"], +1),
    ("Return channel excavation", ch_exc_cy, "CY", "2.44", P["2.44"], +1),
    ("East berm raise to 2,860.20 ft, engineered fill (compact 95% ASTM D1557)",
     berm_fill_cy, "CY", "1.09", P["1.09"], +1),
    ("Less: 15 ft x 20 ft grouted-riprap apron deleted from Detail 4",
     -apron_sy, "SY", "2.43", P["2.43"], -1),
]
rows, total = [], 0.0
for desc, qty, unit, item, price, sign in lines:
    ext = qty * price
    total += ext
    rows.append({"desc": desc, "qty": qty, "unit": unit, "item": item,
                 "price": price, "ext": ext})
c["rows"] = rows
c["net_delta"] = total
c["contingency"] = 150000.0          # Estimate Rev 0, item 11.03
c["bond_basis"] = 5357000.0          # Estimate Rev 0 grand total / tracker B-01
c["est_subtotal"] = 4856565.75       # Estimate Rev 0, Sections 1-8
c["est_allow"] = 500000.0            # Estimate Rev 0, Section 9
c["est_grand_unrounded"] = 5356565.75
c["headroom_to_rounded"] = c["bond_basis"] - c["est_grand_unrounded"]
c["within_contingency"] = total <= c["contingency"]
c["contingency_after"] = c["contingency"] - total
c["bond_unchanged"] = total <= c["contingency"]

# --- first pass (superseded): 6-ft/3H:1V channel, 12-ft basin, floor 1.5 ft below grade
fp = {}
nd2 = normal_depth_trapz(IN["q_in_100"], 6.0, 3.0, 0.035, ch["slope"])
fp["ch_y"] = nd2["y"]; fp["ch_P"] = nd2["P"]; fp["ch_A"] = nd2["A"]; fp["ch_V"] = nd2["V"]
fp["ch_lining_sy"] = nd2["P"] * ch["length_assumed"] / SF_PER_SY
top2 = 6.0 * (nd2["y"] + 1.0) + 3.0 * (nd2["y"] + 1.0) ** 2
fp["ch_exc_cy"] = 0.5 * (nd2["A"] + top2) * ch["length_assumed"] / CF_PER_CY
fp["basin_len"] = 12.0
fp["basin_floor"] = IN["z_toe_grade"] - 1.5
fp["basin_cy"] = (La * 12.0 * 1.0 + 2.0 * 12.0 * 2.5 * 1.0 + La * 2.0 * 1.5) / CF_PER_CY
fp["basin_exc_cy"] = (La * 12.0 * 1.5) / CF_PER_CY
fp["total"] = (weir_crest_sf / SF_PER_SY * P["2.43"] + chute_cy * P["2.39"]
               + fp["basin_cy"] * P["2.39"] + fp["basin_exc_cy"] * P["2.44"]
               + fp["ch_lining_sy"] * P["2.42"] + fp["ch_exc_cy"] * P["2.44"]
               + berm_fill_cy * P["1.09"] - apron_sy * P["2.43"])
fp["over_contingency"] = fp["total"] - c["contingency"]
c["first_pass"] = fp
R["cost"] = c

R["apron"] = ap

# ----------------------------------------------------------------------------
# 7. Amendment tests against MDS Rev 1 / CCRFCD acceptance letter
# ----------------------------------------------------------------------------
am = {
    "alloc_required": IN["alloc_acft"],
    "alloc_provided": R["storage"]["cum_at_ws100"],
    "alloc_ok": abs(R["storage"]["cum_at_ws100"] - IN["alloc_acft"]) < 0.05,
    "ws100_unchanged": True,
    "crest_unchanged": True,
    "outfall_cap": IN["q_cap"],
    "outfall_routed": IN["q_out_ws100"],
    "outfall_ok": IN["q_out_ws100"] <= IN["q_cap"],
}
R["amendment_tests"] = am

R["inputs"] = IN

with open("/filesystem/results.json", "w") as f:
    json.dump(R, f, indent=2)

# ---- console summary -------------------------------------------------------
def p(k, v, u=""):
    print(f"{k:52s} {v:>14.6g} {u}")

print("== GEOMETRY ==")
for k, v in geom.items():
    if isinstance(v, bool):
        print(f"{k:52s} {v}")
    else:
        p(k, v)
print("\n== STORAGE ==")
p("cum storage at 2,857.91 (ac-ft)", R["storage"]["cum_at_ws100"], "ac-ft")
p("allocation (ac-ft)", IN["alloc_acft"], "ac-ft")
p("diff", R["storage"]["alloc_diff"], "ac-ft")
p("cum at crest 2,858.50", R["storage"]["cum_at_crest"], "ac-ft")
p("cum at berm 2,859.20", R["storage"]["cum_at_berm"], "ac-ft")
p("residual to crest", R["storage"]["residual_to_crest"], "ac-ft")
p("residual to berm", R["storage"]["residual_to_berm"], "ac-ft")
p("t to crest", R["storage"]["t_to_crest_s"] / 60, "min")
p("t to berm", R["storage"]["t_to_berm_s"] / 60, "min")
print("\n== WEIR (as drawn) ==")
for k in ["H_max_asdrawn", "Q_crest_at_berm_cw3", "Q_crest_at_berm_cw2.6",
          "Q_total_at_berm_cw3", "deficit_cw3", "deficit_frac_cw3",
          "H_req_L20_blocked_cw3", "ws_req_L20_blocked_cw3", "overtop_L20_blocked_cw3",
          "H_req_L20_blocked_cw2.6", "ws_req_L20_blocked_cw2.6", "overtop_L20_blocked_cw2.6",
          "Q_residual_credited", "H_req_L20_credited_cw3", "ws_req_L20_credited_cw3",
          "overtop_L20_credited_cw3", "L_req_at_H070_cw3", "L_req_at_H070_cw2.6",
          "L_req_at_H070_credited_cw3", "H_usable_with_fb"]:
    p(k, w[k])
print("\n== WEIR (adopted L=60) ==")
for k, v in ad.items():
    p(k, v)
print("\n== APRON ==")
for k, v in ap.items():
    p(k, v)
print("\n== RETURN CHANNEL ==")
for k, v in ch.items():
    p(k, v)
print("\n== OUTFALL PIPE ==")
for k, v in op.items():
    p(k, v)
print("\n== AMENDMENT TESTS ==")
for k, v in am.items():
    print(f"{k:52s} {v}")
