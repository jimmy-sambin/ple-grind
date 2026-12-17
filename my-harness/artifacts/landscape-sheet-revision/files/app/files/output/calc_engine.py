#!/usr/bin/env python3
"""
calc_engine.py — Desert Sage Ranch Phase 3 (Job 2201-03)
Single authoritative calculation engine for the 10/31/2026 memo to Callaway
on the L-4 street-tree revision and the 11/30/2026 resubmittal.

Every number quoted in the memo / appendix is produced here and written to
results.json.  Nothing is typed into a deliverable by hand.

Sources for every input are cited inline as  [FILE :: location].

Run:  python3 calc_engine.py     ->  results.json (+ console table)
"""

import json, datetime as dt
from math import ceil

# ----------------------------------------------------------------------------
# 0. INPUTS  (all transcribed from project documents; see "sources" block)
# ----------------------------------------------------------------------------
IN = {}

# --- Street frontage & tree counts -------------------------------------------
# [DSR_Ph3_Landscape_L1-L4.pdf :: Sheet L-2 "Streetscape Frontage Summary"]
# [DSR_Ph3_Turf_Planting_Tabulation.xlsx :: tab "Frontage & Trees", rows 6-11]
IN["frontage"] = [
    # name, lf, trees shown as of 08/21/2026 issue
    ("Windmill Ln., Phase 3 frontage (landscape-strip side)", 2560, 34),
    ("Phase 3 interior collector (both sides)", 1180, 16),
    ("Rainbow Blvd. entry frontage (east side)", 420, 8),
]
# [DSR_Ph3_Turf_Planting_Tabulation.xlsx :: Frontage & Trees, note to row 6:
#  "Balance of the 2,640 ft south boundary abuts the detention parcel"]
IN["windmill_alt_lf"] = 2640
# [CP-PW-GM-2025-04 Shade and Canopy Guidance §2, quoting Title 30 sec.
#  30.64.030(k): "medium canopy trees, one (1) per twenty (20) linear feet"]
IN["lf_per_tree"] = 20
# [CC-PW first-round comment L-4 dated 10/09/2026: "208 trees are required;
#  58 trees are shown"]
IN["ccpw_required_trees"] = 208
# [L-1 plant schedule, street tree sub-species: CHL 18 / PAR 22 / PBR 18]
IN["street_species_shown"] = {"CHL": 18, "PAR": 22, "PBR": 18}
# [L-1 plant schedule / L-4: PIE 6 (entry monument); L-3: ULP 10 (park)]
IN["other_trees"] = {"PIE_entry_monument": 6, "ULP_park_interior": 10}

# --- Irrigation demand rates -------------------------------------------------
# [DSR_Irrigation_Demand_Worksheet.xlsx :: "Inputs & Rates" rows 20-23 and
#  conversion notes rows 26-31]
IN["rate_turf_ft_per_yr"] = 5.5          # spray-irrigated turf, ft/yr
IN["rate_drip_ft_per_yr"] = 1.0          # drip desert planting, ft/yr
IN["gal_per_tree_yr"] = 2000             # point-source drip per tree, gal/yr
IN["sf_per_acre"] = 43560
IN["gal_per_acft"] = 325851
IN["turf_sf"] = 18400                    # [L-3 turf label; Tabulation row 22]
IN["drip_sf"] = 22200                    # [Tabulation row 23; Demand tab 3]
IN["trees_as_submitted"] = 74            # [Demand tab Trees row 9]

# --- Engineer's estimate / bond basis ---------------------------------------
# [DSR_Ph3_Engineers_Estimate.xlsx :: Estimate sheet, Section 6]
IN["est"] = {
    "7.09_tree_24in_box_ea": (64, 485.00),      # qty, unit price
    "7.10_tree_36in_box_ea": (10, 1150.00),
    "7.16_functional_turf_sod_sf": (18400, 2.15),
    "7.02_dg_surfacing_sf": (65000, 1.15),
    "7.41_drip_tubing_sf": (55000, 0.65),
    "7.42_pointsource_emitter_ea": (750, 12.50),
}
IN["est_landscape_subtotal"] = 257165.0      # Estimate row 115
IN["est_irrigation_subtotal"] = 131990.0     # Estimate row 134
IN["est_field_adj"] = 185.0                  # Estimate row 138 (7.99)
IN["est_section6_subtotal"] = 389340.0       # Estimate row 140
IN["est_construction_subtotal"] = 4856565.75 # Estimate row 182
IN["est_allowances"] = 500000.0              # Estimate rows 186-187 (lump sums)
IN["est_grand_total"] = 5357000.0            # Estimate row 193
# [CC Unit Cost Schedule, effective 01/01/2026, Section 7 notes (a) and (b)]

# --- Resubmittal-phase budget ------------------------------------------------
# [DSR_Ph3_Resubmittal_Tracker.xlsx :: tab "Budget" rows 6-14]
IN["budget"] = {
    "B-02": 58400, "B-03": 18700, "B-04": 14300, "B-05": 6500,
    "B-06": 4200, "B-07": 650, "B-08": 12000, "B-09": 2200,
}
IN["contingency_pct"] = 0.10   # B-10 = 10% of B-02 through B-09

# --- Key dates ---------------------------------------------------------------
D = dt.date
IN["dates"] = {
    "anchor_today": D(2026, 10, 31),
    "ccpw_comments": D(2026, 10, 9),
    "resubmittal_target": D(2026, 11, 30),
    "recordation_target": D(2026, 12, 18),
    "internal_complete": D(2026, 11, 22),
    # [Ph1/2 Final Map, Bk 175 Pg 60, Instr. 20241223-0004421, recorded
    #  12/23/2024 -> NRS 278.360: successive map within 2 years]
    "prior_map_recorded": D(2024, 12, 23),
    "turf_deadline": D(2026, 12, 31),
    "title_report_effective": D(2026, 7, 1),
    "title_report_expires": D(2027, 1, 1),
    "ccwrd_expired": D(2026, 9, 30),
    "lvvwd_expires": D(2028, 7, 22),
    "tab_1118": D(2026, 11, 18),
    "tab_1216": D(2026, 12, 16),
    "tab_app_deadline_1118": D(2026, 10, 28),
    "tab_app_deadline_1216": D(2026, 11, 25),
}
# County observed holidays inside the window (business-day arithmetic)
IN["holidays"] = [D(2026, 11, 11), D(2026, 11, 26), D(2026, 11, 27),
                  D(2026, 12, 25), D(2027, 1, 1)]
IN["second_round_bd"] = 20   # [CC-PW 10/09/2026 letter, Resubmittal
                             #  Instructions: "generally completed within
                             #  twenty (20) business days of receipt"]

# --- Tracker status counts ---------------------------------------------------
# [Tracker tab "Comment Response Log" rows 5-34]
IN["comment_status"] = {
    "In progress": 17, "Open": 10, "Pending client": 3,
}

# ----------------------------------------------------------------------------
# 1. Helpers
# ----------------------------------------------------------------------------
def add_business_days(start, n, holidays):
    d, k = start, 0
    while k < n:
        d += dt.timedelta(days=1)
        if d.weekday() < 5 and d not in holidays:
            k += 1
    return d

def acft_from_cuft(cuft):
    return cuft / IN["sf_per_acre"]

def acft_from_gal(gal):
    return gal / IN["gal_per_acft"]

def r(x, n=2):
    return round(x + 1e-12, n)

OUT = {}

# ----------------------------------------------------------------------------
# 2. L-4 street tree compliance check
# ----------------------------------------------------------------------------
tree = {}
segs = []
for name, lf, shown in IN["frontage"]:
    req = ceil(lf / IN["lf_per_tree"])          # fractional lengths round up
    segs.append({"segment": name, "lf": lf, "required": req, "shown": shown,
                 "deficit": req - shown})
tot_lf = sum(s["lf"] for s in segs)
tot_req = sum(s["required"] for s in segs)
tot_shown = sum(s["shown"] for s in segs)
tree["segments"] = segs
tree["total_lf"] = tot_lf
tree["required"] = tot_req
tree["required_check_vs_ccpw"] = tot_req - IN["ccpw_required_trees"]
tree["shown"] = tot_shown
tree["deficit"] = tot_req - tot_shown
tree["pct_increase"] = r(100 * (tot_req - tot_shown) / tot_shown, 1)
tree["ratio_required_to_shown"] = r(tot_req / tot_shown, 3)
# rounding-up check (guidance §2 rounds each frontage up)
tree["rounding_effect"] = tot_req - int(tot_lf / IN["lf_per_tree"])
# Windmill 2,640 ft alternative basis (tabulation note)
alt_lf = IN["windmill_alt_lf"] + 1180 + 420
tree["alt_windmill_2640"] = {
    "total_lf": alt_lf,
    "required": ceil(IN["windmill_alt_lf"] / 20) + ceil(1180 / 20) + ceil(420 / 20),
}
tree["alt_windmill_2640"]["delta_vs_4160"] = (
    tree["alt_windmill_2640"]["required"] - tot_req)
# per-20-lf sensitivity
tree["trees_per_20lf"] = 1 / IN["lf_per_tree"] * 20
# revised species split if the alternating pattern is carried forward evenly
per_species = divmod(tot_req, 3)
tree["revised_species_split_even"] = {
    "even_share": per_species[0], "remainder": per_species[1],
    "illustrative": {"CHL": per_species[0] + per_species[1],
                     "PAR": per_species[0], "PBR": per_species[0]},
}
tree["total_trees_on_project_now"] = tot_shown + sum(IN["other_trees"].values())
tree["total_trees_on_project_revised"] = tot_req + sum(IN["other_trees"].values())
tree["lf_per_tree_shown_now"] = r(tot_lf / tot_shown, 1)
OUT["tree_compliance"] = tree

# ----------------------------------------------------------------------------
# 3. Irrigation demand scenarios
# ----------------------------------------------------------------------------
def demand(turf_sf, drip_sf, n_trees):
    turf_cuft = turf_sf * IN["rate_turf_ft_per_yr"]
    drip_cuft = drip_sf * IN["rate_drip_ft_per_yr"]
    tree_gal = n_trees * IN["gal_per_tree_yr"]
    a_turf, a_drip, a_tree = (acft_from_cuft(turf_cuft), acft_from_cuft(drip_cuft),
                              acft_from_gal(tree_gal))
    return {"turf_sf": turf_sf, "drip_sf": drip_sf, "trees": n_trees,
            "turf_acft": a_turf, "drip_acft": a_drip, "tree_acft": a_tree,
            "total_acft": a_turf + a_drip + a_tree,
            "tree_gal": tree_gal, "planted_sf": turf_sf + drip_sf}

n_street_req = tot_req
n_all_req = n_street_req + sum(IN["other_trees"].values())
scen = {}
scen["S1_as_submitted_08212026"] = demand(IN["turf_sf"], IN["drip_sf"],
                                          IN["trees_as_submitted"])
scen["S2_208_street_trees_turf_retained"] = demand(IN["turf_sf"], IN["drip_sf"],
                                                   n_all_req)
scen["S3_208_street_trees_turf_converted_to_drip"] = demand(
    0, IN["drip_sf"] + IN["turf_sf"], n_all_req)
for k in scen:
    scen[k] = {kk: (r(vv, 4) if isinstance(vv, float) else vv)
               for kk, vv in scen[k].items()}
scen["S1_as_submitted_08212026"]["matches_worksheet_3p28"] = (
    abs(scen["S1_as_submitted_08212026"]["total_acft"] - 3.28) < 0.02)
scen["S1_as_submitted_08212026"]["worksheet_reported_acft"] = 3.28
d_trees_only = (scen["S2_208_street_trees_turf_retained"]["total_acft"]
                - scen["S1_as_submitted_08212026"]["total_acft"])
d_convert = (scen["S3_208_street_trees_turf_converted_to_drip"]["total_acft"]
             - scen["S2_208_street_trees_turf_retained"]["total_acft"])
marginal_trees = {"n_added": tree["deficit"],
                  "gal_per_yr": tree["deficit"] * IN["gal_per_tree_yr"],
                  "acft_per_yr": acft_from_gal(tree["deficit"] * IN["gal_per_tree_yr"])}
OUT["irrigation"] = {
    "scenarios": scen,
    "delta_S2_vs_S1_acft": r(d_trees_only, 3),
    "delta_S2_vs_S1_pct": r(100 * d_trees_only
                            / scen["S1_as_submitted_08212026"]["total_acft"], 1),
    "delta_S3_vs_S2_acft": r(d_convert, 3),
    "marginal_cost_of_street_trees": {k: r(v, 4) if isinstance(v, float) else v
                                      for k, v in marginal_trees.items()},
    "rates_cited": {
        "turf": "5.5 ft/yr spray (DSR_Irrigation_Demand_Worksheet, Inputs & Rates row 21)",
        "drip": "1.0 ft/yr drip (row 22)",
        "tree": "2,000 gal/tree/yr (row 23)",
        "conversions": "row 26-31 (43,560 sf/ac; 325,851 gal/ac-ft)",
    },
}

# ----------------------------------------------------------------------------
# 4. Engineer's estimate / bond basis impact
# ----------------------------------------------------------------------------
est = {}
e = IN["est"]
trees_revised = n_street_req + IN["other_trees"]["PIE_entry_monument"]  # 208 street + 6 entry = 214 (item 7.09; park 36-in trees are item 7.10)
d_tree_qty = trees_revised - e["7.09_tree_24in_box_ea"][0]
d_tree_cost = d_tree_qty * e["7.09_tree_24in_box_ea"][1]
d_emit_qty = tree["deficit"]                   # one point-source assembly per tree
d_emit_cost = d_emit_qty * e["7.42_pointsource_emitter_ea"][1]
sod_cost = e["7.16_functional_turf_sod_sf"][0] * e["7.16_functional_turf_sod_sf"][1]
dg_cost_new = IN["turf_sf"] * e["7.02_dg_surfacing_sf"][1]
est["tree_qty_now"] = e["7.09_tree_24in_box_ea"][0]
est["tree_qty_revised"] = trees_revised
est["d_tree_qty"] = d_tree_qty
est["d_tree_cost"] = d_tree_cost
est["d_emitter_qty"] = d_emit_qty
est["d_emitter_cost"] = d_emit_cost
est["sod_line_7_16_cost"] = sod_cost
est["d_dg_cost_if_converted"] = dg_cost_new

def bond_total(section6_delta):
    cons = IN["est_construction_subtotal"] + section6_delta
    pre = cons + IN["est_allowances"]
    return ceil(pre / 1000.0) * 1000.0, cons, pre

# Scenario A' — playground turf retained (functional), playground amenities ADD
dA = d_tree_cost + d_emit_cost
totA, consA, preA = bond_total(dA)
# Scenario B' — turf converted to drip-irrigated desert planting
dB = d_tree_cost + d_emit_cost - sod_cost + dg_cost_new
totB, consB, preB = bond_total(dB)
# Scenario C — trees only, sod line left in (NOT admissible under Sched. 7(a))
dC = dA
totC, consC, preC = bond_total(dC)

est["scenario_A_playground_turf"] = {
    "label": "A - playground amenities reinstated; turf qualifies as functional",
    "section6_delta": r(dA, 2), "construction_subtotal": r(consA, 2),
    "pre_round": r(preA, 2), "bond_total": totA,
    "bond_delta_vs_5357000": totA - IN["est_grand_total"],
    "open_allowance": "playground equipment & safety surfacing - not in the "
                      "Uniform Unit Cost Schedule; alternate unit price under "
                      "Sched. sec. 12.04 to be added by Kessler",
}
est["scenario_B_turf_converted"] = {
    "label": "B - 18,400 sf turf converted to drip-irrigated desert planting",
    "section6_delta": r(dB, 2), "construction_subtotal": r(consB, 2),
    "pre_round": r(preB, 2), "bond_total": totB,
    "bond_delta_vs_5357000": totB - IN["est_grand_total"],
    "note": "DG area added at item 7.02; plant material in the converted area "
            "pending Ocotillo take-off",
}
est["scenario_C_trees_only_not_admissible"] = {
    "label": "C - trees only, 18,400 sf sod line retained as submitted",
    "section6_delta": r(dC, 2), "construction_subtotal": r(consC, 2),
    "pre_round": r(preC, 2), "bond_total": totC,
    "bond_delta_vs_5357000": totC - IN["est_grand_total"],
    "admissible": False,
    "reason": "Unit Cost Schedule Section 7 note (a): nonfunctional turf shall "
              "not be included in the engineer's estimate for bonding",
}
# per-tree cost as an aid to the client
est["cost_per_required_street_tree"] = e["7.09_tree_24in_box_ea"][1]
est["hoa_conversion_quote_per_sf"] = 2.85     # [HOA letter 10/17/2026]
est["hoa_conversion_quote_total"] = IN["turf_sf"] * 2.85
OUT["estimate"] = est

# ----------------------------------------------------------------------------
# 5. Schedule clock
# ----------------------------------------------------------------------------
dr = IN["dates"]
sched = {}
# statutory presentation deadline: 2 years after preceding map recorded
sched["prior_map_recorded"] = str(dr["prior_map_recorded"])
sched["successive_map_deadline"] = str(dt.date(dr["prior_map_recorded"].year + 2,
                                              dr["prior_map_recorded"].month,
                                              dr["prior_map_recorded"].day))
sched["recordation_target"] = str(dr["recordation_target"])
sched["margin_recordation_to_statute_days"] = (
    D(2026, 12, 23) - dr["recordation_target"]).days
sched["resubmittal_target"] = str(dr["resubmittal_target"])
for key, d0 in [("resub_11_13", D(2026, 11, 13)),
                ("resub_11_20", D(2026, 11, 20)),
                ("resub_11_30", D(2026, 11, 30))]:
    fin = add_business_days(d0, IN["second_round_bd"], IN["holidays"])
    sched[key] = {
        "resubmittal": str(d0),
        "second_round_complete_20bd": str(fin),
        "business_days_until_1223": sum(
            1 for i in range((D(2026, 12, 23) - d0).days + 1)
            if (d0 + dt.timedelta(days=i)).weekday() < 5
            and (d0 + dt.timedelta(days=i)) not in IN["holidays"]),
        "days_between_resub_and_recordation_target": (
            dr["recordation_target"] - d0).days,
    }
sched["calendar_days_resub_to_recordation_target"] = (
    dr["recordation_target"] - dr["resubmittal_target"]).days
sched["business_days_resub_to_recordation_target"] = sum(
    1 for i in range(1, (dr["recordation_target"] - dr["resubmittal_target"]).days + 1)
    if (dr["resubmittal_target"] + dt.timedelta(days=i)).weekday() < 5
    and (dr["resubmittal_target"] + dt.timedelta(days=i)) not in IN["holidays"])
# TAB windows
sched["tab_1118_app_deadline"] = str(dr["tab_app_deadline_1118"])
sched["tab_1118_deadline_passed_by_days"] = (dr["anchor_today"]
                                            - dr["tab_app_deadline_1118"]).days
sched["tab_1216_app_deadline"] = str(dr["tab_app_deadline_1216"])
sched["tab_1216_app_deadline_days_available"] = (dr["tab_app_deadline_1216"]
                                                 - dr["anchor_today"]).days
sched["tab_1216_meeting"] = str(dr["tab_1216"])
sched["days_tab1216_to_statute"] = (D(2026, 12, 23) - dr["tab_1216"]).days
# utility / title currency
sched["ccwrd_expired"] = str(dr["ccwrd_expired"])
sched["ccwrd_days_lapsed_at_memo"] = (dr["anchor_today"] - dr["ccwrd_expired"]).days
sched["lvvwd_expires"] = str(dr["lvvwd_expires"])
sched["title_report_expires"] = str(dr["title_report_expires"])
sched["title_report_current_at_resubmittal"] = (
    dr["resubmittal_target"] < dr["title_report_expires"])
sched["turf_deadline"] = str(dr["turf_deadline"])
OUT["schedule"] = sched

# ----------------------------------------------------------------------------
# 6. Package status and resubmittal-phase budget
# ----------------------------------------------------------------------------
pkg = {"comments_total": 30, "status_counts": IN["comment_status"]}
pkg["pct_not_started_or_client"] = r(
    100 * (IN["comment_status"]["Open"] + IN["comment_status"]["Pending client"])
    / 30, 1)
pkg["landscape_items"] = ["L-1", "L-2", "L-3", "L-4", "L-5", "L-6"]
pkg["landscape_open_or_client"] = ["L-2", "L-3", "L-4"]
b = IN["budget"]
sub = sum(b.values())
cont = sub * IN["contingency_pct"]
pkg["budget"] = {"lines": b, "B-02_to_B-09_subtotal": sub,
                 "B-10_contingency_exact": r(cont, 2),
                 "B-10_contingency_rounded": round(cont),
                 "total_resubmittal_phase": r(sub + cont, 2),
                 "note": "Tracker tab 3 rows 16-17 are blank; computed per the "
                         "B-10 formula '10% of B-02 through B-09'."}
OUT["package"] = pkg

# ----------------------------------------------------------------------------
# 7. Constraint register (one row per constraint family)
# ----------------------------------------------------------------------------
from constraint_register import FAMILIES as _FAMILIES
OUT["constraint_register"] = _FAMILIES

# ----------------------------------------------------------------------------
# 8. Source register (file, location, what was taken)
# ----------------------------------------------------------------------------
OUT["sources"] = [
    ("Correspondence/Agency/CC-PW_1stReview_Comments_10092026.pdf",
     "General Comments L-1..L-6, A-3, A-6, Resubmittal Instructions",
     "landscape comments, 4,160 lf / 208 / 58, 20-business-day second round"),
    ("Reference/CC_Shade_Canopy_Guidance.pdf (CP-PW-GM-2025-04, Mar 2025)",
     "sec. 2, 3, 4, 5, 6",
     "1 tree per 20 lf medium canopy citing sec. 30.64.030(k); measurement rule; "
     "30% shade coverage exhibit; Alternative Standards sec. 30.64.050"),
    ("Reference/FunctionalTurf_Compliance_Bulletin.pdf (WRC-2024-07, Q4 2024)",
     "sec. 1, 2, 3.1, 3.2, 4, 5",
     "lot-based carve-out; HOA common area subject; functional turf tests; "
     "12/31/2026 deadline"),
    ("Design-Drafting/Landscape/DSR_Ph3_Landscape_L1-L4.pdf",
     "L-1 notes 2/6/7/12, plant schedule, compliance note; L-2 frontage "
     "summary, sections A-C; L-3 turf label and park counts; L-4 entry counts",
     "frontage 4,160 lf / 58 trees; 18,400 sf turf; compliance note text; "
     "unsigned seal blocks"),
    ("Design-Drafting/Landscape/DSR_Ph3_Turf_Planting_Tabulation.xlsx",
     "tabs 'Common Area Areas' and 'Frontage & Trees'",
     "areas, 2,640 ft note, species distribution, Phase 1/2 comparison"),
    ("Reports-Studies/DSR_Irrigation_Demand_Worksheet.xlsx",
     "Inputs & Rates rows 20-31; Trees tab; SUMMARY",
     "5.5 / 1.0 ft per yr; 2,000 gal per tree per yr; 3.28 ac-ft/yr baseline"),
    ("Reports-Studies/DSR_Ph3_Water_Budget.xlsx", "Hydrozones, Totals",
     "HZ-1 2.32, HZ-2 0.51, HZ-3 0.45 ac-ft/yr"),
    ("Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx",
     "Estimate Section 6 items 7.02/7.09/7.16/7.41/7.42; rows 172-193",
     "quantities, unit prices, $5,357,000 bond basis"),
    ("Cost Estimates/CC_Unit_Cost_Schedule.pdf (eff. 01/01/2026)",
     "Section 7 notes (a) and (b); items 7.02, 7.09, 7.16, 7.41, 7.42; sec. 12.02",
     "unit prices, turf exclusion, 24-inch box minimum, rounding rule"),
    ("Correspondence/DSR_Ph3_Resubmittal_Tracker.xlsx",
     "tabs Comment Response Log, Milestones, Budget, Outstanding Items",
     "30 comments and status, milestone dates, B-02..B-10, items 1-10"),
    ("Correspondence/Agency/TM-22-500041_Conditions_of_Approval_03142022.pdf",
     "Statutory Presentation Requirements; Conditions 7, 14, 17, 21, 22",
     "NRS 278.360 quoted text; design-review hearing condition; utility "
     "currency conditions"),
    ("Correspondence/Agency/DSR_ExtensionOfTime_request_and_response.pdf",
     "Part 2 sec. 1-4",
     "extension only after the period expires; 10/28/2024 application "
     "declined as premature; first-map clock satisfied"),
    ("Design-Drafting/Survey/DSR_Ph1-2_FinalMap_recorded_12232024.pdf",
     "Sheet 1 recorder's note",
     "recorded 12/23/2024, Book 175 Page 60, Instr. 20241223-0004421"),
    ("Correspondence/Agency/RE_DSR_tentative_map_status_thread.eml",
     "Marchetti 10/16/2026", "operative document is the 03/14/2022 approval "
     "letter; staff email is not an extension; she requires the recording "
     "reference in writing"),
    ("Correspondence/Client/Title_officer_map_runway.eml", "26 Oct 2026",
     "title officer's 03/14/2028 view (not supported by the approval letter)"),
    ("Correspondence/Client/Nokes_redline_and_resubmit.eml", "22 Oct 2026",
     "client direction: clerical redline, no TAB agenda time, 11/30 target"),
    ("Correspondence/Client/Callaway_counsel_turf_exemption.eml",
     "20 Oct 2026", "counsel's AB 356 position on a zoning/project basis"),
    ("Correspondence/Client/DSR_HOA_park_landscape_letter.pdf", "17 Oct 2026",
     "HOA amenity request; $2.85/sf conversion pricing; 11/18 TAB attendance"),
    ("Correspondence/Agency/WillServe_Water_07222026.pdf", "Validity",
     "expires 07/22/2028"),
    ("Correspondence/Agency/SewerCapacity_Confirmation_09302025.pdf", "para. 3",
     "expired 09/30/2026; renewal required"),
    ("Meeting Notes/EnterpriseTAB_Calendar_Agenda.pdf", "sec. 1, sec. 3",
     "11/18 and 12/16 meetings; 21-day application deadline"),
    ("Design-Drafting/Landscape/DSR_Ph1-2_Landscape_APPROVED_2022.pdf",
     "L-1 compliance note; plant schedule",
     "approved 2022 precedent: 4,200 sf functional playground turf, 140 "
     "street trees"),
    ("Design-Drafting/Survey/DSR_Ph3_FinalMap_FM-26-100290_checkprint.pdf",
     "Sheets 1-4", "Parcel D park / Parcel E detention; 20-ft dry utility "
     "easement; 10-ft PUE in front of all lots"),
    ("Design-Drafting/Phase 3/DSR_Ph3_QAQC_Checklist.xlsx", "Tab 2 notes",
     "unsigned seal convention on review submittals (internal)"),
]

# ----------------------------------------------------------------------------
# 9. Write results
# ----------------------------------------------------------------------------
if __name__ == "__main__":
    with open("results.json", "w") as f:
        json.dump(OUT, f, indent=2, default=str)

    print("=" * 78)
    print("L-4 STREET TREE CHECK")
    print("=" * 78)
    for s in OUT["tree_compliance"]["segments"]:
        print(f"  {s['segment'][:52]:54s} {s['lf']:5d} lf  req {s['required']:3d}"
              f"  shown {s['shown']:3d}  deficit {s['deficit']:3d}")
    t = OUT["tree_compliance"]
    print(f"  TOTAL {t['total_lf']} lf -> required {t['required']} "
          f"(CC-PW states {IN['ccpw_required_trees']}, delta "
          f"{t['required_check_vs_ccpw']}); shown {t['shown']}; "
          f"deficit {t['deficit']} (+{t['pct_increase']}%)")
    print(f"  alt basis if Windmill is 2,640 lf: {t['alt_windmill_2640']}")
    print("=" * 78)
    print("IRRIGATION DEMAND SCENARIOS (ac-ft/yr)")
    print("=" * 78)
    for k, v in OUT["irrigation"]["scenarios"].items():
        print(f"  {k:44s} {v['total_acft']:6.3f}  "
              f"(turf {v['turf_acft']:.3f} drip {v['drip_acft']:.3f} "
              f"trees {v['tree_acft']:.3f})")
    print("=" * 78)
    print("BOND BASIS")
    print("=" * 78)
    for k in ("scenario_A_playground_turf", "scenario_B_turf_converted",
              "scenario_C_trees_only_not_admissible"):
        v = OUT["estimate"][k]
        print(f"  {k:38s} sec6 delta {v['section6_delta']:>10,.2f}  "
              f"bond {v['bond_total']:>12,.0f}  "
              f"delta {v['bond_delta_vs_5357000']:>+11,.0f}")
    print("=" * 78)
    print("SCHEDULE")
    print("=" * 78)
    s = OUT["schedule"]
    for k in ("resub_11_13", "resub_11_20", "resub_11_30"):
        v = s[k]
        print(f"  resub {v['resubmittal']} -> 20 bd complete "
              f"{v['second_round_complete_20bd']}; business days to "
              f"12/23/2026 = {v['business_days_until_1223']}")
    print(f"  statutory successive-map deadline: {s['successive_map_deadline']}")
    print(f"  12/18 target margin to statute: {s['margin_recordation_to_statute_days']} days")
    print(f"  business days from 11/30 to 12/18: "
          f"{s['business_days_resub_to_recordation_target']}")
    print(f"  TAB 11/18 application deadline {s['tab_1118_app_deadline']} "
          f"(passed by {s['tab_1118_deadline_passed_by_days']} days); "
          f"12/16 deadline {s['tab_1216_app_deadline']} "
          f"({s['tab_1216_app_deadline_days_available']} days available)")
    print(f"  CCWRD lapsed {s['ccwrd_days_lapsed_at_memo']} days; "
          f"LVVWD to {s['lvvwd_expires']}; title to {s['title_report_expires']}")
    print(f"  budget: B-02..B-09 = {OUT['package']['budget']['B-02_to_B-09_subtotal']:,}"
          f"; B-10 = {OUT['package']['budget']['B-10_contingency_exact']:,.2f}")
    print("\nwrote results.json")
