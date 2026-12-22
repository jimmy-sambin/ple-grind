#!/usr/bin/env python3
"""
calc_engine.py -- Desert Sage Ranch Phase 3 (Job 2201-03)

SINGLE SOURCE OF TRUTH for every quantity reported in the deliverables that
accompany the 10/31/2026 memo to Callaway Land Partners.

Topic: County comment L-4 (street frontage tree standard) revision, its
irrigation / cost / schedule consequences, and the resubmittal-date question.

Every input is taken from a project document and is cited (file + sheet/page +
clause).  Nothing is typed into a deliverable by hand: this script writes
results.json and the deliverable builders read it.

Run:  python3 calc_engine.py   ->  results.json
"""

import json
import math
import os
from datetime import date, timedelta

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)          # /app/files

# ----------------------------------------------------------------------------
# 0.  UNITS TABLE  (kept explicitly, per working protocol)
# ----------------------------------------------------------------------------
UNITS = {
    "lf": "linear feet of dedicated street frontage (landscape-strip side)",
    "sf": "square feet of irrigated / planted footprint",
    "ac_ft": "acre-feet per year of annual irrigation demand",
    "gal": "US gallons per year",
    "cu_ft": "cubic feet per year",
    "AC_ft_per_sf": "1 acre-foot = 43,560 cu ft = 325,851 gal; 1 acre = 43,560 sf",
    "ft_per_yr": "annual depth of applied water (gross, incl. uniformity allowance)",
    "bd": "business days (Mon-Fri, County holidays excluded)",
    "usd": "US dollars",
}

CU_FT_PER_AC_FT = 43560.0
GAL_PER_AC_FT = 325851.0

# ----------------------------------------------------------------------------
# 1.  INPUTS -- each one cited to its source document
# ----------------------------------------------------------------------------
SOURCES = {
    "sheets_L": {
        "doc": "Design-Drafting/Landscape/DSR_Ph3_Landscape_L1-L4.pdf",
        "date": "08/21/2026 (Issue for Plan Check, Rev 0)",
        "used_for": "frontage summary, plant schedule, general notes, compliance note, turf label",
    },
    "tab": {
        "doc": "Design-Drafting/Landscape/DSR_Ph3_Turf_Planting_Tabulation.xlsx",
        "date": "08/15/2026",
        "used_for": "frontage tabulation, tree counts, turf/planting areas, play-area turf = 0 sf",
    },
    "idw": {
        "doc": "Reports-Studies/DSR_Irrigation_Demand_Worksheet.xlsx",
        "date": "08/15/2026",
        "used_for": "irrigation rates and baseline annual demand (3.28 ac-ft/yr)",
    },
    "wb": {
        "doc": "Reports-Studies/DSR_Ph3_Water_Budget.xlsx",
        "date": "08/15/2026",
        "used_for": "hydrozone applied-water cross-check (3.28 ac-ft/yr)",
    },
    "ccpw": {
        "doc": "Correspondence/Agency/CC-PW_1stReview_Comments_10092026.pdf",
        "date": "10/09/2026 (D. Yeoman, PE)",
        "used_for": "comments L-1..L-6; resubmittal instructions (20-business-day second round)",
    },
    "tracker": {
        "doc": "Correspondence/DSR_Ph3_Resubmittal_Tracker.xlsx",
        "date": "working document dated 10/31/2026",
        "used_for": "comment log, milestones, budget, outstanding items",
    },
    "gm": {
        "doc": "Reference/CC_Shade_Canopy_Guidance.pdf (CP-PW-GM-2025-04)",
        "date": "March 2025",
        "used_for": "sec. 30.64.030(k) tree standard, measurement rule, 30% shade target, alternative standards",
    },
    "snwa": {
        "doc": "Reference/FunctionalTurf_Compliance_Bulletin.pdf (WRC-2024-07)",
        "date": "Q4 2024",
        "used_for": "lot-based carve-out, functional turf test, 12/31/2026 deadline",
    },
    "coa": {
        "doc": "Correspondence/Agency/TM-22-500041_Conditions_of_Approval_03142022.pdf",
        "date": "03/14/2022",
        "used_for": "conditions 7, 14, 22, 25-28; NRS 278.360 statutory presentation summary",
    },
    "ext": {
        "doc": "Correspondence/Agency/DSR_ExtensionOfTime_request_and_response.pdf",
        "date": "10/28/2024 application / 12/30/2024 response",
        "used_for": "extension mechanism and jurisdictional preconditions",
    },
    "map12": {
        "doc": "Design-Drafting/Survey/DSR_Ph1-2_FinalMap_recorded_12232024.pdf",
        "date": "recorded 12/23/2024",
        "used_for": "recordation date of the first final map in the TM-22-500041 series",
    },
    "est": {
        "doc": "Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx",
        "date": "10/10/2026 (sealed J.R. Kessler, PE NV #14203)",
        "used_for": "bond-basis estimate; line items 7.09, 7.10, 7.16, 7.42",
    },
    "ucs": {
        "doc": "Cost Estimates/CC_Unit_Cost_Schedule.pdf",
        "date": "effective 01/01/2026",
        "used_for": "unit prices; Sec. 11 allowances; Sec. 12.02 rounding to next $1,000",
    },
    "preapp": {
        "doc": "Meeting Notes/DSR_Ph3_PreApp_Meeting_Notes.docx",
        "date": "06/22/2026",
        "used_for": "Condition 14 significant-change process; palette red-line comparison action",
    },
    "tab_cal": {
        "doc": "Meeting Notes/EnterpriseTAB_Calendar_Agenda.pdf",
        "date": "2026 calendar",
        "used_for": "21-day TAB application cutoff; 11/18/2026 and 12/16/2026 meetings",
    },
    "hoa": {
        "doc": "Correspondence/Client/DSR_HOA_park_landscape_letter.pdf",
        "date": "10/17/2026 (Sagebrook / HOA)",
        "used_for": "playground-amenity request; turf-conversion pricing $2.85/sf",
    },
    "nokes": {
        "doc": "Correspondence/Client/Nokes_redline_and_resubmit.eml",
        "date": "10/22/2026",
        "used_for": "client instruction: L-2/L-4 as clerical redlines; 11/30; 12/18 recordation",
    },
    "vogel": {
        "doc": "Correspondence/Client/Callaway_counsel_turf_exemption.eml",
        "date": "10/20/2026",
        "used_for": "counsel position that AB 356 does not apply to Phase 3",
    },
    "mtg": {
        "doc": "Meeting Notes/DSR_Ph3_Weekly_Meeting_Notes.docx",
        "date": "08/07/2026 - 10/30/2026",
        "used_for": "10/30/2026 landscape approach; 11/04 revised-sheet commitment",
    },
    "willserve": {
        "doc": "Correspondence/Agency/WillServe_Water_07222026.pdf",
        "date": "07/22/2026",
        "used_for": "LVVWD will-serve validity (to 07/22/2028) and demand basis",
    },
    "sewer": {
        "doc": "Correspondence/Agency/SewerCapacity_Confirmation_09302025.pdf",
        "date": "09/30/2025",
        "used_for": "CCWRD capacity confirmation - EXPIRED 09/30/2026",
    },
}

# --- L-4 street frontage tree revision -------------------------------------
# Source: L-2 Streetscape Frontage Summary (sheets_L) = Frontage & Trees tab (tab)
FRONTAGES = [
    # name, lf, trees shown, source note
    ("Windmill Ln. north frontage, Phase 3 extension", 2560, 34,
     "L-2 Streetscape Frontage Summary; tab Frontage & Trees row 1"),
    ("Phase 3 interior collector (both sides)", 1180, 16,
     "L-2 Streetscape Frontage Summary; tab Frontage & Trees row 2"),
    ("Rainbow Blvd. entry frontage (east side)", 420, 8,
     "L-2 Streetscape Frontage Summary; tab Frontage & Trees row 3"),
]
LF_PER_TREE = 20.0          # GM sec.2: medium canopy tier, 1 per 20 lf (30.64.030(k))
SHOWN_TOTAL_CHECK = 58      # L-1 plant schedule street-tree subtotal (CHL 18 + PAR 22 + PBR 18)

# --- tree counts ------------------------------------------------------------
ENTRY_TREES = 6             # PIE, L-4 entry monument
PARK_TREES = 10             # ULP, L-3 park interior

# --- irrigation rates (IDW Tab 1 rows 1-3; WB Inputs & Rates) --------------
TURF_SF = 18400.0
TURF_FT_YR = 5.5
DRIP_SF = 22200.0
DRIP_FT_YR = 1.0
GAL_PER_TREE_YR = 2000.0

# --- cost (estimate items, UCS unit prices) --------------------------------
TREE_24_UNIT = 485.0        # UCS/estimate item 7.09, 24" box tree planted
EMITTER_UNIT = 12.5         # estimate item 7.42, point-source emitter assembly
EST_7_09_QTY = 64           # 58 street + 6 entry
EST_7_42_QTY = 750
SOD_UNIT = 2.15             # estimate item 7.16, functional turf sod
HOA_CONVERSION_PER_SF = 2.85  # Sagebrook HOA letter 10/17/2026 (contractor quotes)

# --- schedule anchors ------------------------------------------------------
MEMO_DATE = date(2026, 10, 31)
TARGET_RESUBMITTAL = date(2026, 11, 30)          # Nokes 10/22, tracker milestone
TARGET_RECORDATION = date(2026, 12, 18)          # Nokes / tracker milestone
TAB_MEETINGS = [date(2026, 11, 18), date(2026, 12, 16)]
TAB_CUTOFF_DAYS = 21                             # TAB calendar, Section 3
PRIOR_MAP_RECORDED = date(2024, 12, 23)          # map12
SUCCESSIVE_MAP_YEARS = 2                         # NRS 278.360 as quoted in CoA
SECOND_ROUND_BD = 20                             # CC-PW letter, Resubmittal Instructions
COUNTY_HOLIDAYS = {date(2026, 11, 11),           # Veterans Day
                   date(2026, 11, 26),           # Thanksgiving
                   date(2026, 11, 27),           # Nevada Family Day
                   date(2026, 12, 25),           # Christmas
                   date(2027, 1, 1)}
TURF_COMPLIANCE_DEADLINE = date(2026, 12, 31)    # SNWA WRC-2024-07 sec.1

CHECKS = []


def check(name, ok, detail=""):
    CHECKS.append({"check": name, "pass": bool(ok), "detail": detail})
    if not ok:
        print("CHECK FAILED:", name, detail)


# ----------------------------------------------------------------------------
# 2.  FRONTAGE / TREE COUNT (comment L-4)
# ----------------------------------------------------------------------------
def frontage_analysis():
    rows = []
    for name, lf, shown, src in FRONTAGES:
        req = math.ceil(lf / LF_PER_TREE)          # GM sec.2: round fractions up per frontage
        rows.append({
            "frontage": name,
            "lf": lf,
            "trees_shown": shown,
            "required": req,
            "deficit": req - shown,
            "as_drawn_spacing_lf": round(lf / shown, 2),
            "required_spacing_lf": LF_PER_TREE,
            "source": src,
        })
    tot_lf = sum(r["lf"] for r in rows)
    tot_shown = sum(r["trees_shown"] for r in rows)
    tot_req = sum(r["required"] for r in rows)
    check("sum of frontage = 4,160 lf as stated in comment L-4", tot_lf == 4160, str(tot_lf))
    check("sum of trees shown = 58 (L-1 plant schedule street subtotal)", tot_shown == SHOWN_TOTAL_CHECK,
          str(tot_shown))
    check("required count = ceil(4160/20) = 208 (comment L-4)", tot_req == 208, str(tot_req))
    check("per-frontage round-up gives the same total as the global quotient",
          tot_req == math.ceil(tot_lf / LF_PER_TREE), f"{tot_req}")
    # sensitivity: if the interior collector 1,180 lf is per side (2,360 lf total)
    sens_lf = 2560 + 2360 + 420
    sens_req = math.ceil(2560 / 20) + math.ceil(2360 / 20) + math.ceil(420 / 20)
    return {
        "rows": rows,
        "total_lf": tot_lf,
        "trees_shown": tot_shown,
        "required": tot_req,
        "deficit": tot_req - tot_shown,
        "multiple": round(tot_req / tot_shown, 3),
        "additional_tree_pits": tot_req - tot_shown,
        "sensitivity_collector_both_sides_lf": sens_lf,
        "sensitivity_required": sens_req,
        "sensitivity_delta": sens_req - tot_req,
    }


# ----------------------------------------------------------------------------
# 3.  IRRIGATION DEMAND  (before / after / scenarios)
# ----------------------------------------------------------------------------
def ac_ft_from_sf(sf, ft_yr):
    return sf * ft_yr / CU_FT_PER_AC_FT


def ac_ft_from_gal(gal):
    return gal / GAL_PER_AC_FT


def irrigation(fa):
    trees_base = fa["trees_shown"] + ENTRY_TREES + PARK_TREES
    trees_rev = fa["required"] + ENTRY_TREES + PARK_TREES
    turf_base = ac_ft_from_sf(TURF_SF, TURF_FT_YR)
    drip = ac_ft_from_sf(DRIP_SF, DRIP_FT_YR)
    t_base = ac_ft_from_gal(trees_base * GAL_PER_TREE_YR)
    t_rev = ac_ft_from_gal(trees_rev * GAL_PER_TREE_YR)

    base_total = turf_base + drip + t_base
    rev_total = turf_base + drip + t_rev

    # scenario: 18,400 sf park turf converted and replanted as drip desert planting
    conv_drip = ac_ft_from_sf(TURF_SF, DRIP_FT_YR)
    conv_total = drip + conv_drip + t_rev

    # scenario: only part of the lawn kept, remainder converted (equal split example)
    # The worksheet reports 3.28 as the sum of its rounded components (2.32 + 0.51 + 0.45).
    # The exact sum is 3.2871.  Both conventions are recorded; the exact sum is carried forward.
    check("baseline: sum of rounded components = worksheet total 3.28 ac-ft/yr",
          abs((round(turf_base, 2) + round(drip, 2) + round(t_base, 2)) - 3.28) < 1e-9,
          f"{round(turf_base,2)+round(drip,2)+round(t_base,2)}")
    check("baseline: exact sum = 3.287 ac-ft/yr (rounds to 3.29)", round(base_total, 3) == 3.287,
          f"{base_total:.4f}")
    check("tree count baseline = 74 (58 + 6 + 10)", trees_base == 74, str(trees_base))
    check("revised tree count = 224 (208 + 6 + 10)", trees_rev == 224, str(trees_rev))
    check("added tree demand = 150 x 2,000 gal = 300,000 gal/yr",
          abs((trees_rev - trees_base) * GAL_PER_TREE_YR - 300000) < 1e-6)

    return {
        "rates": {
            "turf": {"rate": TURF_FT_YR, "units": "ft/yr", "area_sf": TURF_SF},
            "drip": {"rate": DRIP_FT_YR, "units": "ft/yr", "area_sf": DRIP_SF},
            "trees": {"rate": GAL_PER_TREE_YR, "units": "gal/tree/yr"},
        },
        "baseline": {
            "trees": trees_base,
            "turf_ac_ft": round(turf_base, 4),
            "drip_ac_ft": round(drip, 4),
            "tree_ac_ft": round(t_base, 4),
            "tree_gal": trees_base * GAL_PER_TREE_YR,
            "total_ac_ft": round(base_total, 4),
            "total_ac_ft_2dp": round(base_total, 2),
        },
        "revised": {
            "trees": trees_rev,
            "turf_ac_ft": round(turf_base, 4),
            "drip_ac_ft": round(drip, 4),
            "tree_ac_ft": round(t_rev, 4),
            "tree_gal": trees_rev * GAL_PER_TREE_YR,
            "total_ac_ft": round(rev_total, 4),
            "total_ac_ft_2dp": round(rev_total, 2),
        },
        "delta": {
            "tree_ac_ft": round(t_rev - t_base, 4),
            "tree_gal": (trees_rev - trees_base) * GAL_PER_TREE_YR,
            "total_ac_ft": round(rev_total - base_total, 4),
            "total_pct": round(100 * (rev_total - base_total) / base_total, 1),
        },
        "scenario_turf_converted": {
            "converted_sf": TURF_SF,
            "conversion_drip_ac_ft": round(conv_drip, 4),
            "total_ac_ft": round(conv_total, 4),
            "total_ac_ft_2dp": round(conv_total, 2),
            "vs_baseline_ac_ft": round(conv_total - base_total, 4),
            "vs_revised_ac_ft": round(conv_total - rev_total, 4),
        },
    }


# ----------------------------------------------------------------------------
# 4.  COST / BOND BASIS
# ----------------------------------------------------------------------------
def cost(fa):
    wb = openpyxl.load_workbook(os.path.join(ROOT, "Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx"),
                                data_only=True)
    ws = wb["Estimate"]
    items = {}
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
        if row and isinstance(row[0], str):
            code = row[0].strip()
            items[code] = row
    # line items used
    q709, p709 = items["7.09"][2], items["7.09"][4]
    q710, p710 = items["7.10"][2], items["7.10"][4]
    q716, p716 = items["7.16"][2], items["7.16"][4]
    q742, p742 = items["7.42"][2], items["7.42"][4]
    check("estimate item 7.09 = 64 EA @ $485 (58 street + 6 entry)",
          (q709, p709) == (EST_7_09_QTY, TREE_24_UNIT), f"{q709},{p709}")
    check("estimate item 7.42 = 750 EA @ $12.50", (q742, p742) == (EST_7_42_QTY, EMITTER_UNIT),
          f"{q742},{p742}")
    check("estimate item 7.16 sod = 18,400 sf @ $2.15 matches L-3 turf area",
          (q716, p716) == (TURF_SF, SOD_UNIT), f"{q716},{p716}")

    landscape_sub = 257165.0
    irrigation_sub = 131990.0
    field_adj = 185.0
    sec6 = 389340.0
    const_sub = 4856565.75
    allowances = 500000.0
    grand = 5357000.0
    check("Section 6 subtotal = landscape + irrigation + field adjustments",
          abs(landscape_sub + irrigation_sub + field_adj - sec6) < 1e-6, f"{landscape_sub+irrigation_sub+field_adj}")
    check("construction subtotal + allowances, rounded up to next $1,000 = grand total",
          math.ceil((const_sub + allowances) / 1000) * 1000 == grand,
          f"{const_sub+allowances:.2f} -> {math.ceil((const_sub + allowances) / 1000) * 1000}")
    check("grand total is the construction total rounded up to next $1,000",
          grand == math.ceil((const_sub + allowances) / 1000) * 1000, str(grand))

    add_trees = fa["deficit"]
    d709 = add_trees * TREE_24_UNIT
    d742 = add_trees * EMITTER_UNIT
    land_new = landscape_sub + d709
    sec6_new_trees_only = sec6 + d709
    sec6_new_full = sec6 + d709 + d742
    const_new_trees_only = const_sub + d709
    const_new_full = const_sub + d709 + d742
    grand_trees_only = math.ceil((const_new_trees_only + allowances) / 1000) * 1000
    grand_full = math.ceil((const_new_full + allowances) / 1000) * 1000

    conv_cost = TURF_SF * HOA_CONVERSION_PER_SF
    sod_value = TURF_SF * SOD_UNIT

    check("tree line increase = 150 x $485 = $72,750", abs(d709 - 72750) < 1e-6, str(d709))
    return {
        "estimate_basis": {
            "date": "10/10/2026",
            "grand_total": grand,
            "construction_subtotal": const_sub,
            "allowances": allowances,
            "section6_landscape_irrigation": sec6,
            "landscape_subtotal": landscape_sub,
            "irrigation_subtotal": irrigation_sub,
        },
        "line_items": {
            "7.09_tree_24inbox": {"qty_base": q709, "qty_revised": q709 + add_trees,
                                  "unit_price": p709, "ext_base": q709 * p709,
                                  "ext_revised": (q709 + add_trees) * p709, "delta": d709},
            "7.10_tree_36inbox_park": {"qty": q710, "unit_price": p710, "ext": q710 * p710},
            "7.16_turf_sod": {"qty": q716, "unit_price": p716, "ext": q716 * p716},
            "7.42_emitter_assembly": {"qty_base": q742, "qty_revised": q742 + add_trees,
                                      "unit_price": p742, "delta": d742},
        },
        "revised": {
            "landscape_subtotal": land_new,
            "section6_trees_only": sec6_new_trees_only,
            "section6_full": sec6_new_full,
            "construction_subtotal_trees_only": const_new_trees_only,
            "construction_subtotal_full": const_new_full,
            "grand_total_trees_only_rounded": grand_trees_only,
            "grand_total_full_rounded": grand_full,
            "bond_increase_trees_only": grand_trees_only - grand,
            "bond_increase_full": grand_full - grand,
        },
        "turf_conversion_order_of_magnitude": {
            "sf": TURF_SF,
            "rate_per_sf": HOA_CONVERSION_PER_SF,
            "cost": conv_cost,
            "sod_line_credit": sod_value,
            "net_add": conv_cost - sod_value,
            "basis": "Sagebrook HOA letter 10/17/2026 contractor quotes; NOT a County schedule price; not bond-basis",
        },
    }


# ----------------------------------------------------------------------------
# 4b. COST CONTROL -- recompute installed cost from the estimate schedule and
#     compare against every cost limit the record states (there is no cost cap).
# ----------------------------------------------------------------------------
def cost_controls(fa, irr, cst):
    import re

    # (a) re-extend every line item of the sealed estimate and re-sum each section
    wb = openpyxl.load_workbook(os.path.join(ROOT, "Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx"),
                                data_only=True)
    ws = wb["Estimate"]
    sections, cur, line_mismatch = {}, None, []
    for row in ws.iter_rows(values_only=True):
        if not row or row[0] is None:
            continue
        a = str(row[0]).strip()
        if a.upper().startswith("SECTION"):
            cur = a
            sections[cur] = {"lines": [], "stated": None}
            continue
        if "Subtotal" in a and cur:
            sections[cur]["stated"] = row[-1]
            continue
        if re.match(r"^\d+\.\d+$", a) and cur:
            try:
                qty, price, ext = float(row[2]), float(row[4]), float(row[5])
            except (TypeError, ValueError):
                continue
            sections[cur]["lines"].append((a, qty, price, ext))
            if abs(qty * price - ext) > 0.005:
                line_mismatch.append((a, qty, price, ext))

    sec_rows, construction = [], 0.0
    for name, d in sections.items():
        if not d["lines"]:
            continue
        calc = round(sum(q * p for _, q, p, _ in d["lines"]), 2)
        stated = round(sum(e for *_, e in d["lines"]), 2)
        if name.startswith("SECTION 9"):
            continue
        construction += calc
        sec_rows.append({"section": name, "lines": len(d["lines"]), "recomputed": calc,
                         "extensions_sum": stated,
                         "matches": abs(calc - stated) < 0.005})
    construction = round(construction, 2)
    allowances = round(sum(q * p for _, q, p, _ in sections[
        [k for k in sections if k.startswith("SECTION 9")][0]]["lines"]), 2)
    grand_recomputed = math.ceil((construction + allowances) / 1000) * 1000

    check("estimate: every line extension equals qty x unit price", not line_mismatch, str(line_mismatch[:3]))
    check("estimate: every section recomputes to its stated subtotal",
          all(r["matches"] for r in sec_rows), str([r["section"] for r in sec_rows if not r["matches"]]))
    check("estimate: sections 1-8 recompute to the sealed construction subtotal 4,856,565.75",
          construction == 4856565.75, f"{construction:,.2f}")
    check("estimate: construction + Sec. 9 allowances, rounded up, = sealed total 5,357,000",
          grand_recomputed == cst["estimate_basis"]["grand_total"], f"{grand_recomputed:,}")

    # (b) revised installed cost, re-extended from the same unit prices
    add = fa["deficit"]
    revised_tree_line = (cst["line_items"]["7.09_tree_24inbox"]["qty_revised"]
                         * cst["line_items"]["7.09_tree_24inbox"]["unit_price"])
    revised_emit_line = (cst["line_items"]["7.42_emitter_assembly"]["qty_revised"]
                         * cst["line_items"]["7.42_emitter_assembly"]["unit_price"])
    delta = (revised_tree_line - cst["line_items"]["7.09_tree_24inbox"]["ext_base"]) + \
            (revised_emit_line - cst["line_items"]["7.42_emitter_assembly"]["qty_base"]
             * cst["line_items"]["7.42_emitter_assembly"]["unit_price"])
    revised_construction = round(construction + delta, 2)
    revised_grand = math.ceil((revised_construction + allowances) / 1000) * 1000
    check("revised cost re-extended from the schedule equals the revised bond basis",
          revised_grand == cst["revised"]["grand_total_full_rounded"],
          f"{revised_grand:,} vs {cst['revised']['grand_total_full_rounded']:,}")

    # (c) design lever: large-canopy tier under sec. 30.64.030(k) (1 per 30 lf)
    tier2 = [{"frontage": r["frontage"], "lf": r["lf"],
              "required_large_tier": math.ceil(r["lf"] / 30.0)} for r in fa["rows"]]
    tier2_total = sum(r["required_large_tier"] for r in tier2)
    tier2_qty = tier2_total + ENTRY_TREES
    tier2_tree_cost = tier2_qty * cst["line_items"]["7.09_tree_24inbox"]["unit_price"]
    tier2_saving = (cst["line_items"]["7.09_tree_24inbox"]["qty_revised"] - tier2_qty) \
        * cst["line_items"]["7.09_tree_24inbox"]["unit_price"]
    tier2_trees_total = tier2_total + ENTRY_TREES + PARK_TREES
    tier2_water = (ac_ft_from_sf(TURF_SF, TURF_FT_YR) + ac_ft_from_sf(DRIP_SF, DRIP_FT_YR)
                   + ac_ft_from_gal(tier2_trees_total * GAL_PER_TREE_YR))
    check("large-canopy tier at 1 per 30 lf would require 140 trees (86 + 40 + 14)",
          tier2_total == 140, str(tier2_total))

    # (d) resubmittal-phase budget from the tracker (B-02..B-10)
    wbt = openpyxl.load_workbook(os.path.join(ROOT, "Correspondence/DSR_Ph3_Resubmittal_Tracker.xlsx"),
                                 data_only=True)
    bws = wbt["Budget"]
    budget = {}
    for row in bws.iter_rows(values_only=True):
        if row and isinstance(row[0], str) and row[0].startswith("B-") and isinstance(row[2], (int, float)):
            budget[row[0]] = row[2]
    fee_lines = {k: v for k, v in budget.items() if k != "B-01"}
    subtotal = sum(fee_lines.values())
    contingency = round(0.10 * subtotal)
    total = subtotal + contingency
    check("tracker budget: B-01 bond basis equals the sealed estimate",
          budget.get("B-01") == cst["estimate_basis"]["grand_total"], str(budget.get("B-01")))
    check("tracker budget: B-02..B-09 recompute to 116,950", subtotal == 116950, str(subtotal))

    # (e) the cap question
    return {
        "cap_stated_in_task": False,
        "cap_stated_in_record": False,
        "cap_search_note": "No cost cap, not-to-exceed or ceiling is stated in the assignment or in any "
                           "project document. The only 'cap' in the record is hydrologic (Q100 <= 78 cfs at "
                           "the shared outfall, master drainage study sec. 5), unrelated to landscape cost.",
        "estimate_recompute": {
            "sections": sec_rows,
            "construction_subtotal": construction,
            "allowances": allowances,
            "grand_total": grand_recomputed,
            "line_extension_errors": line_mismatch,
        },
        "revised_installed_cost": {
            "added_tree_line": round(revised_tree_line - cst["line_items"]["7.09_tree_24inbox"]["ext_base"], 2),
            "added_emitter_line": round(revised_emit_line - cst["line_items"]["7.42_emitter_assembly"]["qty_base"]
                                        * cst["line_items"]["7.42_emitter_assembly"]["unit_price"], 2),
            "delta": round(delta, 2),
            "construction_subtotal": revised_construction,
            "grand_total_rounded": revised_grand,
        },
        "documented_cost_controls": [
            {"control": "Performance bond = full engineer's estimate (CoA Condition 7)",
             "value": revised_grand, "units": "USD", "status": "estimate must be re-sealed"},
            {"control": "Resubmittal-phase fee budget, tracker B-02..B-09",
             "value": subtotal, "units": "USD",
             "status": "B-04 landscape line 14,300 excludes the shade exhibit and palette comparison"},
            {"control": "Resubmittal-phase budget incl. 10% contingency (B-10)",
             "value": total, "units": "USD", "status": "recomputed; tracker leaves subtotal and total blank"},
        ],
        "budget": {"lines": fee_lines, "subtotal_b02_b09": subtotal,
                   "contingency_b10_10pct": contingency, "total_b02_b10": total},
        "design_levers": {
            "large_canopy_tier": {
                "basis": "Title 30 sec. 30.64.030(k) large-canopy tier, 1 tree per 30 lf",
                "rows": tier2,
                "required": tier2_total,
                "tree_line_qty": tier2_qty,
                "tree_cost": tier2_tree_cost,
                "saving_vs_medium_tier": tier2_saving,
                "irrigation_total_ac_ft": round(tier2_water, 4),
                "assessment": "Reduces the bonded tree cost but requires a large-canopy species palette "
                              "(not the 2022-approved medium-canopy palette), re-opens the Planning "
                              "significant-change question and cannot be verified against the 30% shade "
                              "target without the Regional Plant List canopy tables. Not recommended inside "
                              "the current window.",
            },
            "alternative_standards": {
                "basis": "sec. 30.64.050 (CP-PW-GM-2025-04 sec. 4)",
                "assessment": "Could relieve specific frontages (utility conflicts, sight triangles), but "
                              "requires a written proposal and discretionary approval, and the frontage "
                              "affected by the 20 ft dry utility easement is not quantified in the record. "
                              "Adds process; not recommended for an 11/18 filing.",
            },
            "no_reduction_recommended": "The 208-tree count is a code minimum, not a design choice. Cutting "
                                        "trees to hit a cost number would fail sec. 30.64.030(k) and repeat "
                                        "comment L-4.",
        },
    }


# ----------------------------------------------------------------------------
# 5.  SCHEDULE
# ----------------------------------------------------------------------------
def add_bd(d, n):
    c = 0
    while c < n:
        d += timedelta(days=1)
        if d.weekday() < 5 and d not in COUNTY_HOLIDAYS:
            c += 1
    return d


def sub_bd(d, n):
    c = 0
    while c < n:
        d -= timedelta(days=1)
        if d.weekday() < 5 and d not in COUNTY_HOLIDAYS:
            c += 1
    return d


def bd_between(a, b):
    n, d = 0, a
    while d < b:
        d += timedelta(days=1)
        if d.weekday() < 5 and d not in COUNTY_HOLIDAYS:
            n += 1
    return n


def schedule():
    iso = date.isoformat

    def successive_deadline():
        return date(PRIOR_MAP_RECORDED.year + SUCCESSIVE_MAP_YEARS, PRIOR_MAP_RECORDED.month,
                    PRIOR_MAP_RECORDED.day)

    review_done_1130 = add_bd(TARGET_RESUBMITTAL, SECOND_ROUND_BD)
    review_done_1130_nohol = TARGET_RESUBMITTAL + timedelta(days=0)
    c = 0
    d = TARGET_RESUBMITTAL
    while c < SECOND_ROUND_BD:
        d += timedelta(days=1)
        if d.weekday() < 5:
            c += 1
    review_done_1130_nohol = d

    last_sub_for_1218 = sub_bd(TARGET_RECORDATION, SECOND_ROUND_BD)
    last_sub_for_1223 = sub_bd(successive_deadline(), SECOND_ROUND_BD)

    dl = successive_deadline()
    check("successive-map presentation deadline = 12/23/2026 (2 yrs after 12/23/2024 recordation)",
          dl == date(2026, 12, 23), iso(dl))

    tab_rows = []
    for m in TAB_MEETINGS:
        cutoff = m - timedelta(days=TAB_CUTOFF_DAYS)
        tab_rows.append({"meeting": iso(m), "application_cutoff": iso(cutoff),
                         "cutoff_passed_as_of_memo": cutoff < MEMO_DATE})

    return {
        "memo_date": iso(MEMO_DATE),
        "target_resubmittal": iso(TARGET_RESUBMITTAL),
        "target_recordation": iso(TARGET_RECORDATION),
        "prior_map_recorded": iso(PRIOR_MAP_RECORDED),
        "successive_map_deadline": iso(dl),
        "days_recordation_to_deadline": (dl - TARGET_RECORDATION).days,
        "days_recordation_to_turf_deadline": (TURF_COMPLIANCE_DEADLINE - TARGET_RECORDATION).days,
        "second_round_bd": SECOND_ROUND_BD,
        "review_complete_from_1130": iso(review_done_1130),
        "review_complete_from_1130_no_holidays": iso(review_done_1130_nohol),
        "review_complete_vs_recordation_days_late": (review_done_1130 - TARGET_RECORDATION).days,
        "review_complete_vs_deadline_days_late": (review_done_1130 - dl).days,
        "last_complete_resubmittal_for_1218": iso(last_sub_for_1218),
        "last_complete_resubmittal_for_1223": iso(last_sub_for_1223),
        "resubmittal_gap_to_hold_1218_bd": bd_between(last_sub_for_1218, TARGET_RESUBMITTAL),
        "resubmittal_gap_to_hold_1223_bd": bd_between(last_sub_for_1223, TARGET_RESUBMITTAL),
        "tab": tab_rows,
        "county_holidays": sorted(iso(h) for h in COUNTY_HOLIDAYS),
        "note": "Review period is 'generally completed within twenty (20) business days of receipt of a "
                "complete resubmittal' (CC-PW letter 10/09/2026, Resubmittal Instructions). An incomplete "
                "package restarts the clock.",
    }


# ----------------------------------------------------------------------------
# 6.  CONSTRAINT REGISTER  (one row per constraint family)
# ----------------------------------------------------------------------------
# Families enumerated from the design-basis documents (document -> families).
# The register must carry EXACTLY ONE row for each name below; register() diffs the two.
FAMILY_ENUMERATION = {
    "Clark County Code Title 30 ch. 30.64 (as quoted in CoA Conditions 25-26, CP-PW-GM-2025-04 "
    "and the L-1..L-4 notes)": [
        "Street frontage tree standard",
        "Turf placement restriction and 10 ft street/curb setback",
        "Understory and shrub massing standard",
        "Alternative Standards mechanism",
        "Sight visibility zone planting",
    ],
    "CP-PW-GM-2025-04 Shade and Canopy Guidance (March 2025)": [
        "Shade coverage performance target and exhibit",
        "Functional turf confirmation in HOA common areas",
        "Submittal documentation content",
    ],
    "SNWA Compliance Bulletin WRC-2024-07 (Q4 2024)": [
        "Nonfunctional turf prohibition - applicability (carve-out)",
        "Functional turf qualifying test",
        "Nonfunctional turf conversion deadline",
        "Waiver / alternative compliance route",
    ],
    "TM-22-500041 Conditions of Approval (03/14/2022)": [
        "Performance security basis",
        "Significant change / design review trigger",
        "CC&R common-area maintenance obligation",
        "Utility confirmations current at recordation",
        "Landscape architect seal and Title 30 compliance at submittal",
        "Streetscape palette - Regional Plant List",
        "Irrigation demand worksheet requirement",
    ],
    "Sheets L-1 through L-4 (08/21/2026) general notes and details": [
        "Street tree minimum installation size",
        "Root barrier at street trees",
        "Planting pit excavation and backfill",
        "Decomposed granite mulch",
        "Irrigation controls and station separation",
        "Planting within dedicated easements",
    ],
    "CC-PW first-round comment letter (10/09/2026)": [
        "Preliminary title report currency",
        "Resubmittal package composition",
        "County second-round review period",
    ],
    "NRS 278.360 as quoted in the TM-22-500041 approval letter": [
        "Statutory presentation deadline - successive final map",
    ],
    "Irrigation Demand Worksheet and Landscape Water Budget (08/15/2026, SNWA methodology)": [
        "Irrigation demand application rates",
        "Landscape water budget parameters",
    ],
}


def register(fa, irr, cst, sch):
    rows = [
        {
            "family": "Street frontage tree standard",
            "document": "Clark County Code Title 30 ch. 30.64 sec. 30.64.030(k), quoted in CP-PW-GM-2025-04 "
                        "sec. 2; restated on L-1 General Note 7 and in CC-PW comment L-4 (10/09/2026)",
            "clause": "sec. 30.64.030(k) via CP-PW-GM-2025-04 sec. 2; CoA Condition 25",
            "requirement": "Medium-canopy streetscape palette: one tree per 20 lf of street frontage, measured "
                           "along the property line abutting each street, each frontage summed, fractions "
                           "rounded up; lf tabulation and required count shown on the cover/tabulation sheet",
            "value": 20,
            "units": "lf of frontage per tree (medium-canopy tier)",
            "items": "4,160 lf in 3 frontages; 208 required; 58 shown; 150 additional",
        },
        {
            "family": "Turf placement restriction and 10 ft street/curb setback",
            "document": "Clark County Code Title 30 sec. 30.64.030(j), as quoted on L-1 General Note 2 and "
                        "L-2 Sections A-C and carried in CoA Condition 26",
            "clause": "sec. 30.64.030(j); CoA Condition 26",
            "requirement": "Turf permitted only in conjunction with cemeteries, parks and schools; no turf in any "
                           "streetscape, median or right-of-way and none within 10 ft of a street or curb; the "
                           "restriction cannot be waived or varied",
            "value": 10,
            "units": "ft minimum turf setback from street or curb",
            "items": "0 sf of turf in streetscapes, median or entry treatment; 18,400 sf park turf",
        },
        {
            "family": "Understory and shrub massing standard",
            "document": "Clark County Code Title 30 sec. 30.64.040, referenced (outside the scope of the "
                        "memorandum) by CP-PW-GM-2025-04 sec. 2",
            "clause": "sec. 30.64.040",
            "requirement": "Understory and shrub massing are governed separately from the canopy standard; the "
                           "guidance memorandum expressly does not restate that standard and no numeric "
                           "requirement appears in the project record",
            "value": "not stated",
            "units": "no quantitative requirement in the project record",
            "items": "L-1 shrub and accent schedule: 1,192 plants across 8 species",
        },
        {
            "family": "Alternative Standards mechanism",
            "document": "Clark County Code Title 30 sec. 30.64.050, described in CP-PW-GM-2025-04 sec. 4",
            "clause": "sec. 30.64.050; CP-PW-GM-2025-04 sec. 4",
            "requirement": "Written alternative-standards proposal identifying the standard, the reason it cannot "
                           "be met and the equivalency basis; approval by Comprehensive Planning is "
                           "discretionary; expressly unavailable for the sec. 30.64.030(j) turf restrictions",
            "value": "discretionary",
            "units": "approval route (no numeric threshold)",
            "items": "Not proposed as of 10/31/2026; typical bases include overhead utility conflicts, sight "
                     "triangles, joint-trench conflicts and narrow frontage",
        },
        {
            "family": "Sight visibility zone planting",
            "document": "TM-22-500041 Conditions of Approval Condition 6 (sec. 30.52.025 Sight Zones), with the "
                        "height limit restated on Sheet L-4 Note 4",
            "clause": "CoA Condition 6; L-4 Note 4",
            "requirement": "Sight visibility triangles shown on the landscape plans at every intersection and "
                           "driveway; planting, signage and walls within the zone comply with sec. 30.52.025",
            "value": 24,
            "units": "inches maximum planting height within the sight-distance triangle",
            "items": "Rainbow Blvd. / Phase 3 interior collector triangle (L-4)",
        },
        {
            "family": "Shade coverage performance target and exhibit",
            "document": "CP-PW-GM-2025-04 (Clark County Shade and Canopy Guidance), March 2025",
            "clause": "sec. 3 (Shade Coverage Target); sec. 6 (Submittal Notes)",
            "requirement": "30% of streetscape area covered at 15-year canopy, in addition to the numerical tree "
                           "standard, demonstrated by a Shade Coverage Exhibit drawing each tree's 15-year "
                           "canopy circle with a canopy-area/streetscape-area tabulation",
            "value": 30,
            "units": "% of streetscape area at 15-year canopy",
            "items": "1 exhibit required and not yet prepared; 3 frontages tabulated",
        },
        {
            "family": "Functional turf confirmation in HOA common areas",
            "document": "CP-PW-GM-2025-04 sec. 5 item 2 (coordination with the SNWA nonfunctional turf program)",
            "clause": "sec. 5 item 2; sec. 6 final bullet",
            "requirement": "Applicants must confirm before submittal that any turf in an HOA common area meets a "
                           "functional turf definition and sits in a location permitted by sec. 30.64.030(j), "
                           "and must so note on the cover sheet",
            "value": 0,
            "units": "sf of HOA common-area turf confirmed functional under GM sec 5 item 2",
            "items": "1 cover-sheet compliance note on L-1 to be revised (comment L-3)",
        },
        {
            "family": "Submittal documentation content",
            "document": "CP-PW-GM-2025-04 sec. 6 (Submittal Notes)",
            "clause": "sec. 6",
            "requirement": "Landscape cover or tabulation sheet to show total lf by frontage, required count per "
                           "frontage, trees shown per frontage, streetscape and 15-year canopy areas with the "
                           "ratio, any alternative-standards narrative, and the turf note",
            "value": 6,
            "units": "required submittal content items (GM sec 6 bullets)",
            "items": "4 absent (frontage lf, required count, trees shown per frontage, canopy areas); 1 to be "
                     "revised (turf note); 1 not applicable (alternative standards)",
        },
        {
            "family": "Nonfunctional turf prohibition - applicability (carve-out)",
            "document": "SNWA Compliance Bulletin WRC-2024-07 (AB 356 (2021)), Q4 2024",
            "clause": "sec. 2 (Single-Family Residential Carve-Out)",
            "requirement": "Carve-out is lot-based, not project-based: HOA-owned or managed common-area parcels, "
                           "including park parcels, stay subject to the prohibition regardless of the underlying "
                           "zoning district",
            "value": 18400,
            "units": "sf of HOA park turf subject to the prohibition",
            "items": "Parcel A (Common-Area Parcel D on the civil sheets); hydrozone HZ-1",
        },
        {
            "family": "Functional turf qualifying test",
            "document": "SNWA Compliance Bulletin WRC-2024-07, Q4 2024",
            "clause": "sec. 3.1 (playground turf); sec. 3.2 (athletic field turf)",
            "requirement": "Playground turf needs a designated play area containing installed and operable "
                           "slides, swings and climbing structures; athletic turf needs 1,500 sf and a 30 ft "
                           "minimum dimension with documented organised athletic use",
            "value": 0,
            "units": "sf of Phase 3 turf meeting either qualifying test",
            "items": "18,400 sf fails both (amenities VE'd out 07/2026; passive lawn per L-3); 1,500 sf / 30 ft "
                     "athletic thresholds not met",
        },
        {
            "family": "Nonfunctional turf conversion deadline",
            "document": "SNWA Compliance Bulletin WRC-2024-07, Q4 2024",
            "clause": "sec. 1 (Purpose); sec. 5 (Enforcement)",
            "requirement": "All nonfunctional turf removed or converted on or before the deadline; presence "
                           "thereafter is a continuing violation with enforcement through notice of violation, "
                           "excess-use rates, water-waste fees, flow restriction and referral for injunctive "
                           "relief",
            "value": "12/31/2026",
            "units": "calendar date",
            "items": "18,400 sf; 13 days after the 12/18/2026 recordation target",
        },
        {
            "family": "Waiver / alternative compliance route",
            "document": "SNWA Compliance Bulletin WRC-2024-07, Q4 2024",
            "clause": "sec. 4 (Waiver and Alternative Compliance)",
            "requirement": "Waiver only where the turf substantially complies with a functional category; "
                           "application requires a dimensioned exhibit, a written statement addressing each "
                           "element of the qualifying test, and an owner declaration; not available for passive "
                           "or decorative lawn, nor by promising future amenities",
            "value": 3,
            "units": "required elements of a waiver application (exhibit, statement, declaration)",
            "items": "Not pursued; no functional category asserted for Phase 3",
        },
        {
            "family": "Irrigation demand application rates",
            "document": "DSR Irrigation Demand Worksheet, 08/15/2026 (SNWA landscape water budget methodology, "
                        "per CP-PW-GM-2025-04 sec. 5 item 4)",
            "clause": "Tab 1 Inputs & Rates rows 1-3",
            "requirement": "Spray-irrigated turf 5.5 ft/yr; drip-irrigated desert planting 1.0 ft/yr; 2,000 "
                           "gallons per tree per year; spray and drip computed separately with per-tree "
                           "allowances added",
            "value": 4.21,
            "units": "ac-ft/yr total annual demand after the L-4 revision (3.28 before)",
            "items": "18,400 sf turf; 22,200 sf drip planting; 224 trees",
        },
        {
            "family": "Landscape water budget parameters",
            "document": "DSR Ph3 Landscape Water Budget, 08/15/2026",
            "clause": "Hydrozones tab (plant factors and irrigation efficiency); Totals tab",
            "requirement": "Applied water by hydrozone using plant factor 0.7 (turf) and 0.2 (desert planting) "
                           "and irrigation efficiency 0.7 (spray) and 0.85 (drip), reported to two decimals",
            "value": 3.28,
            "units": "ac-ft/yr applied water, 08/21/2026 submittal",
            "items": "HZ-1 2.32; HZ-2 0.51; HZ-3 0.45",
        },
        {
            "family": "Irrigation demand worksheet requirement",
            "document": "TM-22-500041 Conditions of Approval, 03/14/2022",
            "clause": "Condition 28 (E. Landscape)",
            "requirement": "Irrigation demand worksheet submitted with the landscape plans showing application "
                           "rates by method, area by hydrozone and total annual demand, updated to reflect any "
                           "revision to the planting palette before landscape approval",
            "value": 4.21,
            "units": "ac-ft/yr revised total (+0.92)",
            "items": "1 revised worksheet and 1 revised water budget to be issued with the resubmittal",
        },
        {
            "family": "Landscape architect seal and Title 30 compliance at submittal",
            "document": "TM-22-500041 Conditions of Approval Condition 25; CC-PW comment L-1 (10/09/2026)",
            "clause": "Condition 25; comment L-1",
            "requirement": "Landscape and irrigation plans prepared and sealed by a Nevada-registered landscape "
                           "architect, complying with Title 30 ch. 30.64 as in effect at the time of submittal",
            "value": 4,
            "units": "sheets to be sealed (L-1 through L-4)",
            "items": "Bea Cortland, PLA, NV LA #742",
        },
        {
            "family": "Streetscape palette - Regional Plant List",
            "document": "TM-22-500041 Conditions of Approval Condition 26 (first paragraph); "
                        "CP-PW-GM-2025-04 sec. 2 (final paragraph)",
            "clause": "Condition 26; CP-PW-GM-2025-04 sec. 2",
            "requirement": "Streetscapes and medians planted with low-water, climate-adapted material from the "
                           "Southern Nevada Regional Plant List; species selection conforms to the current list",
            "value": "Regional Plant List",
            "units": "species source (no numeric threshold)",
            "items": "CHL, PAR, PBR street palette; shrub/accent layer subject to Planning review of any "
                     "substitution",
        },
        {
            "family": "Significant change / design review trigger",
            "document": "TM-22-500041 Conditions of Approval Condition 14; CC-PW Advisory A-3; Pre-Application "
                        "meeting notes 06/22/2026 sec. 3.3",
            "clause": "Condition 14; Advisory A-3; Pre-App notes sec. 3.3",
            "requirement": "A significant change to approved plans, expressly including landscape and streetscape "
                           "treatments in common areas, requires design review as a public hearing before the "
                           "Town Advisory Board and Planning Commission before staff-level action; the threshold "
                           "is determined by Comprehensive Planning on the actual proposed change",
            "value": 21,
            "units": "days TAB application cutoff before the meeting",
            "items": "TAB 11/18/2026 cutoff 10/28/2026 (passed); TAB 12/16/2026 cutoff 11/25/2026; palette "
                     "red-line comparison not yet prepared",
        },
        {
            "family": "Street tree minimum installation size",
            "document": "Sheets L-1 through L-4, 08/21/2026",
            "clause": "L-1 General Note 8; L-1 Detail 1",
            "requirement": "24-inch box, single-trunk unless noted, minimum 1.5 in caliper measured 6 in above "
                           "finish grade; two lodgepole stakes and 3 in mulch held clear of the trunk",
            "value": 24,
            "units": "inch box size (1.5 in minimum caliper)",
            "items": "150 additional street trees at this size",
        },
        {
            "family": "Root barrier at street trees",
            "document": "Sheets L-1 through L-4, 08/21/2026",
            "clause": "L-1 Detail 6; L-2 streetscape note 4",
            "requirement": "Linear panel root barrier at every street tree adjacent to a public walk: 24 in deep, "
                           "10 ft long centred on the trunk, set against the back of walk, top 1/2 in above "
                           "finish grade, not encircling the root ball",
            "value": "24 in deep x 10 ft long",
            "units": "barrier dimensions (top 0.5 in above grade)",
            "items": "required at each of the 150 additional trees adjacent to walk",
        },
        {
            "family": "Planting pit excavation and backfill",
            "document": "Sheets L-1 through L-4, 08/21/2026",
            "clause": "L-1 General Note 9; L-1 Detail 1",
            "requirement": "Pit excavated to twice the root-ball width and one-and-one-half times its depth; "
                           "backfill native soil amended one part amendment to three parts native; root crown "
                           "1 in above finish grade",
            "value": "2x width, 1.5x depth",
            "units": "pit dimensions relative to root ball (1:3 amendment ratio)",
            "items": "150 additional tree pits",
        },
        {
            "family": "Decomposed granite mulch",
            "document": "Sheets L-1 through L-4, 08/21/2026",
            "clause": "L-1 General Note 10; L-1 Detail 5",
            "requirement": "Three-inch layer of 3/4-inch minus tan decomposed granite over all planted areas "
                           "outside the park turf; wood or bark mulch not permitted; mulch not placed within the "
                           "park turf area",
            "value": 3,
            "units": "inches of mulch depth",
            "items": "23,480 sf of DG across Parcel A, Windmill Ln. and the interior collector (tabulation)",
        },
        {
            "family": "Irrigation controls and station separation",
            "document": "Sheets L-1 through L-4, 08/21/2026",
            "clause": "L-1 General Notes 5 and 6; L-1 Irrigation Legend",
            "requirement": "Automatic controller with rain-sensor and freeze-sensor lockout; turf spray-irrigated "
                           "on a dedicated station and all other planting drip-irrigated on separate stations",
            "value": "rain + freeze sensor",
            "units": "controller lockout devices (turf and drip stations kept separate)",
            "items": "controller station #3 dedicated to the 18,400 sf turf (L-3); street trees on drip",
        },
        {
            "family": "Planting within dedicated easements",
            "document": "Sheets L-1 through L-4, 08/21/2026; L-2 Streetscape Notes",
            "clause": "L-1 General Note 12; L-2 streetscape note 5",
            "requirement": "No tree planted within any dedicated utility easement without the utility's written "
                           "permission; contractor to verify existing utilities before excavation",
            "value": 0,
            "units": "trees permitted in a dedicated easement without written utility permission",
            "items": "20 ft dry utility easement along the north boundary (FM-26-100290) - relevant to the "
                     "Alternative Standards basis for any spacing relief",
        },
        {
            "family": "CC&R common-area maintenance obligation",
            "document": "TM-22-500041 Conditions of Approval Condition 18; L-1 General Note 11",
            "clause": "Condition 18; L-1 General Note 11",
            "requirement": "CC&Rs establishing the HOA and defining common-area maintenance obligations for "
                           "streetscapes, park parcels and entry features recorded concurrently with the final "
                           "map, with a common-area maintenance exhibit attached",
            "value": "recorded with map",
            "units": "instrument (no numeric threshold)",
            "items": "Parcel A park, Windmill Ln. and interior collector streetscape strips, entry monument",
        },
        {
            "family": "Utility confirmations current at recordation",
            "document": "TM-22-500041 Conditions of Approval Conditions 21-22; CC-PW comments U-2 and A-4",
            "clause": "Conditions 21-22; comment U-2",
            "requirement": "LVVWD will-serve and CCWRD capacity confirmation current at the time of final map "
                           "recordation, each on its own expiration terms, and included with the resubmittal",
            "value": "1 yr CCWRD / 2 yr LVVWD",
            "units": "validity period from issuance",
            "items": "CCWRD-SCC-2025-1187 expired 09/30/2026 (renewal needed); LVVWD-WS-2026-3341 valid to "
                     "07/22/2028 or recordation",
        },
        {
            "family": "Resubmittal package composition",
            "document": "CC-PW first-round comment letter, 10/09/2026",
            "clause": "General Comments preamble; Resubmittal Instructions",
            "requirement": "Each resubmittal to contain the annotated comment matrix, a red-lined set showing "
                           "every change, a clean set of revised sheets, and any revised or reissued supporting "
                           "documents, with revision triangles and revision blocks updated and both application "
                           "numbers cited on the transmittal",
            "value": 4,
            "units": "required package components",
            "items": "matrix; red-lined set; clean set; revised irrigation worksheet / ESC plan / utility "
                     "confirmations / title report",
        },
        {
            "family": "Preliminary title report currency",
            "document": "CC-PW comment M-4 (10/09/2026); tracker outstanding item 6",
            "clause": "Comment M-4",
            "requirement": "Preliminary title report of current date, within six months of resubmittal, with "
                           "Schedule B exceptions plotted on the map or addressed in a written response",
            "value": 6,
            "units": "months maximum report age at resubmittal",
            "items": "SBT-2026-04188 effective 07/01/2026, current to 01/01/2027 - satisfies the test for a "
                     "11/30/2026 submittal",
        },
        {
            "family": "County second-round review period",
            "document": "CC-PW first-round comment letter, 10/09/2026",
            "clause": "Resubmittal Instructions (final paragraph)",
            "requirement": "Second-round review generally completed within 20 business days of receipt of a "
                           "complete resubmittal; comments not addressed are repeated in the second-round "
                           "matrix",
            "value": 20,
            "units": "business days after a complete resubmittal",
            "items": "a 11/30/2026 submittal completes 12/29/2026; last submittal for 12/18 is 11/18/2026",
        },
        {
            "family": "Statutory presentation deadline - successive final map",
            "document": "NRS 278.360 as quoted in the TM-22-500041 approval letter; Comprehensive Planning "
                        "response 12/30/2024 sec. 4",
            "clause": "Approval letter, Statutory Presentation Requirements; Planning response sec. 4",
            "requirement": "Each successive final map presented within 2 years after the immediately preceding "
                           "map is recorded; failure terminates all proceedings; extension of not more than 2 "
                           "years only on written application filed after the period has expired and "
                           "discretionary",
            "value": "12/23/2026",
            "units": "calendar date (2 yrs after the 12/23/2024 recording)",
            "items": "FM-26-100290; extension route unexercised",
        },
        {
            "family": "Performance security basis",
            "document": "TM-22-500041 Conditions of Approval Condition 7; Clark County Uniform Unit Cost "
                        "Schedule eff. 01/01/2026 sec. 11-12; Engineer's Estimate 10/10/2026",
            "clause": "CoA Condition 7; UCS sec. 11; UCS sec. 12.02",
            "requirement": "Performance bond in the full amount of the engineer's estimate of probable cost; "
                           "Sec. 11 allowances applied to the itemised construction cost; bonded amount rounded "
                           "up to the next $1,000",
            "value": 5432000,
            "units": "USD bond basis (5,357,000 before revision)",
            "items": "150 trees; 150 emitter assemblies; Sec. 9 allowances 500,000 unchanged",
        },
    ]

    # ---- register validation -------------------------------------------------
    fams = [r["family"] for r in rows]
    check("constraint register: no duplicate family", len(fams) == len(set(fams)), f"{len(fams)} rows")

    enumerated = [f for doc_fams in FAMILY_ENUMERATION.values() for f in doc_fams]
    missing = [f for f in enumerated if f not in fams]
    extra = [f for f in fams if f not in enumerated]
    check("constraint register: every enumerated family has a row", not missing, f"missing={missing}")
    check("constraint register: no row outside the enumerated families", not extra, f"extra={extra}")
    check("constraint register: enumeration has no duplicate family",
          len(enumerated) == len(set(enumerated)), str(len(enumerated)))

    import re as _re

    def count_numbers(txt):
        """Quantity count only: dates and document/reference identifiers are not quantities."""
        t = str(txt)
        t = _re.sub(r"\d{1,2}/\d{1,2}/\d{4}", " ", t)          # dates
        t = _re.sub(r"\b[A-Z]{2,}[-\w]*\d+[-\w]*\b", " ", t)   # document / reference IDs
        t = _re.sub(r"\bL-\d\b", " ", t)                       # sheet numbers
        return len(_re.findall(r"\d[\d,.]*", t))

    for r in rows:
        n_clause = r["clause"].count(";") + 1
        n_num = count_numbers(f'{r["value"]} {r["units"]} {r["items"]}')
        check(f'register row "{r["family"]}": <=3 clauses and <=8 numbers',
              n_clause <= 3 and n_num <= 8, f"clauses={n_clause} numbers={n_num}")
    return rows


# ----------------------------------------------------------------------------
# 7.  COMMENT / TRACKER RECONCILIATION (landscape family)
# ----------------------------------------------------------------------------
def comment_rows(fa, irr, cst, sch):
    return [
        {
            "item": "L-1",
            "county_comment": "L-1: L-1 through L-4 must be sealed by the landscape architect of record on "
                              "the resubmittal; current sheets bear an unsigned seal block.",
            "sheets_now": "L-1, L-2, L-3, L-4 seal blocks read 'Signed: ____ (unsigned - review submittal)'.",
            "tracker_says": "Item 9 - owner Bea Cortland, PLA; due 11/22/2026; status In progress; "
                            "'L-1 through L-4 to be sealed ... at resubmittal.' Agrees with the letter.",
            "gap": "Seal must follow final sheet content; cannot be sealed twice. Seal is the last act, after "
                   "the L-4 tree revision, L-6 schedule fix and the turf response are final.",
            "closes_with_1130_package": "Yes, if sheets are final by 11/13",
            "what_must_happen": "Ocotillo seals L-1..L-4 after all other landscape revisions are closed",
            "owner": "Bea Cortland, PLA",
            "date": "11/13/2026",
        },
        {
            "item": "L-2",
            "county_comment": "L-2: Provide the turf classification analysis and supporting tabulation "
                              "required by the applicable code standard and SNWA guidance for turf areas "
                              "within the common-area park; include area, category and configuration for "
                              "each turf hydrozone.",
            "sheets_now": "L-1 Compliance Note: project 'is exempt from the SNWA nonfunctional turf conversion "
                          "mandate'; L-3 shows 18,400 sf passive lawn, no delineated play area, no play "
                          "amenities; Turf & Planting Tabulation records designated-play-area turf = 0 sf.",
            "tracker_says": "Item 10 - status 'Pending client'; due 11/22/2026; paraphrases the comment as "
                            "'per Title 30 sec. 30.64.030(j)' and adds 'Conversion plan required ... against "
                            "12/31/2026'. Neither element is in the letter. Letter asks for classification, "
                            "not a conversion plan.",
            "gap": "The response cannot be built on counsel's exemption position: WRC-2024-07 sec. 2 makes the "
                   "carve-out lot-based and expressly lists HOA park parcels as subject; with amenities VE'd out "
                   "the 18,400 sf fails sec. 3.1 and sec. 3.2. A tabulation showing 'functional' would be "
                   "contradicted by our own 08/15/2026 tabulation.",
            "closes_with_1130_package": "Only with a client decision by 11/07 and a compliant L-3 configuration",
            "what_must_happen": "Callaway decision: reinstate a delineated play area with amenities over a "
                                "defined turf area, or convert the lawn; re-issue tabulation by hydrozone",
            "owner": "Callaway (Nokes) decision / Bea Cortland drafting",
            "date": "decision 11/07/2026; sheets 11/13/2026",
        },
        {
            "item": "L-3",
            "county_comment": "L-3: Revise the compliance note on L-1 to cite the applicable code standard and "
                              "address the functional turf classification requirements of Title 30 sec. "
                              "30.64.030(j) for all turf areas within common-area parcels.",
            "sheets_now": "Compliance note cites no code section and asserts a project-wide SNWA exemption; "
                          "L-1 General Note 2 cites sec. 30.64.030(j) for turf placement only.",
            "tracker_says": "Item 11 - status 'Pending client'; due 11/22/2026; outstanding item 4 (revised "
                            "note) due 11/13/2026 'coordinate wording with Callaway counsel'. Date conflict.",
            "gap": "Note must cite sec. 30.64.030(j) (placement) and state the functional-turf test applied to "
                   "each common-area turf hydrozone; the exemption sentence must come out.",
            "closes_with_1130_package": "Only with the L-2 decision",
            "what_must_happen": "Re-draft note (Vogel & Marsh review) -> Ocotillo -> seal",
            "owner": "Bea Cortland with Vogel & Marsh",
            "date": "11/13/2026",
        },
        {
            "item": "L-4",
            "county_comment": "L-4: Street frontage planting shall meet the Title 30 ch. 30.64 standard of one "
                              "tree per 20 lf. Based on 4,160 lf, 208 trees required; 58 shown. Provide revised "
                              "planting plan and revised annual irrigation demand.",
            "sheets_now": f"L-2 Frontage Summary: 2,560 + 1,180 + 420 = 4,160 lf, {fa['trees_shown']} trees "
                          f"({fa['rows'][0]['as_drawn_spacing_lf']}-{fa['rows'][2]['as_drawn_spacing_lf']} lf "
                          "average spacing vs the 20 ft o.c. called in Sections A/B/C and L-1 Gen. Note 7).",
            "tracker_says": "Item 12 - status 'Open'; due 11/22/2026; matches the letter (4,160 lf, 208 vs 58). "
                            "Budget B-04 covers 'plant schedule, revised irrigation demand' but not the shade "
                            "coverage exhibit or the palette red-line comparison.",
            "gap": f"{fa['deficit']} trees short. Fix is clerical in intent but changes 150 tree pits, root "
                   f"barriers, drip assemblies, {irr['delta']['tree_gal']:,.0f} gal/yr of water and "
                   f"${cst['line_items']['7.09_tree_24inbox']['delta']:,.0f} of bonded work.",
            "closes_with_1130_package": "Yes - arithmetic is not in dispute",
            "what_must_happen": "Re-space L-2 plan graphic; rebuild L-1 plant schedule from the graphic; revise "
                                "irrigation worksheet and water budget; add shade coverage exhibit",
            "owner": "Bea Cortland, PLA",
            "date": "11/13/2026",
        },
        {
            "item": "L-5",
            "county_comment": "L-5: Streetscape sections on L-2 do not dimension the setback of planting from "
                              "face of curb; confirm no turf within 10 ft of street or curb and dimension the "
                              "desert-planting strip on each typical section.",
            "sheets_now": "Sections A (5'-0\" walk / 5'-0\" landscape / 4'-0\" landscape), B (8'-0\" meandering "
                          "DG / 6'-0\" DG / 6'-0\" offset walk / 4'-0\" curb) and C show widths but no dimension "
                          "from face of curb to planting; notes state no turf within 10 ft.",
            "tracker_says": "Item 13 - status 'In progress'; due 11/22/2026; agrees with the letter.",
            "gap": "Dimension strings from face of curb (and a 10 ft turf-free dimension) must be added on "
                   "L-2; no design change needed.",
            "closes_with_1130_package": "Yes",
            "what_must_happen": "Add dimension strings to Sections A/B/C and a 10 ft turf-free note callout",
            "owner": "Bea Cortland, PLA",
            "date": "11/13/2026",
        },
        {
            "item": "L-6",
            "county_comment": "L-6: Update the plant schedule on L-1 so that quantities match the quantities "
                              "plotted on the plan; current schedule totals do not agree with the graphic count "
                              "on L-2 and L-3.",
            "sheets_now": "Schedule shrubs: LEU 260, DAS 96, HES 188, ENC 280, MUH 112, AGE 48, SAS 180, YUC 28; "
                          "graphic counts on L-3 + L-4 give LEU 74, DAS 22, HES 60, ENC 96, MUH 34, AGE 8, YUC 16 "
                          "-- the balance (if any) is not plotted on L-2.",
            "tracker_says": "Item 14 - status 'In progress'; due 11/22/2026; agrees with the letter.",
            "gap": "Tree quantities in the schedule (58) also have to be replaced with the re-spaced count "
                   f"({fa['required']}) or L-6 re-opens.",
            "closes_with_1130_package": "Yes",
            "what_must_happen": "Take all schedule quantities off the revised graphics, not by scaling",
            "owner": "Bea Cortland, PLA",
            "date": "11/13/2026",
        },
        {
            "item": "GAP-1",
            "county_comment": "Not a County comment - required by CP-PW-GM-2025-04 sec. 3 and sec. 6.",
            "sheets_now": "No shade coverage exhibit in the L-set; no 15-year canopy tabulation.",
            "tracker_says": "Not on the tracker at all (comment log or outstanding items).",
            "gap": "30% streetscape shade coverage at 15-year canopy cannot be demonstrated without the "
                   "exhibit; it may require more than 208 trees or higher-canopy substitutions.",
            "closes_with_1130_package": "Yes if prepared with the L-4 revision",
            "what_must_happen": "Overlay + tabulation; canopy data from SNWA Regional Plant List canopy tables "
                                "(not in the project record - must be obtained)",
            "owner": "Bea Cortland, PLA",
            "date": "11/13/2026",
        },
        {
            "item": "GAP-2",
            "county_comment": "Not a County comment - Condition 14 / A-3 / Pre-App action item 3.",
            "sheets_now": "No red-line comparison of the Phase 3 palette against the 2022 approved palette.",
            "tracker_says": "Not on the tracker (outstanding item 9 refers to the TAB question but not the "
                            "comparison Planning asked for on 06/22/2026).",
            "gap": "Planning cannot make the significant-change call without it; the call decides whether a "
                   "TAB/Planning Commission hearing is on the critical path.",
            "closes_with_1130_package": "Must be delivered before the landscape response is filed",
            "what_must_happen": "Prepare comparison; request written determination from O. Marchetti",
            "owner": "Bea Cortland / Max Braddock",
            "date": "submit 11/06/2026; determination 11/13/2026",
        },
        {
            "item": "GAP-3",
            "county_comment": "Not a County comment - CoA Condition 7 / UCS sec. 12.02.",
            "sheets_now": f"Engineer's estimate (10/10/2026) carries a bond basis of $5,357,000 with 64 24-inch "
                          f"box trees; the revised count is {fa['required'] + ENTRY_TREES}.",
            "tracker_says": "Budget B-01 carries $5,357,000 as the bond basis; no line for estimate re-seal.",
            "gap": f"Bond basis moves to ${cst['revised']['grand_total_full_rounded']:,} "
                   f"(+${cst['revised']['bond_increase_full']:,}) and must be re-sealed before posting.",
            "closes_with_1130_package": "Yes - estimate re-seal is a 1-day task once quantities are fixed",
            "what_must_happen": "Update items 7.09 and 7.42, re-round, re-seal, reissue to surety broker",
            "owner": "Sundial (M. Braddock / J.R. Kessler, PE)",
            "date": "11/13/2026",
        },
    ]


# ----------------------------------------------------------------------------
# 8.  ACTION LIST ("what has to happen first")
# ----------------------------------------------------------------------------
def actions(fa, irr, cst, sch):
    _M = ["", "January", "February", "March", "April", "May", "June", "July", "August",
          "September", "October", "November", "December"]

    def wd(iso):                      # written date, so prose never carries an ISO string
        y, m, d = (int(x) for x in str(iso).split("-"))
        return f"{_M[m]} {d}, {y}"

    return [
        {"n": 1, "action": "Client decision on Parcel A park: (a) reinstate a delineated play area with "
                           "slides/swings/climbing structures over a defined turf area, or (b) convert the "
                           "18,400 sf lawn to desert planting. No landscape sheet can be finalised without it.",
         "owner": "Callaway Land Partners (G. Nokes)", "due": "11/07/2026", "gate": True,
         "why": "Tracker outstanding item 3; L-2/L-3 are 'Pending client'; drives L-3, L-6, turf tabulation, "
                "irrigation demand and the estimate."},
        {"n": 2, "action": "Written determination from Comprehensive Planning (O. Marchetti) on whether the "
                           "revised landscape/streetscape is a significant change under Condition 14 "
                           "(design review before TAB and Planning Commission). File the palette red-line "
                           "comparison with the request.",
         "owner": "Sundial (M. Braddock) / Ocotillo", "due": "submit 11/06/2026; answer 11/13/2026", "gate": True,
         "why": "If a hearing is required, the earliest TAB date is 12/16/2026 (cutoff 11/25/2026) and the "
                "Planning Commission follows - the 12/18 recordation cannot survive it."},
        {"n": 3, "action": "Re-space the L-2 streetscape plan to 20 ft o.c. (208 trees), rebuild the L-1 plant "
                           "schedule from the graphics (L-6), add face-of-curb dimensions (L-5), and issue the "
                           "shade coverage exhibit (30% at 15-year canopy).",
         "owner": "Bea Cortland, PLA (Ocotillo)", "due": "11/13/2026", "gate": True,
         "why": f"Closes L-4/L-5/L-6 and the guidance memo submittal notes; {fa['deficit']} trees to add."},
        {"n": 4, "action": "Revise the irrigation demand worksheet and water budget for 224 trees "
                           f"({irr['revised']['total_ac_ft_2dp']:.2f} ac-ft/yr, +{irr['delta']['total_ac_ft']:.2f}) and "
                           "update the turf hydrozone to whatever the 11/07 decision produces.",
         "owner": "Bea Cortland, PLA", "due": "11/13/2026", "gate": True,
         "why": "Comment L-4 requires the revised annual irrigation demand; Condition 28 requires the "
                "worksheet to track any palette revision."},
        {"n": 5, "action": f"Revise and re-seal the engineer's estimate (items 7.09/7.42): bond basis "
                           f"${cst['estimate_basis']['grand_total']:,.0f} -> "
                           f"${cst['revised']['grand_total_full_rounded']:,.0f}; notify the surety broker.",
         "owner": "Sundial (M. Braddock / J.R. Kessler, PE)", "due": "11/13/2026", "gate": True,
         "why": "Condition 7 bond is sized from the sealed estimate; the surety conversation is already live "
                "at $5,357,000."},
        {"n": 6, "action": "Re-draft the L-1 compliance note to cite sec. 30.64.030(j) and the functional-turf "
                           "test, and remove the project-wide exemption statement; counsel review before issue.",
         "owner": "Ocotillo + Vogel & Marsh (A. Vogel)", "due": "11/13/2026", "gate": True,
         "why": "Comment L-3; outstanding item 4. Counsel's 10/20 email position cannot be cited as the basis "
                "for exemption under WRC-2024-07 sec. 2."},
        {"n": 7, "action": "Renew the CCWRD sanitary sewer capacity confirmation (CCWRD-SCC-2025-1187 expired "
                           "09/30/2026) and confirm the LVVWD will-serve demand basis still covers the revised "
                           "landscape demand.",
         "owner": "Sundial (M. Braddock)", "due": "11/13/2026", "gate": True,
         "why": "Comments U-2 and CoA Condition 22 require current confirmations with the resubmittal and at "
                "recordation; an expired letter makes the package incomplete."},
        {"n": 8, "action": "Fix the resubmittal date: target the complete package at the Public Works counter "
                           f"by {wd(sch['last_complete_resubmittal_for_1218'])} (20 business days before 12/18), "
                           f"and not later than {wd(sch['last_complete_resubmittal_for_1223'])} to preserve "
                           "the 12/23/2026 statutory presentation deadline.",
         "owner": "Sundial (M. Braddock) with Callaway", "due": "decision now", "gate": True,
         "why": "A 11/30 submittal puts second-round completion at "
                f"{sch['review_complete_from_1130']}, after both dates."},
        {"n": 9, "action": "Confirm the presentation clock in writing with Comprehensive Planning (submit the "
                           "Phase 1/2 recordation reference, 12/23/2024, for a letterhead response).",
         "owner": "Sundial (M. Braddock)", "due": "11/06/2026", "gate": False,
         "why": "Tracker outstanding item 1 / Milestones placeholder 'CONFIRM WITH PLANNING'; the operative "
                "deadline is 12/23/2026, not 03/14/2028 as advised by the title officer."},
        {"n": 10, "action": "Advise the HOA (Sagebrook) and prepare for the 11/18/2026 TAB public comment on the "
                            "Phase 3 park; no design-review item can be filed for that meeting (cutoff passed "
                            "10/28/2026).",
         "owner": "Callaway / Sundial", "due": "11/10/2026", "gate": False,
         "why": "HOA letter 10/17/2026; TAB calendar sec. 3 (21-day cutoff)."},
    ]


# ----------------------------------------------------------------------------
# 9.  ASSEMBLE
# ----------------------------------------------------------------------------
def main():
    fa = frontage_analysis()
    irr = irrigation(fa)
    cst = cost(fa)
    ccap = cost_controls(fa, irr, cst)
    sch = schedule()
    reg = register(fa, irr, cst, sch)
    cmts = comment_rows(fa, irr, cst, sch)
    acts = actions(fa, irr, cst, sch)

    # global sanity checks
    check("revised bond basis is at least the tree-line delta above the old basis",
          cst["revised"]["grand_total_full_rounded"] - cst["estimate_basis"]["grand_total"] >= 72750)
    check("turf conversion scenario lowers demand vs the revised (with-turf) figure",
          irr["scenario_turf_converted"]["total_ac_ft"] < irr["revised"]["total_ac_ft"])
    check("recordation target falls before the successive-map deadline",
          TARGET_RECORDATION < date(2026, 12, 23))
    check("turf compliance deadline falls after the recordation target",
          TURF_COMPLIANCE_DEADLINE > TARGET_RECORDATION)

    results = {
        "project": {
            "name": "Desert Sage Ranch Phase 3",
            "job_no": "2201-03",
            "applications": ["TM-22-500041", "IP-26-100288", "FM-26-100290"],
            "memo_date": MEMO_DATE.isoformat(),
            "prepared_by": "Sundial Engineering & Survey",
            "topic": "County comment L-4 street frontage tree revision - resubmittal-date commitment",
        },
        "units": UNITS,
        "sources": SOURCES,
        "frontage": fa,
        "irrigation": irr,
        "cost": cst,
        "cost_controls": ccap,
        "schedule": sch,
        "constraint_register": reg,
        "family_enumeration": FAMILY_ENUMERATION,
        "comments": cmts,
        "actions": acts,
        "findings": {
            "tree_deficit": fa["deficit"],
            "required_trees": fa["required"],
            "trees_shown": fa["trees_shown"],
            "irrigation_total_revised_ac_ft": irr["revised"]["total_ac_ft_2dp"],
            "irrigation_delta_ac_ft": irr["delta"]["total_ac_ft"],
            "bond_basis_revised": cst["revised"]["grand_total_full_rounded"],
            "bond_increase": cst["revised"]["bond_increase_full"],
            "successive_map_deadline": sch["successive_map_deadline"],
            "review_complete_from_1130": sch["review_complete_from_1130"],
            "last_submittal_for_1218": sch["last_complete_resubmittal_for_1218"],
            "last_submittal_for_1223": sch["last_complete_resubmittal_for_1223"],
        },
        "checks": CHECKS,
    }
    out = os.path.join(HERE, "results.json")
    with open(out, "w") as fh:
        json.dump(results, fh, indent=2, default=str)

    npass = sum(1 for c in CHECKS if c["pass"])
    print(f"wrote {out}")
    print(f"checks: {npass}/{len(CHECKS)} passed")
    print(f"  required trees .......... {fa['required']} (shown {fa['trees_shown']}, +{fa['deficit']})")
    print(f"  irrigation 3.28 -> ..... {irr['revised']['total_ac_ft_2dp']} ac-ft/yr "
          f"(+{irr['delta']['total_ac_ft']})")
    print(f"  bond basis .............. ${cst['revised']['grand_total_full_rounded']:,} "
          f"(+${cst['revised']['bond_increase_full']:,})")
    print(f"  11/30 + 20 bd ........... {sch['review_complete_from_1130']}")
    print(f"  latest submittal 12/18 .. {sch['last_complete_resubmittal_for_1218']}")
    print(f"  latest submittal 12/23 .. {sch['last_complete_resubmittal_for_1223']}")
    for c in CHECKS:
        if not c["pass"]:
            print("  FAILED:", c)


if __name__ == "__main__":
    main()
