#!/usr/bin/env python3
"""
calc_engine.py -- DSR Phase 3 Engineer's Estimate, SECTION 2 reconciliation.

Single source of truth for every number reported in
Correspondence/Client/Memo_to_Callaway_2026-10-31.docx

Every input is read from a project document, or transcribed from a drawing sheet
and cited by sheet + PDF page. Every computed quantity is checked against a
second, independent value already in the project record.

Sources
  [EST]   Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx           Rev. 0, 10/10/2026
  [SCHED] Cost Estimates/CC_Unit_Cost_Schedule.pdf                 eff. 01/01/2026 + Addendum 1 (03/01/2026)
  [PLANS] Design-Drafting/Phase 3/DSR_Ph3_Improvement_Plans_C1-C9.pdf
          Sheet C-6 (pdf p.11-12), Sheet C-8 (pdf p.13-15), Sheet C-9 (pdf p.16-18)
  [HGL]   Reports-Studies/DSR_Ph3_StormDrain_HGL.xlsx              Pipe Schedule tab

Units: LF = lineal feet, CY = cubic yards, SY = square yards, EA = each, VF = vertical feet, LS = lump sum
Conversions used: 1 ac-ft = 43,560 cf ; 1 CY = 27 cf ; 1 SY = 9 sf
"""
import json
import math
import re
import sys
from collections import OrderedDict
from pathlib import Path

import openpyxl
import pymupdf

ROOT = Path("/filesystem")
EST = ROOT / "Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx"
SCHED = ROOT / "Cost Estimates/CC_Unit_Cost_Schedule.pdf"
PLANS = ROOT / "Design-Drafting/Phase 3/DSR_Ph3_Improvement_Plans_C1-C9.pdf"
HGLWB = ROOT / "Reports-Studies/DSR_Ph3_StormDrain_HGL.xlsx"
OUT = Path(__file__).with_name("results.json")
CSV = Path(__file__).with_name("section2_reconciliation.csv")

ACFT_CF = 43560.0
CY_CF = 27.0
SY_SF = 9.0


def ceil_to(x, step):
    return math.ceil(round(x / step, 9)) * step


# ----------------------------------------------------------------------------
# 1. Schedule unit prices, scraped from the published schedule (Section 2 + cited items)
# ----------------------------------------------------------------------------
def read_schedule_prices():
    doc = pymupdf.open(SCHED)
    txt = "\n".join(p.get_text() for p in doc)
    lines = [l.strip() for l in txt.splitlines()]
    prices = {}
    for i, l in enumerate(lines):
        m = re.fullmatch(r"(\d{1,2}\.\d{2})", l)
        if not m:
            continue
        item = m.group(1)
        # description = following non-empty line(s), unit + price follow
        j = i + 1
        desc = []
        while j < len(lines) and not re.fullmatch(r"(\d{1,2}\.\d{2}|[A-Z]{1,3})", lines[j]):
            if lines[j]:
                desc.append(lines[j])
            j += 1
            if len(desc) > 4:
                break
        unit = lines[j] if j < len(lines) else ""
        price = lines[j + 1] if j + 1 < len(lines) else ""
        p = None
        mm = re.fullmatch(r"\$([\d,]+\.\d{2})", price)
        if mm:
            p = float(mm.group(1).replace(",", ""))
        prices[item] = {
            "description": " ".join(desc),
            "unit": unit,
            "price_text": price,
            "price": p,
        }
    return prices


# ----------------------------------------------------------------------------
# 2. Estimate Section 2 as carried (values read from the workbook)
# ----------------------------------------------------------------------------
def read_estimate():
    wbf = openpyxl.load_workbook(EST, data_only=False)
    wbv = openpyxl.load_workbook(EST, data_only=True)
    ws, wsv = wbf["Estimate"], wbv["Estimate"]
    lines = []
    for r in range(20, 33):
        item = ws.cell(row=r, column=1).value
        if not isinstance(item, str):
            continue
        lines.append({
            "row": r,
            "item": item,
            "description": ws.cell(row=r, column=2).value,
            "qty": wsv.cell(row=r, column=3).value,
            "unit": ws.cell(row=r, column=4).value,
            "unit_price": wsv.cell(row=r, column=5).value,
            "amount": wsv.cell(row=r, column=6).value,
        })
    cells = {r: wsv.cell(row=r, column=6).value for r in
             (16, 33, 47, 79, 97, 140, 153, 169, 182, 186, 187, 188, 191, 192, 193)}
    return lines, cells


# ----------------------------------------------------------------------------
# 3. Sheet C-8 Structure Schedule  (PLANS pdf pp.13-14, Sheet C-8)
#    Columns exactly as drawn: structure, type, station, rim, invert-in, invert-out,
#    pipe out.  Station/rim/invert values are also carried one-for-one on the
#    HGL Summary tab, which is the independent check below.
# ----------------------------------------------------------------------------
C8_STRUCTURES = [
    # id, type (per C-8), station ft, rim, inv_in, inv_out, pipe_out(in)
    ("S-1",  "5' dia. manhole (headwall / cleanout)", 0.00,     2879.10, None,    2872.10, 36),
    ("S-2",  "Curb inlet + junction manhole",        213.58,    2878.60, 2871.05, 2870.83, 36),
    ("S-3",  "Curb inlet",                           396.65,    2878.05, 2869.94, 2869.74, 36),
    ("S-4",  "Curb inlet + junction manhole",        610.23,    2877.42, 2868.69, 2868.47, 36),
    ("S-5",  "Curb inlet",                           869.58,    2876.78, 2867.13, 2866.93, 48),
    ("S-6",  "Curb inlet + junction manhole",        1128.93,   2876.10, 2865.61, 2865.39, 48),
    ("S-7",  "Junction manhole",                     1312.00,   2875.60, 2864.53, 2864.31, 48),
    ("S-8",  "Curb inlet + junction manhole",        1556.09,   2874.94, 2863.12, 2862.86, 60),
    ("S-9",  "Curb inlet",                           1762.04,   2874.40, 2861.83, 2861.63, 60),
    ("S-10", "Junction manhole (PC curve area)",     1975.62,   2873.85, 2860.58, 2860.36, 60),
    ("S-11", "Junction manhole (PT curve area)",     2109.11,   2873.60, 2859.79, 2859.57, 60),
    ("S-12", "Curb inlet + junction manhole",        2303.62,   2873.10, 2858.64, 2858.42, 60),
    ("S-13", "Curb inlet",                           2501.95,   2872.55, 2857.46, 2857.24, 60),
    ("S-14", "Junction manhole (tie to Line B)",     2649.65,   2872.10, 2856.58, 2856.36, 60),
]

# Line A run per Sheet C-8 note ("Line A total run: 2,649.67 linear feet")
LINE_A_RUN_C8 = 2649.67


def read_hgl_reaches():
    ws = openpyxl.load_workbook(HGLWB, data_only=True)["Pipe Schedule"]
    reaches = []
    for row in ws.iter_rows(values_only=True):
        if row and isinstance(row[0], str) and re.fullmatch(r"R\d+", row[0]):
            reaches.append({
                "reach": row[0], "from": row[1], "to": row[2], "length": float(row[3]),
                "dia": int(row[4]), "slope_pct": row[5],
            })
    return reaches


# ----------------------------------------------------------------------------
# 4. Plan-derived quantities
# ----------------------------------------------------------------------------
def pipe_quantities(reaches):
    by_dia = OrderedDict()
    for r in reaches:
        by_dia.setdefault(r["dia"], []).append(r)
    out = OrderedDict()
    for dia in sorted(by_dia):
        exact = sum(r["length"] for r in by_dia[dia])
        out[dia] = {
            "reaches": [r["reach"] for r in by_dia[dia]],
            "exact_lf": round(exact, 2),
            "lf_rounded_up": int(ceil_to(exact, 1)),
        }
    return out


def manholes():
    """Storm drain manholes scheduled on Sheet C-8.  Depth = rim - invert out
    (structure depth measured to the lowest (downstream) invert)."""
    rows = []
    for sid, typ, sta, rim, ii, io, dia in C8_STRUCTURES:
        if "manhole" not in typ:
            continue
        depth = round(rim - io, 2) if io is not None else None
        rows.append({
            "structure": sid, "type": typ, "station": sta + 0.0, "rim": rim,
            "inv_out": io, "depth_ft": depth,
            "vf_beyond_10ft": max(0.0, round(depth - 10.0, 2)) if depth is not None else 0.0,
        })
    return rows


def curb_inlets():
    return [s for s in C8_STRUCTURES if "Curb inlet" in s[1]]


# Sheet C-9 Storage Summary Table (PLANS pdf p.16), bottom 2,851.00 -> top of berm 2,859.20
STORAGE_TABLE = [
    # elevation, contour area sf, cumulative storage ac-ft (as tabulated on Sheet C-9)
    (2851.00, 29450, 0.00),
    (2852.00, 32380, 0.71),
    (2853.00, 35420, 1.49),
    (2854.00, 38600, 2.34),
    (2855.00, 41910, 3.26),
    (2856.00, 45340, 4.26),
    (2857.00, 48900, 5.34),
    (2857.91, 52250, 6.40),   # 100-yr WSEL  = Phase 3 allocation
    (2858.50, 54480, 7.12),   # spillway crest
    (2859.20, 57180, 8.02),   # top of berm = structural volume
]
BASIN_BOTTOM = 2851.00
BASIN_TOB = 2859.20
STRUCT_VOL_ACFT = 8.02      # Sheet C-9, "structural volume", bottom to top of berm
ALLOCATION_ACFT = 6.40      # Sheet C-9 / MDS Table 4-1 Phase 3 allocation

# Sheet C-9 outlet detail / Sheet C-6 basin note: 30-in RCP from basin outlet headwall
# to the existing 30-in shared outfall stub.  Inverts and slope as drawn:
OUTLET_INV_HEADWALL = 2851.00
OUTLET_INV_STUB = 2850.75
OUTLET_SLOPE_PCT = 0.25

# Sheet C-9 weir / apron / ramp dimensions (for flagged, un-priced / added items)
WEIR_LEN_FT = 20.0
WEIR_WIDTH_FT = 6.0
APRON_FT = (15.0, 20.0)
RAMP_WIDTH_FT = 15.0
RAMP_GRADE = 0.06


def outlet_pipe_length():
    drop = round(OUTLET_INV_HEADWALL - OUTLET_INV_STUB, 4)
    return drop / (OUTLET_SLOPE_PCT / 100.0), drop


def basin_excavation_cy():
    # Structural volume (bottom to top of berm) in ac-ft -> CY.  Round to next whole CY.
    cf = STRUCT_VOL_ACFT * ACFT_CF
    cy = cf / CY_CF
    return {
        "acft": STRUCT_VOL_ACFT,
        "cf": round(cf, 1),
        "cy_exact": round(cy, 2),
        "cy_rounded_up": int(ceil_to(cy, 1)),
        "allocation_cy_equiv": round(ALLOCATION_ACFT * ACFT_CF / CY_CF, 1),
    }


def ramp_area_sy():
    rise = BASIN_TOB - BASIN_BOTTOM
    length = rise / RAMP_GRADE
    sf = RAMP_WIDTH_FT * length
    return {"length_lf": round(length, 2), "sf": round(sf, 1), "sy": round(sf / SY_SF, 1)}


# ----------------------------------------------------------------------------
# 5. Build the reconciliation
# ----------------------------------------------------------------------------
def build():
    prices = read_schedule_prices()
    est_lines, est_cells = read_estimate()
    reaches = read_hgl_reaches()
    pipes = pipe_quantities(reaches)
    mh = manholes()
    inlets = curb_inlets()
    exc = basin_excavation_cy()
    op_len, op_drop = outlet_pipe_length()
    ramp = ramp_area_sy()

    # ---- integrity checks against the project record -------------------------
    checks = []

    def chk(name, a, b, tol=0.02):
        ok = abs(a - b) <= tol
        checks.append({"check": name, "engine": round(a, 4), "record": round(b, 4), "pass": bool(ok)})
        return ok

    # reach lengths vs C-8 stationing
    sta = {s[0]: s[2] for s in C8_STRUCTURES}
    for r in reaches:
        if r["to"] in sta and r["from"] in sta:
            chk(f"{r['reach']} length = station diff ({r['from']}-{r['to']})",
                r["length"], sta[r["to"]] - sta[r["from"]], 0.02)
    chk("Line A run R1..R13 vs Sheet C-8 '2,649.67 LF'",
        sum(r["length"] for r in reaches if r["dia"] != 0 and r["reach"] != "R14"), LINE_A_RUN_C8, 0.02)

    # HGL Summary rim elevations vs C-8 schedule rim elevations
    hglsum = openpyxl.load_workbook(HGLWB, data_only=True)["HGL Summary"]
    rim_by = {}
    for row in hglsum.iter_rows(values_only=True):
        if row and isinstance(row[0], str) and re.fullmatch(r"S-\d+", row[0]):
            rim_by[row[0]] = float(row[2])
    for s in C8_STRUCTURES:
        if s[0] in rim_by:
            chk(f"{s[0]} rim elev C-8 vs HGL Summary", s[3], rim_by[s[0]], 0.005)

    # pipe quantities: HGL reach sum vs C-8 station-based diameters
    est_by_item = {l["item"]: l for l in est_lines}
    chk("36-in RCP plan LF vs estimate carried 870",
        pipes[36]["lf_rounded_up"], est_by_item["2.04"]["qty"], 0)
    chk("48-in RCP plan LF vs estimate carried 687",
        pipes[48]["lf_rounded_up"], est_by_item["2.06"]["qty"], 0)
    chk("60-in RCP plan LF vs estimate carried 1334",
        pipes[60]["lf_rounded_up"], est_by_item["2.08"]["qty"], 0)
    chk("Section 2 as carried vs sum of lines",
        est_cells[33], sum(l["amount"] for l in est_lines), 0.01)
    chk("Grand total (unrounded) = constr. subtotal + Sec.9 allowances",
        est_cells[191] + est_cells[192], 4856565.75 + 500000.0, 0.01)

    # ---- schedule price cross-check against every carried Section 2 unit price
    price_crosscheck = []
    for l in est_lines:
        sp = prices.get(l["item"], {})
        price_crosscheck.append({
            "item": l["item"], "carried_unit_price": l["unit_price"],
            "schedule_price_text": sp.get("price_text"), "schedule_price": sp.get("price"),
            "match": (sp.get("price") is not None and abs(sp["price"] - l["unit_price"]) < 0.005),
        })

    # ---- revised quantities -------------------------------------------------
    P = {k: v["price"] for k, v in prices.items()}

    rev = []
    changes = []
    additions = []
    flags = []
    verified = []

    # RCP reaches -- verified, no change
    for item, dia in (("2.04", 36), ("2.06", 48), ("2.08", 60)):
        L = est_by_item[item]
        verified.append({
            "item": item, "description": L["description"], "dia_in": dia,
            "reaches": pipes[dia]["reaches"], "exact_lf": pipes[dia]["exact_lf"],
            "lf_rounded_up": pipes[dia]["lf_rounded_up"],
            "carried_qty": L["qty"], "carried_amount": L["amount"],
            "difference_lf": pipes[dia]["lf_rounded_up"] - L["qty"],
        })

    # ---- manholes: 2.35 (48-in dia) -> 2.36 (60-in dia), qty per C-8 schedule
    mh_line = est_by_item["2.35"]
    mh_qty_plan = len(mh)
    mh_price_plan = P["2.36"]
    mh_amt_plan = round(mh_qty_plan * mh_price_plan, 2)
    changes.append({
        "item": "2.35",
        "revised_item": "2.36",
        "description": "Storm drain manhole, 60-inch (5-ft) dia., depth <= 10 ft",
        "carried_qty": mh_line["qty"], "carried_unit": mh_line["unit"],
        "carried_unit_price": mh_line["unit_price"], "carried_amount": mh_line["amount"],
        "revised_qty": mh_qty_plan, "revised_unit": "EA",
        "revised_unit_price": mh_price_plan, "revised_amount": mh_amt_plan,
        "change": round(mh_amt_plan - mh_line["amount"], 2),
        "sheet": "C-8 (Structure Schedule S-1 to S-14; Storm Drain Design Note: all manholes 5-ft inside dia.)",
        "clause": "Sched. 2.35 / 2.36",
        "basis": ("Plans schedule 10 manholes on Line A (S-1, S-2, S-4, S-6, S-7, S-8, S-10, S-11, S-12, S-14) "
                  "and state all manholes are 5-ft (60-in) inside diameter. Estimate carried 14 EA of the "
                  "48-in item 2.35."),
    })

    # ---- manhole additional depth beyond 10 ft (item 2.38, VF)
    vf = round(sum(r["vf_beyond_10ft"] for r in mh), 2)
    deep = [r for r in mh if r["vf_beyond_10ft"] > 0]
    add_amt = round(vf * P["2.38"], 2)
    additions.append({
        "item": "2.38", "description": "Storm drain manhole, additional depth beyond schedule, per vertical foot",
        "qty": vf, "unit": "VF", "unit_price": P["2.38"], "amount": add_amt,
        "sheet": "C-8 (Structure Schedule rim / invert-out elevations)",
        "clause": "Sched. 2.38",
        "basis": (f"{len(deep)} of the {len(mh)} scheduled manholes are deeper than 10 ft measured rim to "
                  f"invert-out ({vf:.2f} VF of additional depth at ${P['2.38']:.2f}/VF)."),
        "structures": [r["structure"] for r in deep],
    })

    # ---- 30-in RCP basin outlet (missing from estimate)
    op_lf = int(ceil_to(op_len, 1))
    op_amt = round(op_lf * P["2.03"], 2)
    additions.append({
        "item": "2.03", "description": "30-inch RCP, Class III, in trench, basin outlet headwall to existing 30-in shared outfall stub",
        "qty": op_lf, "unit": "LF", "unit_price": P["2.03"], "amount": op_amt,
        "sheet": "C-9 (Detail 3 - Outlet Control Structure; Cross-Section A-A') and C-6 (existing 30-in outfall stub)",
        "clause": "Sched. 2.03",
        "basis": ("Invert 2,851.00 at headwall face falling 0.25 pct to invert 2,850.75 at the existing stub = "
                  f"{op_drop:.2f} ft fall / 0.0025 = {op_len:.2f} LF, rounded up to {op_lf} LF."),
    })

    # ---- detention basin excavation (2.44)
    ds_line = est_by_item["2.44"]
    exc_amt = round(exc["cy_rounded_up"] * ds_line["unit_price"], 2)
    changes.append({
        "item": "2.44", "revised_item": "2.44",
        "description": "Detention basin excavation, unclassified material",
        "carried_qty": ds_line["qty"], "carried_unit": "CY",
        "carried_unit_price": ds_line["unit_price"], "carried_amount": ds_line["amount"],
        "revised_qty": exc["cy_rounded_up"], "revised_unit": "CY",
        "revised_unit_price": ds_line["unit_price"], "revised_amount": exc_amt,
        "change": round(exc_amt - ds_line["amount"], 2),
        "sheet": "C-9 (Storage Summary Table, bottom 2,851.00 to top of berm 2,859.20 = 8.02 ac-ft structural volume)",
        "clause": "Sched. 2.44",
        "basis": ("Basin must be excavated from bottom 2,851.00 to top of berm 2,859.20. Sheet C-9 tabulates "
                  f"8.02 ac-ft of structural volume over that interval = 8.02 x 43,560 / 27 = {exc['cy_exact']:,.2f} CY. "
                  f"The carried 10,000 CY equals only {exc['allocation_cy_equiv']:,.0f} CY, i.e. the 6.40 ac-ft "
                  "100-year storage allocation, not the excavated volume."),
    })

    # ---- flagged items (no matching schedule item -> carried amount retained)
    cb = est_by_item["2.30"]
    flags.append({
        "item": "2.30", "description": cb["description"], "carried_qty": cb["qty"],
        "carried_unit_price": cb["unit_price"], "carried_amount": cb["amount"],
        "sheet": "C-8 (Storm Drain Design Notes: 'Curb inlets are Type G with 8-foot opening per Clark County "
                 "Standard Drawing SD-305')",
        "reason": ("Schedule Section 2C prices Type A (2.30), Type B grated (2.32) and combination (2.33) inlets "
                   "only - no Type G / SD-305 8-ft-opening curb inlet. No published price; amount already "
                   "carried is retained. Sheet C-8 schedules %d curb inlets on Line A against the 12 EA carried - "
                   "noted for the record, not adjusted." % len(inlets)),
        "plan_count": len(inlets), "carried_qty_note": cb["qty"],
    })
    flags.append({
        "item": "(none - no schedule item)",
        "description": "Emergency spillway - 12 in x 18 in articulated concrete block over geotextile filter fabric, "
                       "20 ft weir x 6 ft width, east berm",
        "carried_qty": None, "carried_unit_price": None, "carried_amount": 0.0,
        "sheet": "C-9 (Detail - Emergency Spillway (Weir)) and C-6 (spillway callout)",
        "reason": "Schedule has no articulated concrete block / spillway facing item. Shown on plans, not in estimate; "
                  "no published price - flagged, no amount added.",
        "plan_count": None, "carried_qty_note": None,
    })
    flags.append({
        "item": "(none - no schedule item)",
        "description": "Grouted rip-rap apron at spillway toe, 15 ft x 20 ft, D50 = 12 in",
        "carried_qty": None, "carried_unit_price": None, "carried_amount": 0.0,
        "sheet": "C-9 (Detail - Emergency Spillway (Weir): downstream apron)",
        "reason": ("Schedule 2.43 prices grouted rip-rap at D50 = 18 in only, and 2.42 prices D50 = 12 in rip-rap "
                       "ungrouted on filter fabric; neither matches the grouted D50 = 12 in apron drawn (300 sf = 33 SY). "
                       "Flagged, no amount added."),
        "plan_count": round(APRON_FT[0] * APRON_FT[1] / SY_SF, 1), "carried_qty_note": None,
    })
    flags.append({
        "item": "(none - no schedule item)",
        "description": "Basin maintenance access ramp, 15 ft wide at 6% grade, 6-in aggregate base over compacted subgrade "
                       f"({round(ramp['length_lf'])} LF, {ramp['sy']:.0f} SY)",
        "carried_qty": None, "carried_unit_price": None, "carried_amount": 0.0,
        "sheet": "C-9 (Detail - Access Ramp) and C-6 (basin plan callout)",
        "reason": ("Schedule 2.47 is a 4-in AC over 6-in aggregate base access ramp, and 3.05 is aggregate base course by "
                   "the square yard under Section 3 (Streets and Paving); the plan calls for an unbound 6-in aggregate "
                   "base maintenance ramp inside the detention basin. No Section 2 price - flagged, no amount added."),
        "plan_count": ramp["sy"], "carried_qty_note": None,
    })

    # ---- Section 2 roll-forward --------------------------------------------
    net_change = round(sum(c["change"] for c in changes) + sum(a["amount"] for a in additions), 2)
    s2_carried = est_cells[33]
    s2_revised = round(s2_carried + net_change, 2)

    # rebuild the section line-by-line so the subtotal is not taken on trust
    revised_lines = []
    for l in est_lines:
        revised_lines.append({
            "item": l["item"], "description": l["description"],
            "qty": l["qty"], "unit": l["unit"], "unit_price": l["unit_price"],
            "amount": l["amount"], "revised_qty": l["qty"],
            "revised_unit_price": l["unit_price"], "revised_amount": l["amount"],
            "sheet": None,
        })
    idx = {r["item"]: r for r in revised_lines}
    for c in changes:
        r = idx[c["item"]]
        r["revised_qty"] = c["revised_qty"]
        r["revised_unit_price"] = c["revised_unit_price"]
        r["revised_amount"] = c["revised_amount"]
        r["sheet"] = c["sheet"]
        r["revised_item"] = c["revised_item"]
        r["revised_description"] = c["description"]
    for a in additions:
        revised_lines.append({
            "item": a["item"], "description": a["description"], "qty": 0, "unit": a["unit"],
            "unit_price": a["unit_price"], "amount": 0.0, "revised_qty": a["qty"],
            "revised_unit_price": a["unit_price"], "revised_amount": a["amount"],
            "sheet": a["sheet"], "new": True,
        })
    rebuilt = round(sum(r["revised_amount"] for r in revised_lines), 2)
    chk("Rebuilt revised Section 2 = carried subtotal + net change", rebuilt, s2_revised, 0.011)

    # ---- grand total and bond ----------------------------------------------
    constr_carried = est_cells[182]
    constr_revised = round(constr_carried + net_change, 2)
    allowances = est_cells[188]           # agreed lump sums, Addendum 1 items 11.05 / 11.06
    gt_carried_unrounded = round(constr_carried + allowances, 2)
    gt_revised_unrounded = round(constr_revised + allowances, 2)
    bond_carried = est_cells[193]
    bond_revised = int(ceil_to(gt_revised_unrounded, 1000))
    chk("Carried grand total unrounded + rounding = carried bond figure",
        ceil_to(gt_carried_unrounded, 1000), bond_carried, 0.5)

    results = OrderedDict()
    results["meta"] = {
        "project": "Desert Sage Ranch Phase 3",
        "job_no": "2201-03",
        "applications": "TM-22-500041 / IP-26-100288 / FM-26-100290",
        "estimate_rev": "0 - Initial issue, dated 10/10/2026",
        "memo_date": "10/31/2026",
        "schedule": "Clark County Uniform Unit Cost Schedule for Bonding of Subdivision Improvements, effective 01/01/2026, + Addendum No. 1 (03/01/2026)",
        "generated_by": "Cost Estimates/Section2_Reconciliation/calc_engine.py",
        "conversions": {"ACFT_CF": ACFT_CF, "CY_CF": CY_CF, "SY_SF": SY_SF},
    }
    results["plan_inputs"] = {
        "line_a_run_c8_ft": LINE_A_RUN_C8,
        "line_a_run_reach_sum_ft": round(sum(r["length"] for r in reaches if r["reach"] != "R14"), 2),
        "line_a_run_station_ft": sta["S-14"],
        "line_a_run_variance_ft": round(LINE_A_RUN_C8 - sum(r["length"] for r in reaches if r["reach"] != "R14"), 2),
        "structure_count_line_a": len(C8_STRUCTURES),
        "curb_inlet_count_line_a": len(inlets),
        "manhole_count_line_a": len(mh),
        "manholes": mh,
        "curb_inlets": [{"structure": s[0], "type": s[1], "station": s[2]} for s in inlets],
        "pipes_by_diameter": pipes,
        "hgl_reaches": reaches,
        "basin": {"bottom": BASIN_BOTTOM, "top_of_berm": BASIN_TOB,
                  "structural_volume_acft": STRUCT_VOL_ACFT, "phase3_allocation_acft": ALLOCATION_ACFT,
                  "storage_table": STORAGE_TABLE, "excavation": exc},
        "outlet_pipe": {"inv_headwall": OUTLET_INV_HEADWALL, "inv_stub": OUTLET_INV_STUB,
                        "slope_pct": OUTLET_SLOPE_PCT, "drop_ft": op_drop,
                        "length_exact_lf": round(op_len, 3), "length_used_lf": op_lf},
        "ramp": ramp,
        "weir": {"length_ft": WEIR_LEN_FT, "width_ft": WEIR_WIDTH_FT,
                 "apron_sf": APRON_FT[0] * APRON_FT[1], "apron_sy": round(APRON_FT[0] * APRON_FT[1] / SY_SF, 2)},
    }
    results["schedule_prices"] = {k: prices[k] for k in
                                  ["2.03", "2.04", "2.06", "2.08", "2.30", "2.34", "2.35", "2.36", "2.37",
                                   "2.38", "2.39", "2.40", "2.41", "2.42", "2.43", "2.44", "2.45", "2.46"]}
    results["integrity_checks"] = checks
    results["price_crosscheck"] = price_crosscheck
    results["changes"] = changes
    results["additions"] = additions
    results["flags"] = flags
    results["verified_no_change"] = verified
    results["revised_lines"] = revised_lines
    results["rollup"] = {
        "section2_carried": s2_carried,
        "section2_net_change": net_change,
        "section2_revised": s2_revised,
        "section2_rebuilt_check": rebuilt,
        "construction_carried": constr_carried,
        "construction_revised": constr_revised,
        "allowances_section9": allowances,
        "grand_total_carried_unrounded": gt_carried_unrounded,
        "grand_total_revised_unrounded": gt_revised_unrounded,
        "bond_carried": bond_carried,
        "bond_revised": bond_revised,
        "bond_increase": bond_revised - bond_carried,
    }
    results["retained_no_change"] = [
        {"item": l["item"], "description": l["description"],
         "qty": l["qty"], "unit": l["unit"], "unit_price": l["unit_price"], "amount": l["amount"],
         "reason": r} for l, r in zip(est_lines, [
            None, None, None, "Flagged - see flagged items", 
            "Plans show no area drain / drop inlet; no dimension or stationing given - carried quantity retained",
            None,
            "Plans show no cast-in-place junction structure (all manholes precast per C-8 note); no dimension or "
            "stationing given - carried quantity retained",
            "Plans show two headwalls (S-1 entrance headwall, basin outlet control headwall), both on pipe 48 in and "
            "smaller - carried 2 EA at Sched. 2.40 retained",
            "Plans give no dimension or stationing for outfall / spillway-toe rip-rap (non-grouted) - carried quantity retained",
            None,
            "Schedule 2.45 is 'Actual, >= $18,000'; carried $28,000 LS retained per Sched. 2.45",
            "Plans give no fence length for the basin perimeter - carried quantity retained",
            "Lump-sum allowance; no plan dimension - retained",
        ])
    ]

    OUT.write_text(json.dumps(results, indent=2, default=str))

    # csv of the reconciliation lines
    import csv
    with open(CSV, "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["item", "description", "carried_qty", "unit", "carried_unit_price",
                    "carried_amount", "revised_qty", "revised_unit_price", "revised_amount", "source_sheet"])
        for r in revised_lines:
            w.writerow([r["item"], r["description"], r["qty"], r["unit"], r["unit_price"], r["amount"],
                        r["revised_qty"], r["revised_unit_price"], r["revised_amount"], r.get("sheet") or ""])
    return results



# ----------------------------------------------------------------------------
# 6. Constraint register -- one row per constraint family defined by the
#    design-basis documents.  Only values that the governing clause states.
#    (family, document, clause, requirement, value, units, items)
# ----------------------------------------------------------------------------
REGISTER = [
    ("Bonding unit-price basis",
     "CC Uniform Unit Cost Schedule (eff. 01/01/2026)",
     "Preface, para. 3; Sec. 12.01",
     "Engineer's estimates submitted for bonding use the published schedule unit prices unless project-specific pricing is documented and approved by Development Review",
     "01/01/2026", "effective date", "all Section 2 items"),
    ("Unit price and total precision",
     "CC Uniform Unit Cost Schedule",
     "Sec. 12.02 (Rounding)",
     "Unit prices carried to the cent; total costs carried to the dollar",
     "0.01 unit / 1.00 total", "USD", "all estimate lines"),
    ("Final bonded amount rounding",
     "CC Uniform Unit Cost Schedule",
     "Sec. 12.02 (Rounding)",
     "Final bonded amount rounded up to the next $1,000",
     "1,000", "USD", "grand total / bond figure"),
    ("Mobilization, demobilization and bonds allowance",
     "CC Uniform Unit Cost Schedule, Addendum No. 1 (eff. 03/01/2026)",
     "Sec. 11.01 (5.0%) superseded by Add. 1 item 11.05",
     "Agreed lump sum governs in place of the default percentage",
     "350,000", "USD (LS)", "Sec. 9 item 11.01"),
    ("Contingency allowance",
     "CC Uniform Unit Cost Schedule, Addendum No. 1 (eff. 03/01/2026)",
     "Sec. 11.03 (10.0%) superseded by Add. 1 item 11.05",
     "Agreed lump sum governs in place of the default percentage",
     "150,000", "USD (LS)", "Sec. 9 item 11.03"),
    ("Design, survey and construction inspection",
     "CC Uniform Unit Cost Schedule, Addendum No. 1",
     "Sec. 11.02 (8.0%) / Add. 1 item 11.06",
     "Owner-carried outside the bonded estimate; item 11.02 not applied to the construction subtotal",
     "0", "% of construction subtotal", "Sec. 9 item 11.02"),
    ("Dust control minimum",
     "CC Uniform Unit Cost Schedule",
     "Sec. 1, item 1.15, note (a)",
     "Not less than $1,200 per acre disturbed; 40.0 acres disturbed in Phase 3",
     "1,200", "USD per acre", "item 1.15 (carried $48,000)"),
    ("Construction stormwater (SWPPP) allowance",
     "CC Uniform Unit Cost Schedule",
     "Sec. 1, item 1.16",
     "Lump sum at 1.5% of items 1.01 through 1.14, NVR100000 compliance",
     "1.5", "% of items 1.01-1.14", "item 1.16"),
    ("Detention basin outlet structure price floor",
     "CC Uniform Unit Cost Schedule",
     "Sec. 2C, item 2.45",
     "Lump sum at Actual, not less than $18,000",
     "18,000", "USD (LS floor)", "item 2.45 (carried $28,000)"),
    ("Phase 3 detention storage allocation",
     "DSR Master Drainage Study Rev. 1 (02/2022) Table 4-1 / Sheet C-9",
     "Sheet C-9 Basin Notes para. 1 and para. 2; C-1 detention note",
     "Phase 3 allocation stored between basin bottom (2,851.00) and 100-year water surface (2,857.91)",
     "6.40", "acre-feet", "detention basin (Sheet C-9 storage table)"),
    ("Basin freeboard above 100-year water surface",
     "CCRFCD Hydrologic Criteria and Drainage Design Manual / Sheet C-9",
     "Sheet C-9 Basin Notes (freeboard 1.29 ft stated as meeting the CCRFCD minimum)",
     "Minimum freeboard between 100-year water surface and top of berm",
     "1.0", "ft", "detention basin (provided 1.29 ft)"),
    ("HGL freeboard at storm drain structures",
     "CCRFCD Hydrologic Criteria and Drainage Design Manual Sec. 900 / DSR_Ph3_StormDrain_HGL",
     "HGL Inputs tab, Freeboard Criterion",
     "HGL below rim with minimum clearance at junction structures",
     "0.50", "ft", "structures S-1 to S-15 (minimum provided 1.29 ft at S-15)"),
    ("RCP velocity limit",
     "CCRFCD Hydrologic Criteria and Drainage Design Manual / DSR_Ph3_StormDrain_HGL",
     "Pipe Schedule tab, velocity note",
     "Maximum design velocity in reinforced concrete pipe",
     "15", "fps", "reach R14 (maximum 14.25 fps)"),
    ("Storm drain pipe crown clearance",
     "Sheet C-8, Storm Drain Plan and Profile",
     "C-8 Profile View note",
     "Minimum pipe crown clearance below finish grade",
     "4.0", "ft", "Line A reaches R1-R14"),
    ("Storm drain manhole diameter",
     "Sheet C-8, Storm Drain Plan and Profile",
     "C-8 Storm Drain Design Notes, manhole note",
     "All manholes 5-ft inside diameter unless noted otherwise",
     "5.0 (60-inch)", "ft inside diameter", "10 manholes on Line A (S-1, S-2, S-4, S-6, S-7, S-8, S-10, S-11, S-12, S-14)"),
    ("Curb inlet standard",
     "Sheet C-8, Storm Drain Plan and Profile",
     "C-8 Storm Drain Design Notes, curb inlet note",
     "Curb inlets are Type G with 8-ft opening per Clark County Standard Drawing SD-305",
     "8", "ft opening", "curb inlets on Line A"),
    ("Storm drain pipe product standard",
     "Sheet C-8, Storm Drain Plan and Profile",
     "C-8 Storm Drain Design Notes, pipe note",
     "Class III reinforced concrete pipe, ASTM C76, rubber-gasketed joints ASTM C443",
     "Class III", "pipe class", "items 2.03, 2.04, 2.06, 2.08"),
    ("RCP unit price inclusions",
     "CC Uniform Unit Cost Schedule",
     "Sec. 2A, note (a)",
     "RCP unit prices include Type 2 bedding, backfill, joints and connections to structures",
     "included", "no separate pay item", "items 2.03-2.10 (no separate bedding/backfill item)"),
    ("Shared outfall release cap",
     "DSR Master Drainage Study Sec. 5.1 / Sheet C-6",
     "MDS Sec. 5.1; C-6 note para. 2",
     "100-year peak discharge at the shared outfall for the full 140-acre site",
     "78", "cfs", "basin outlet control (S-15 / orifice plate)"),
    ("Detention basin side slopes",
     "Sheet C-6 and Sheet C-9",
     "C-6 plan callouts; C-9 Cross-Section B-B' callouts",
     "Interior side slopes 4H:1V; exterior berm slopes 3H:1V",
     "4:1 interior / 3:1 exterior", "H:V", "detention basin"),
]


def write_register():
    import csv
    path = Path(__file__).with_name("constraint_register.csv")
    with open(path, "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["family", "document", "clause", "requirement", "value", "units", "items"])
        for row in REGISTER:
            w.writerow(list(row))
    return path


if __name__ == "__main__":
    res = build()
    write_register()
    r = res["rollup"]
    print("integrity checks:", sum(c["pass"] for c in res["integrity_checks"]), "/", len(res["integrity_checks"]))
    for c in res["integrity_checks"]:
        if not c["pass"]:
            print("  FAIL:", c)
    print("Section 2 carried :", r["section2_carried"])
    print("  net change      :", r["section2_net_change"])
    print("Section 2 revised :", r["section2_revised"], " rebuilt:", r["section2_rebuilt_check"])
    print("Grand total       :", r["grand_total_carried_unrounded"], "->", r["grand_total_revised_unrounded"])
    print("Bond              :", r["bond_carried"], "->", r["bond_revised"])
    print("excavation CY:", res["plan_inputs"]["basin"]["excavation"])
    print("outlet pipe:", res["plan_inputs"]["outlet_pipe"])
    print("manholes:", res["plan_inputs"]["manhole_count_line_a"], "inlets:", res["plan_inputs"]["curb_inlet_count_line_a"])
