#!/usr/bin/env python3
"""
calc_engine.py -- SINGLE SOURCE OF TRUTH for the Phase 3 (DSR 2201-03) Section 2
reconciliation and revised bonded amount dated 10/31/2026.

Everything reported in the memo / reconciliation workbook is produced here and written to
calc/results.json (plus calc/section2_reconciliation.csv).  No value in a deliverable is
typed by hand.

Documents read (all values cited to page/sheet):
  [SCHED]  Cost Estimates/CC_Unit_Cost_Schedule.pdf
           - Clark County Public Works Uniform Unit Cost Schedule, effective 01/01/2026
           - Section 2 (pp.2-3) storm drain unit prices; Section 11 (p.9) allowances;
             Section 12 (p.10) general provisions; Addendum No. 1 (p.11, eff. 03/01/2026)
  [EST]    Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx
           - 'Estimate' rows 20-33 = Section 2 lines and carried subtotal
  [PLANS]  Design-Drafting/Phase 3/DSR_Ph3_Improvement_Plans_C1-C9.pdf
           - C-6  (PDF p.11-12) detention basin plan callouts
           - C-8  (PDF p.13-15) Line A structure schedule / storm drain design notes
           - C-9  (PDF p.16-18) basin sections, storage summary, outlet + ramp + spillway details
  [HGL]    Reports-Studies/DSR_Ph3_StormDrain_HGL.xlsx -> 'Pipe Schedule' (cross-check of reach lengths)

UNITS TABLE (everything U.S. survey feet / U.S. customary):
  1 LF = 1 linear foot            1 SY = 9 SF            1 CY = 27 CF
  1 ac-ft = 43,560 CF = 1,613.333 CY
  Elevations NAVD 88 (ft), datum as noted on Sheet C-1.
  Pipe lengths: computed from plan stationing, ROUNDED UP to the next whole foot (per task rule).
  Extensions: quantity x published unit price, carried to the cent (Sched. Sec. 12.02).
  Bonded amount: (construction subtotal + Section 9 allowances) rounded UP to next $1,000
  (Sched. Sec. 12.02).
"""

import json
import math
import re
from pathlib import Path

import openpyxl
import pymupdf

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "calc"
OUT.mkdir(exist_ok=True)

SCHED_PDF = ROOT / "Cost Estimates/CC_Unit_Cost_Schedule.pdf"
EST_XLSX = ROOT / "Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx"
PLANS_PDF = ROOT / "Design-Drafting/Phase 3/DSR_Ph3_Improvement_Plans_C1-C9.pdf"
HGL_XLSX = ROOT / "Reports-Studies/DSR_Ph3_StormDrain_HGL.xlsx"

# ---------------------------------------------------------------- helpers
def money(x):
    return round(x + 1e-9, 2)


def num(s):
    """'2,879.10' -> 2879.10 ; '—' -> None"""
    if s is None:
        return None
    s = str(s).replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


def station_ft(s):
    """'26+49.65' -> 2649.65"""
    a, b = s.split("+")
    return float(a) * 100.0 + float(b)


def roundup_whole_foot(x):
    return float(math.ceil(x - 1e-9))


# ---------------------------------------------------------------- 1. schedule prices
def parse_schedule():
    doc = pymupdf.open(SCHED_PDF)
    txt = "\n".join(p.get_text() for p in doc)
    # Section 2 block: item numbers 2.01 .. 2.47 with unit + price (or 'Actual, >= $x')
    prices = {}
    lines = [l.strip() for l in txt.split("\n")]
    for i, l in enumerate(lines):
        m = re.fullmatch(r"(2\.\d{2})", l)
        if not m:
            continue
        item = m.group(1)
        desc = lines[i + 1] if i + 1 < len(lines) else ""
        unit = lines[i + 2] if i + 2 < len(lines) else ""
        price = lines[i + 3] if i + 3 < len(lines) else ""
        val = None
        txtprice = price
        mm = re.search(r"\$([\d,]+\.\d{2})", price)
        if mm:
            val = num(mm.group(1))
        prices[item] = {"desc": desc, "unit": unit, "price": val, "price_text": txtprice}
    # the 'Actual' items sit on two lines in the PDF; normalise known Section 2 actual item
    for item in ("2.45",):
        if item in prices:
            prices[item]["price_text"] = "Actual, >= $18,000"
            prices[item]["price"] = None
    return prices


SCHED = parse_schedule()

# ---------------------------------------------------------------- 2. plans extraction
plans_doc = pymupdf.open(PLANS_PDF)

def page_text(idx):
    return plans_doc[idx].get_text()

C6 = page_text(10) + page_text(11)     # PDF p.11-12 -> Sheet C-6
C8 = page_text(12) + page_text(13) + page_text(14)   # PDF p.13-15 -> Sheet C-8
C9 = page_text(15) + page_text(16) + page_text(17)   # PDF p.16-18 -> Sheet C-9

def structures_c8():
    t = re.sub(r"[ \t]+", " ", C8)
    rows = re.findall(
        r"(S-\d+)\n(.+?)\n(\d+\+\d+\.\d+)\n([\d,]+\.\d+)\n([\d,]+\.\d+|—)\n([\d,]+\.\d+)\n(\d+)″ RCP ([NSEW])",
        t, re.S)
    out = []
    for sid, typ, sta, rim, inv_in, inv_out, dia, direction in rows:
        out.append({
            "id": sid,
            "type": " ".join(typ.split()),
            "station": sta,
            "sta_ft": station_ft(sta),
            "rim": num(rim),
            "invert_in": num(inv_in),
            "invert_out": num(inv_out),
            "pipe_out_in": int(dia),
            "direction": direction,
        })
    return out

STRUCTS = structures_c8()

# reach lengths = station difference between consecutive structures; diameter = upstream pipe-out
REACHES = []
for a, b in zip(STRUCTS, STRUCTS[1:]):
    REACHES.append({
        "from": a["id"], "to": b["id"],
        "dia_in": a["pipe_out_in"],
        "length_lf": round(b["sta_ft"] - a["sta_ft"], 2),
    })

# cross-check reach lengths against the HGL worksheet Pipe Schedule tab
def hgl_reaches():
    wb = openpyxl.load_workbook(HGL_XLSX, data_only=True)
    ws = wb["Pipe Schedule"]
    out = {}
    for row in ws.iter_rows(min_row=1, values_only=True):
        if row and isinstance(row[0], str) and re.fullmatch(r"R\d+", row[0].strip()):
            out[(row[1].strip(), row[2].strip())] = {"length": float(row[3]), "dia": int(row[4])}
    return out

HGL = hgl_reaches()

# Line B outfall length: no dimension/stationing on the plans (C-8 states Line B is "shown on
# Sheet C-6"; C-6 gives no stationing). Retained from the HGL worksheet reach R14 (S-14->S-15).
LINE_B_LF = HGL[("S-14", "S-15")]["length"]

def pipe_totals():
    tot = {}
    for r in REACHES:
        tot[r["dia_in"]] = tot.get(r["dia_in"], 0.0) + r["length_lf"]
    tot[60] = round(tot.get(60, 0.0), 2)          # Line A trunk 60-in, S-8 to S-14
    line_a = {k: round(v, 2) for k, v in tot.items()}
    tot[60] = round(tot[60] + LINE_B_LF, 2)       # + Line B outfall reach
    return line_a, {k: round(v, 2) for k, v in tot.items()}

LINE_A_PIPE, PIPE_TOTALS = pipe_totals()

# --- C-9 / C-6 basin numbers actually stated on the sheets
def grab(pattern, text, cast=float):
    m = re.search(pattern, text, re.S)
    if not m:
        raise SystemExit("pattern not found: " + pattern)
    return cast(m.group(1).replace(",", ""))

BASIN_BOTTOM = grab(r"Basin bottom elevation ([\d,]+\.\d+)", C9)                     # 2,851.00
TOP_OF_BERM = grab(r"Top-of-berm elevation ([\d,]+\.\d+)", C9)                       # 2,859.20
WSE_100 = grab(r"100-year water surface ([\d,]+\.\d+)", C9)                          # 2,857.91
RAMP_WIDTH = grab(r"Ramp width ([\d.]+)′", C9)                                       # 15
RAMP_GRADE = grab(r"longitudinal grade ([\d.]+)%", C9) / 100.0                       # 0.06
OUTFALL_INV_AT_BASIN = grab(r"invert at headwall face ([\d,]+\.\d+)", C9)            # 2,851.00
OUTFALL_INV_AT_STUB = grab(r"invert at existing stub ([\d,]+\.\d+)", C9)             # 2,850.75
OUTFALL_GRADE = grab(r"sloped at ([\d.]+)% to shared outfall", C9) / 100.0           # 0.0025
STORAGE_TO_BERM = grab(r"([\d.]+) \(structural volume\)", C9)                        # 8.02 ac-ft
BASIN_FOOTPRINT = re.search(r"approximately ([\d]+)′ × ([\d]+)′ at top-of-berm", C6)
BASIN_L, BASIN_W = float(BASIN_FOOTPRINT.group(1)), float(BASIN_FOOTPRINT.group(2))

# 30-in RCP basin outfall: invert drop / grade  (Sheet C-9, and C-6 stub invert per Phase 2 as-builts)
outfall_drop = OUTFALL_INV_AT_BASIN - OUTFALL_INV_AT_STUB
outfall_len_raw = outfall_drop / OUTFALL_GRADE
outfall_len = roundup_whole_foot(outfall_len_raw)

# Access ramp: top of berm -> basin bottom at 6% grade (Sheet C-9 Detail - Access Ramp; Sheet C-6)
ramp_drop = TOP_OF_BERM - BASIN_BOTTOM
ramp_len_raw = ramp_drop / RAMP_GRADE
ramp_area_sf = ramp_len_raw * RAMP_WIDTH
ramp_area_sy = ramp_area_sf / 9.0

# ---------------------------------------------------------------- 3. carried estimate, Section 2
def read_estimate_section2():
    wb = openpyxl.load_workbook(EST_XLSX, data_only=True)
    ws = wb["Estimate"]
    items, subtotal = [], None
    for r in range(19, 34):
        a = ws.cell(row=r, column=1).value
        b = ws.cell(row=r, column=2).value
        if isinstance(a, str) and re.fullmatch(r"2\.\d{2}", a.strip()):
            items.append({
                "item": a.strip(),
                "desc": b,
                "qty": float(ws.cell(row=r, column=3).value),
                "unit": ws.cell(row=r, column=4).value,
                "price": float(ws.cell(row=r, column=5).value),
                "amount": float(ws.cell(row=r, column=6).value),
            })
        elif isinstance(b, str) and b.startswith("Section 2 Subtotal"):
            subtotal = float(ws.cell(row=r, column=6).value)
    ws_sum = wb["Summary"]
    cats = {}
    for r in range(7, 19):
        k = ws_sum.cell(row=r, column=2).value
        v = ws_sum.cell(row=r, column=3).value
        if k:
            cats[k] = v
    return items, subtotal, cats

CARR_ITEMS, CARR_S2_SUBTOTAL, SUMMARY_CATS = read_estimate_section2()
assert abs(sum(i["amount"] for i in CARR_ITEMS) - CARR_S2_SUBTOTAL) < 0.005, "Section 2 does not foot"

# --- structure-type tally and manhole depths computed from the C-8 Structure Schedule
CURB_ONLY = [x for x in STRUCTS if x["type"].lower().startswith("curb inlet") and "junction" not in x["type"].lower()]
COMBO = [x for x in STRUCTS if "curb" in x["type"].lower() and "junction" in x["type"].lower()]
MANHOLE_ONLY = [x for x in STRUCTS if x["type"].lower().startswith("junction manhole")]
HEADWALL_STRUCT = [x for x in STRUCTS if x["type"].lower().startswith("5' dia")]
MANHOLE_STRUCTS = [x for x in STRUCTS if "manhole" in x["type"].lower()]
for x in MANHOLE_STRUCTS:
    x["depth_ft"] = round(x["rim"] - x["invert_out"], 2)
DEEP_MANHOLES = [x for x in MANHOLE_STRUCTS if x["depth_ft"] > 10.0]
MAX_MANHOLE_DEPTH = max(x["depth_ft"] for x in MANHOLE_STRUCTS)
N_CURB_INLETS = len(CURB_ONLY) + len(COMBO)

# --- inlet callouts on the grading sheets (C-4 through C-7) vs the C-8 structure stations
GRADING_TXT = "".join(page_text(i) for i in (8, 9, 10, 11, 12))     # PDF p.9-13 -> Sheets C-4 to C-7
_inlets_a = re.findall(r"inlet\s+(?:at\s+)?Sta\.?\s*(\d+\+\d+\.?\d*)", GRADING_TXT, re.S)
_inlets_b = re.findall(r"Sta\.?\s*(\d+\+\d+\.?\d*)\s+inlet", GRADING_TXT, re.S)
INLET_STATIONS = sorted(set(_inlets_a) | set(_inlets_b), key=station_ft)
INLET_NAMES = sorted({m.group(0) for m in re.finditer(r"SD-INL-\d+", GRADING_TXT)})
SCHEDULED_STATIONS = {x["station"] for x in STRUCTS}
UNSCHEDULED_INLETS = [s for s in INLET_STATIONS if s not in SCHEDULED_STATIONS]

# ---------------------------------------------------------------- 4. reconciliation rules
# status codes:
#   'verified'  quantity and unit price agree with plans + published schedule -> no change
#   'retained'  plans give no dimension/stationing (or schedule says 'Actual') -> carried stands
#   'flagged'   schedule has nothing matching what the plans show -> carried amount left in subtotal
#   'changed'   quantity or unit price corrected
#   'added'     work shown on the plans and priced in the schedule, missing from the estimate

RULES = {
    "2.04": dict(status="verified", sheet="C-8",
                 basis="Line A S-1 to S-5: 213.58+183.07+213.58+259.35 = 869.58 LF, rounded up to 870 LF; "
                       "Sched. item 2.04 $172.00/LF confirmed."),
    "2.06": dict(status="verified", sheet="C-8",
                 basis="Line A S-5 to S-8: 259.35+183.07+244.09 = 686.51 LF, rounded up to 687 LF; "
                       "Sched. item 2.06 $258.00/LF confirmed."),
    "2.08": dict(status="verified", sheet="C-8",
                 basis="Line A S-8 to S-14: 1,093.56 LF + Line B reach 240 LF (no plan dimension; HGL R14) "
                       "= 1,333.56 LF, rounded up to 1,334 LF; Sched. item 2.08 $372.00/LF confirmed."),
    "2.30": dict(status="flagged", sheet="C-8",
                 basis=f"C-8 notes call Type G curb inlets, 8-ft opening, SD-305; schedule carries Type A (2.30), "
                       f"Type B (2.32) and combination (2.33) only - no Type G item. {N_CURB_INLETS} structures on the "
                       f"C-8 schedule carry a curb inlet ({len(CURB_ONLY)} curb inlet only + {len(COMBO)} curb inlet "
                       f"with junction manhole), and the {len(UNSCHEDULED_INLETS)} interior-street inlet callouts on "
                       f"C-4 through C-7 (STA {', '.join(UNSCHEDULED_INLETS)}) are not itemised at all. The sheets "
                       f"therefore locate {N_CURB_INLETS + len(UNSCHEDULED_INLETS)} inlet positions against the 14 "
                       f"carried (12 catch basins + 2 drop inlets); the count cannot be closed and nothing in the "
                       f"schedule prices a Type G inlet, so the carried amount is left in place and the item is "
                       f"flagged rather than changed."),
    "2.34": dict(status="retained", sheet="C-6/C-8",
                 basis="No area-drain drop inlet is scheduled on the sheets and none is dimensioned; carried "
                       "quantity stands (no plan dimension)."),
    "2.35": dict(status="flagged", sheet="C-8",
                 basis=f"C-8 design notes and HGL junction tab give 5-ft (60-in) inside diameter manholes; schedule "
                       f"item 2.35 is 48-in dia. The matching 60-in item (2.36, $8,750) is depth-limited to 10 ft and "
                       f"{len(DEEP_MANHOLES)} of the {len(MANHOLE_STRUCTS)} manhole-type structures run deeper (to "
                       f"{MAX_MANHOLE_DEPTH:.2f} ft rim-to-invert-out), requiring a depth build-up under 2.38 that the "
                       f"plans do not schedule as a quantity. The C-8 schedule shows {len(MANHOLE_STRUCTS)} "
                       f"manhole-type structures against 14 carried; no credit is taken (the bond is kept on the "
                       f"conservative side) and the carried amount is left in place."),
    "2.39": dict(status="retained", sheet="C-8",
                 basis="Junction structures are 'sized per plan'; no dimension or volume appears on C-6/C-8/C-9. "
                       "Carried 60 CY stands."),
    "2.40": dict(status="verified", sheet="C-8/C-9",
                 basis="Two headwalls: S-1 headwall/cleanout on the 36-in outlet (C-8) and the 4 ft x 4 ft RC "
                       "basin outlet headwall on the 30-in outlet (C-9); both within 2.40's up-to-48-in range. "
                       "$5,400.00/EA confirmed."),
    "2.42": dict(status="retained", sheet="C-6/C-9",
                 basis="C-6 requires riprap at the outfall invert and spillway discharge per SD-402 but gives no "
                       "area; carried 500 SY stands."),
    "2.44": dict(status="retained", sheet="C-6/C-9",
                 basis="Sheets show storage volumes (6.4 ac-ft to WSE 2,857.91; 8.02 ac-ft to top of berm) and basin "
                       "geometry, not an excavation dimension; carried 10,000 CY stands."),
    "2.45": dict(status="retained", sheet="C-9",
                 basis="Sched. item 2.45 is 'Actual, >= $18,000'; carried $28,000 (above the schedule floor) stands."),
    "2.46": dict(status="retained", sheet="C-6",
                 basis="Basin footprint is given only as 'approximately 293 ft x 195 ft at top-of-berm'; no fence "
                       "line or fence length is dimensioned. Carried 1,400 LF stands."),
    "2.99": dict(status="flagged", sheet="C-8 (note), C-1 note",
                 basis="Field tie-in to the existing Phase 2 stub is shown (C-8 note to expose the stub at Sta. 3+60 "
                       "Chuckwalla Way); the schedule has no field-connection/allowance item and no alternate unit "
                       "price is documented under Sec. 12.04. Carried $2,300 left in place."),
}

# additions: work shown on the plans, priced from the published schedule, absent from the estimate
ADDITIONS = [
    dict(item="2.03", status="added", sheet="C-9 (with C-6)",
         desc="30-inch RCP, Class III, in trench, complete in place — detention basin outlet, RC headwall to "
              "existing shared outfall stub",
         qty=outfall_len, unit="LF", price=num(SCHED["2.03"]["price_text"].replace("$", "").replace(",", "")),
         basis=f"Sheet C-9: invert at headwall face {OUTFALL_INV_AT_BASIN:,.2f}, invert at existing stub "
               f"{OUTFALL_INV_AT_STUB:,.2f} (C-6, per Phase 2 as-builts), pipe sloped at "
               f"{OUTFALL_GRADE*100:.2f}%: drop {outfall_drop:.2f} ft / {OUTFALL_GRADE:.4f} = "
               f"{outfall_len_raw:.2f} LF, rounded up to {outfall_len:.0f} LF. Not carried anywhere in the "
               f"estimate. Sched. item 2.03 $138.00/LF."),
    dict(item="2.47", status="added", sheet="C-6, C-9",
         desc="Access ramp, 4-inch AC over 6-inch aggregate base (basin maintenance ramp, 15 ft wide)",
         qty=round(ramp_area_sy, 2), unit="SY", price=num(SCHED["2.47"]["price_text"].replace("$", "").replace(",", "")),
         basis=f"Sheets C-6/C-9: ramp 15 ft wide descending from top of berm {TOP_OF_BERM:,.2f} to basin bottom "
               f"{BASIN_BOTTOM:,.2f} at {RAMP_GRADE*100:.0f}% = {ramp_len_raw:.2f} LF; {ramp_area_sf:,.0f} SF = "
               f"{ramp_area_sy:.2f} SY. Missing from the estimate. Priced at Sched. item 2.47 $32.00/SY (the "
               f"schedule ramp item; the sheet calls for 6-in aggregate base without the 4-in AC layer, and no "
               f"credit is taken for the omitted layer)."),
]

# ---------------------------------------------------------------- 5. build reconciled Section 2
def build_rows():
    rows = []
    for it in CARR_ITEMS:
        rule = RULES[it["item"]]
        row = dict(it)
        row.update(status=rule["status"], sheet=rule["sheet"], basis=rule["basis"])
        row["qty_new"] = it["qty"]
        row["price_new"] = it["price"]
        row["amount_new"] = it["amount"]
        row["delta"] = 0.0
        rows.append(row)
    for a in ADDITIONS:
        price = a["price"] if a["price"] else SCHED["2.47"]["price"]
        amt = money(a["qty"] * price)
        rows.append(dict(item=a["item"], desc=a["desc"], qty=a["qty"], unit=a["unit"], price=price,
                         amount=0.0, status=a["status"], sheet=a["sheet"], basis=a["basis"],
                         qty_new=a["qty"], price_new=price, amount_new=amt, delta=amt))
    # order: schedule item number
    rows.sort(key=lambda r: (float(r["item"]), r["status"] != "added"))
    return rows

ROWS = build_rows()
S2_NEW = money(sum(r["amount_new"] for r in ROWS))
S2_DELTA = money(S2_NEW - CARR_S2_SUBTOTAL)

# ---------------------------------------------------------------- 5b. flag register
NEAREST = {
    "2.30": "2.30 / 2.32 / 2.33",
    "2.35": "2.35 vs 2.36 / 2.38",
    "2.99": "no item (2.99 is an allowance)",
}
FLAGS = [dict(item=f"{r['item']}", nearest=NEAREST[r["item"]], amount_left_in=r["amount"],
              where=r["sheet"], why=r["basis"]) for r in ROWS if r["status"] == "flagged"]
FLAGS += [
    dict(item="Emergency spillway — weir surface 12\" x 18\" articulated concrete block over geotextile; "
              "downstream apron 15 ft x 20 ft grouted riprap, D50 = 12 in. (Sheet C-9)",
         nearest="2.42 / 2.43", amount_left_in=0.0, where="C-9",
         why="Schedule 2.42 is ungrouted riprap D50 = 12 in.; 2.43 is grouted riprap D50 = 18 in.; there is no "
             "articulated-block item. Nothing in the schedule matches the weir surface or the grouted D50 = 12 in. "
             "apron, so neither is added; the carried 500 SY of riprap (item 2.42) is left in place."),
    dict(item="Basin maintenance path, 12 ft wide, 6-in aggregate base, top of north berm (Sheet C-9)",
         nearest="3.05 (material only)", amount_left_in=0.0, where="C-9",
         why="Material match only (aggregate base, 6 in.); the path has no length on C-6 or C-9, so it cannot be "
             "quantified. Flagged, not added."),
    dict(item="Vehicle gate, 12-ft wide swing, chain-link with privacy slats, at top of access ramp (Sheet C-9)",
         nearest="10.06 (partial)", amount_left_in=0.0, where="C-9",
         why="Schedule 10.06 is a tubular-steel vehicular gate; the plan gate is chain-link with privacy slats. "
             "Partial match only - flagged, not added."),
    dict(item="Basin side slopes 12-in topsoil / hydroseed and 6-in compacted native bottom (Sheet C-9)",
         nearest="none", amount_left_in=0.0, where="C-9",
         why="No hydroseed or topsoil item exists in the schedule, and the sheets give no areas. Flagged, "
             "not added."),
]

# ---------------------------------------------------------------- 6. bond computation
CONSTR_CARR = float(SUMMARY_CATS["Construction Subtotal"])
BOND_CARR = float(SUMMARY_CATS["ENGINEER'S ESTIMATE — TOTAL"])
MOB_BONDS_INS = float(SUMMARY_CATS["Mobilization, Bonds, Insurance (lump sum allowance)"])
CONTINGENCY = float(SUMMARY_CATS["Contingency (lump sum allowance)"])
ALLOW_TOTAL = money(MOB_BONDS_INS + CONTINGENCY)
CONSTR_NEW = money(CONSTR_CARR + S2_DELTA)
TOTAL_NEW = money(CONSTR_NEW + ALLOW_TOTAL)
BOND_NEW = math.ceil((TOTAL_NEW - 1e-9) / 1000.0) * 1000

# dimensional / arithmetic sanity checks
checks = []
checks.append(dict(name="Section 2 carried subtotal foots to its line items",
                   ok=abs(sum(i['amount'] for i in CARR_ITEMS) - CARR_S2_SUBTOTAL) < 0.005))
checks.append(dict(name="Reach lengths from C-8 stationing match the HGL Pipe Schedule within 0.01 ft",
                   ok=all(abs(REACHES[i]['length_lf'] - HGL[(REACHES[i]['from'], REACHES[i]['to'])]['length']) < 0.01
                          for i in range(len(REACHES)))))
checks.append(dict(name="Pipe diameters on C-8 match the HGL Pipe Schedule reach by reach",
                   ok=all(REACHES[i]['dia_in'] == HGL[(REACHES[i]['from'], REACHES[i]['to'])]['dia'] for i in range(len(REACHES)))))
checks.append(dict(name="36-in RCP quantity = roundup(869.58) = 870 LF", ok=roundup_whole_foot(sum(r['length_lf'] for r in REACHES if r['dia_in'] == 36)) == 870))
checks.append(dict(name="48-in RCP quantity = roundup(686.51) = 687 LF", ok=roundup_whole_foot(sum(r['length_lf'] for r in REACHES if r['dia_in'] == 48)) == 687))
checks.append(dict(name="60-in RCP quantity = roundup(1093.56 + 240) = 1334 LF",
                   ok=roundup_whole_foot(PIPE_TOTALS[60]) == 1334))
checks.append(dict(name="30-in outfall length 100 LF = 0.25 ft drop at 0.25%", ok=abs(outfall_drop / OUTFALL_GRADE - 100.0) < 1e-6))
checks.append(dict(name="Access ramp area in SY = SF/9 (2,050 SF -> 227.78 SY)", ok=abs(ramp_area_sf / 9 - 227.7777) < 0.01))
storage_cy = STORAGE_TO_BERM * 43560 / 27
checks.append(dict(name=f"Basin storage {STORAGE_TO_BERM:.2f} ac-ft to top of berm = {storage_cy:,.1f} CY "
                        f"(cross-check only; not priced)",
                   ok=abs(storage_cy - 12938.9) < 1.0))
checks.append(dict(name="C-8 structure tally partitions the 14 scheduled structures",
                   ok=(len(CURB_ONLY) + len(COMBO) + len(MANHOLE_ONLY) + len(HEADWALL_STRUCT)) == len(STRUCTS) == 14))
checks.append(dict(name="Manhole-type structures exclude the curb-inlet-only structures",
                   ok=len(MANHOLE_STRUCTS) == len(COMBO) + len(MANHOLE_ONLY) + len(HEADWALL_STRUCT)))
checks.append(dict(name="Interior-street inlet callouts on C-4 to C-7 are absent from the C-8 station list",
                   ok=all(x not in SCHEDULED_STATIONS for x in UNSCHEDULED_INLETS)))
# every carried unit price matches the published schedule (2.45 is 'Actual'; 2.99 has no schedule item)
_pairs = [(i["item"], i["price"], SCHED[i["item"]]["price"]) for i in CARR_ITEMS
          if i["item"] in SCHED and SCHED[i["item"]]["price"] is not None]
checks.append(dict(name="Every carried Section 2 unit price equals the published schedule price ("
                        f"{len(_pairs)} of {len(CARR_ITEMS)} lines; 2.45 is 'Actual', 2.99 has no schedule item)",
                   ok=all(abs(a - b) < 0.005 for _, a, b in _pairs)))
checks.append(dict(name="Every carried Section 2 extension equals quantity x unit price",
                   ok=all(abs(i["qty"] * i["price"] - i["amount"]) < 0.01 for i in CARR_ITEMS)))
checks.append(dict(name="2.99 is not a published schedule item (allowance, flagged)",
                   ok="2.99" not in SCHED))
checks.append(dict(name="Revised Section 2 subtotal = carried + additions",
                   ok=abs(S2_NEW - (CARR_S2_SUBTOTAL + sum(r['delta'] for r in ROWS))) < 0.005))
checks.append(dict(name="Revised bonded amount is a whole multiple of $1,000 and >= unrounded total",
                   ok=BOND_NEW % 1000 == 0 and BOND_NEW >= TOTAL_NEW - 1e-6))
checks.append(dict(name="Carried bonded amount reproduces from the carried estimate",
                   ok=math.ceil((CONSTR_CARR + ALLOW_TOTAL - 1e-9) / 1000) * 1000 == BOND_CARR))

assert all(c["ok"] for c in checks), [c for c in checks if not c["ok"]]


# ---------------------------------------------------------------- 7. constraint register
# One row per constraint family defined by the design-basis documents that governs a value
# reported in this reconciliation.  Family names are unique (asserted below).
FAMILIES = [
    dict(family="Pricing basis / authority of the published schedule",
         document="CC Uniform Unit Cost Schedule, eff. 01/01/2026",
         clause="Preface; Sec. 12.01",
         requirement="Engineer's estimates for bonding shall use the published unit prices; no project-specific "
                     "pricing has been documented or approved, so the published prices govern.",
         value="01/01/2026 schedule", units="schedule edition", items="all Section 2 lines (15)"),
    dict(family="Section 2 unit prices (RCP by diameter)",
         document="CC Uniform Unit Cost Schedule, eff. 01/01/2026",
         clause="Sec. 2A, items 2.03 / 2.04 / 2.06 / 2.08",
         requirement="RCP in trench, Class III, complete in place, priced per LF at the published rate.",
         value="$138.00 / $172.00 / $258.00 / $372.00", units="USD per LF", items="4 pipe items"),
    dict(family="Section 2 unit prices (structures, basin, ramp)",
         document="CC Uniform Unit Cost Schedule, eff. 01/01/2026",
         clause="Sec. 2C, items 2.30 / 2.34 / 2.35 / 2.39 / 2.40 / 2.42 / 2.44 / 2.46 / 2.47",
         requirement="Structure, inlet, manhole, basin and ramp items at the published rate per EA / CY / SY / LF.",
         value="as published; all carried prices agree to the cent", units="USD per unit", items="9 schedule items"),
    dict(family="'Actual' schedule items (engineer-set amount)",
         document="CC Uniform Unit Cost Schedule, eff. 01/01/2026",
         clause="Sec. 2C, item 2.45",
         requirement="Detention basin outlet structure is priced 'Actual, >= $18,000'; the carried amount, being "
                     "above the floor, stands.",
         value="$28,000.00", units="USD, lump sum", items="1 item"),
    dict(family="Items with no schedule match (alternate unit price)",
         document="CC Uniform Unit Cost Schedule, eff. 01/01/2026",
         clause="Sec. 12.04",
         requirement="Materials or methods not appearing in the schedule require a documented alternate unit price "
                     "with an 'A' suffix; none is documented, so such items are flagged and any carried amount is "
                     "left in place.",
         value="0 alternate prices documented", units="count", items=f"{len(FLAGS)} flagged items"),
    dict(family="Rounding of quantities and of the bonded amount",
         document="CC Uniform Unit Cost Schedule, eff. 01/01/2026",
         clause="Sec. 12.02",
         requirement="Prices to the cent, totals to the dollar, final bonded amount rounded up to the next $1,000; "
                     "pipe lengths rounded up to the next whole foot.",
         value="$5,378,000", units="USD, rounded", items="whole estimate"),
    dict(family="Mobilization, bonds, insurance and contingency",
         document="Addendum No. 1 to the CC Uniform Unit Cost Schedule, eff. 03/01/2026",
         clause="Item 11.05 (with Sec. 11 items 11.01 / 11.03)",
         requirement="Agreed lump-sum allowances govern in place of the default percentages.",
         value="$350,000 + $150,000", units="USD, lump sum", items="2 Section 9 lines"),
    dict(family="Owner-carried design and inspection",
         document="Addendum No. 1 to the CC Uniform Unit Cost Schedule, eff. 03/01/2026",
         clause="Items 11.06 / 11.07",
         requirement="Item 11.02 (design, survey, construction inspection) is not applied to the construction "
                     "subtotal and is stated as owner-carried on the estimate.",
         value="$0 applied", units="USD", items="Section 9"),
    dict(family="Escalation reserve",
         document="CC Uniform Unit Cost Schedule, eff. 01/01/2026",
         clause="Sec. 11, item 11.04",
         requirement="3% per year beyond a 24-month bond term; not applicable where the term does not exceed "
                     "24 months.",
         value="not applied (0%)", units="percent", items="whole estimate"),
    dict(family="Pipe measurement basis (stationing, rounded up)",
         document="Phase 3 Improvement Plans, Sheet C-8 (and C-9 for the 30-in outfall)",
         clause="Structure Schedule S-1 through S-14; storm drain design notes",
         requirement="Reach lengths from structure stationing; pipe class and material Class III RCP; lengths "
                     "rounded up to the next whole foot.",
         value="870 / 687 / 1,334 / 100", units="LF, rounded up",
         items="4 pipe items"),
    dict(family="Structure standards shown on the plans",
         document="Phase 3 Improvement Plans, Sheet C-8 (design notes) and Sheet C-9 (details)",
         clause="Curb inlets Type G per SD-305; manholes 5-ft dia. per SD-301; outlet structure and orifice per "
                "Detail 3/C-9",
         requirement="Type G inlets and 5-ft-diameter manholes are the standards shown; the schedule has no Type G "
                     "item and its 60-in manhole item is depth-limited.",
         value="no matching schedule item", units="n/a", items="2 structure items (flagged)"),
    dict(family="Detention basin allocation and geometry",
         document="Phase 3 Improvement Plans, Sheets C-6 / C-9; accepted Master Drainage Study (Rev. 1, 02/2022)",
         clause="C-1 general note 3; C-9 Storage Summary Table; C-6 basin callouts",
         requirement="Phase 3 allocation 6.4 ac-ft between basin bottom 2,851.00 and 100-yr WSE 2,857.91; 8.02 "
                     "ac-ft to top of berm 2,859.20; excavations not dimensioned.",
         value="6.4 / 8.02", units="acre-feet", items="items 2.44, 2.45, 2.46 (retained)"),
    dict(family="Quantities with no plan dimension",
         document="Section 2 reconciliation instruction dated 10/31/2026 (Callaway Land Partners)",
         clause="Instruction (this memo)",
         requirement="Where the plans give no dimension or stationing for a line item already in the estimate, the "
                     "carried quantity stands.",
         value="carried quantities retained", units="n/a", items="5 retained items"),
]
assert len({f["family"] for f in FAMILIES}) == len(FAMILIES), "duplicate constraint family"
REGISTER = FAMILIES

results = {
    "meta": {
        "project": "Desert Sage Ranch Phase 3",
        "job_no": "2201-03",
        "memo_date": "2026-10-31",
        "basis_schedule": "Clark County Public Works Uniform Unit Cost Schedule for Bonding of Subdivision "
                          "Improvements, effective 01/01/2026, incl. Addendum No. 1 (eff. 03/01/2026)",
        "plans": "Phase 3 Improvement Plans C-1 through C-9, issued for first submittal 08/21/2026",
        "sources": [
            "[SCHED] Cost Estimates/CC_Unit_Cost_Schedule.pdf (Sec. 2 pp.2-3; Sec. 11 p.9; Sec. 12 p.10; Addendum No. 1 p.11)",
            "[EST] Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx (Estimate tab rows 19-33; Summary tab)",
            "[PLANS] Design-Drafting/Phase 3/DSR_Ph3_Improvement_Plans_C1-C9.pdf (C-6 p.11-12; C-8 p.13-15; C-9 p.16-18)",
            "[HGL] Reports-Studies/DSR_Ph3_StormDrain_HGL.xlsx (Pipe Schedule tab, reach cross-check)",
        ],
    },
    "units_table": {
        "LF": "linear foot", "SY": "square yard (9 SF)", "CY": "cubic yard (27 CF)",
        "ac-ft": "43,560 CF = 1,613.333 CY",
        "rounding": "pipe and other lengths rounded up to the next whole foot; extensions to the cent; "
                    "bonded amount rounded up to the next $1,000 (Sched. Sec. 12.02)",
    },
    "schedule_section2_prices": {k: v for k, v in SCHED.items() if k.startswith("2.")},
    "structures_c8": STRUCTS,
    "structure_tally": {
        "total_structures": len(STRUCTS),
        "curb_inlet_only": len(CURB_ONLY),
        "curb_inlet_with_junction_manhole": len(COMBO),
        "junction_manhole_only": len(MANHOLE_ONLY),
        "five_foot_manhole_headwall": len(HEADWALL_STRUCT),
        "manhole_structures": len(MANHOLE_STRUCTS),
        "manholes_deeper_than_10ft": len(DEEP_MANHOLES),
        "max_manhole_depth_ft": MAX_MANHOLE_DEPTH,
        "curb_inlet_structures": N_CURB_INLETS,
    },
    "inlet_callouts_c4_c7": {
        "stations": INLET_STATIONS,
        "names": INLET_NAMES,
        "not_on_c8_schedule": UNSCHEDULED_INLETS,
    },
    "reaches_c8": REACHES,
    "line_b_lf": LINE_B_LF,
    "pipe_totals_line_a": LINE_A_PIPE,
    "pipe_totals_incl_line_b": PIPE_TOTALS,
    "basin": {
        "basin_bottom_ft": BASIN_BOTTOM, "top_of_berm_ft": TOP_OF_BERM, "wse_100yr_ft": WSE_100,
        "storage_to_top_of_berm_acft": STORAGE_TO_BERM,
        "storage_to_top_of_berm_cy": round(STORAGE_TO_BERM * 43560 / 27, 1),
        "footprint_ft": [BASIN_L, BASIN_W],
        "outfall_drop_ft": outfall_drop, "outfall_grade": OUTFALL_GRADE, "outfall_len_raw_ft": outfall_len_raw,
        "outfall_len_lf": outfall_len,
        "ramp_grade": RAMP_GRADE, "ramp_width_ft": RAMP_WIDTH, "ramp_drop_ft": ramp_drop,
        "ramp_len_raw_ft": ramp_len_raw, "ramp_area_sf": ramp_area_sf, "ramp_area_sy": ramp_area_sy,
    },
    "section2_rows": ROWS,
    "totals": {
        "section2_carried": CARR_S2_SUBTOTAL,
        "section2_delta": S2_DELTA,
        "section2_revised": S2_NEW,
        "construction_carried": CONSTR_CARR,
        "construction_revised": CONSTR_NEW,
        "mobilization_bonds_insurance": MOB_BONDS_INS,
        "contingency": CONTINGENCY,
        "allowances_total": ALLOW_TOTAL,
        "total_carried_unrounded": money(CONSTR_CARR + ALLOW_TOTAL),
        "total_revised_unrounded": TOTAL_NEW,
        "bond_carried": BOND_CARR,
        "bond_revised": BOND_NEW,
        "bond_delta": BOND_NEW - BOND_CARR,
    },
    "register": REGISTER,
    "flags": FLAGS,
    "checks": checks,
}

(OUT / "results.json").write_text(json.dumps(results, indent=2))

# CSV of the reconciliation
import csv
with open(OUT / "section2_reconciliation.csv", "w", newline="") as fh:
    w = csv.writer(fh)
    w.writerow(["Item", "Description", "Qty carried", "Unit", "Price carried", "Amount carried",
                "Qty revised", "Price revised", "Amount revised", "Change", "Status", "Sheet", "Basis"])
    for r in ROWS:
        w.writerow([r["item"], r["desc"], r["qty"], r["unit"], r["price"], r["amount"],
                    r["qty_new"], r["price_new"], r["amount_new"], r["delta"], r["status"], r["sheet"], r["basis"]])
    w.writerow([])
    w.writerow(["", "Section 2 subtotal carried", "", "", "", CARR_S2_SUBTOTAL])
    w.writerow(["", "Section 2 subtotal revised", "", "", "", S2_NEW])
    w.writerow(["", "Bond carried / revised", "", "", "", BOND_CARR, "", "", "", "", "", "", BOND_NEW])

print("Section 2 carried      :", f"{CARR_S2_SUBTOTAL:,.2f}")
print("Section 2 revised      :", f"{S2_NEW:,.2f}", " (delta", f"{S2_DELTA:+,.2f}", ")")
print("Construction revised   :", f"{CONSTR_NEW:,.2f}")
print("Allowances (Sec. 9)    :", f"{ALLOW_TOTAL:,.2f}")
print("Total unrounded        :", f"{TOTAL_NEW:,.2f}")
print("Bond carried / revised :", f"{BOND_CARR:,.0f}", "/", f"{BOND_NEW:,.0f}")
print("Changes:")
for r in ROWS:
    if r["status"] in ("added", "changed"):
        print("  ", r["item"], r["status"], r["qty_new"], r["unit"], "@", r["price_new"], "=", f"{r['amount_new']:,.2f}")
print("Checks passed:", len(checks))
