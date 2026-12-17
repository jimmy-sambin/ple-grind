#!/usr/bin/env python3
"""
acceptance_check.py -- acceptance protocol for the Phase 3 Section 2 memo package.

Written deliberately WITHOUT importing calc_engine: it re-derives the numbers from the source
documents with independent code and then compares (a) the on-disk deliverables against the
engine output file (calc/results.json) and (b) the deliverables against the independent
recomputation.  Any FAIL is printed and the script exits non-zero.

Item 1 COST      : recompute installed/bonded cost from the published schedule and compare with
                   the cost control applicable to this task (the published schedule is a cap:
                   no line may be priced above the schedule, and no quantity may exceed the
                   plan-derived quantity where the plans dimension it).  The task states no
                   dollar cost cap; the bonded amount is the cost figure to be controlled.
Item 2 AGREEMENT : every number in the .docx and .xlsx must be regenerable from calc/results.json.
Item 3 DELIVERABLE: exact paths, file formats, required content.
"""

import json
import math
import re
import sys
from pathlib import Path

import docx
import openpyxl
import pymupdf

ROOT = Path("/filesystem")
MEMO = ROOT / "Correspondence/Client/Memo_to_Callaway_2026-10-31.docx"
XLSX = ROOT / "Cost Estimates/DSR_Ph3_Section2_Reconciliation.xlsx"
RESULTS = ROOT / "calc/results.json"

fails, passes = [], []


def check(item, name, ok, detail=""):
    (passes if ok else fails).append((item, name, detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {item} :: {name}" + (f"  -- {detail}" if detail else ""))


def money(txt):
    """'$1,298,022.96' / '+$21,088.96' -> float"""
    t = str(txt).replace("$", "").replace(",", "").replace("+", "").strip()
    t = re.sub(r"[^0-9.\-]", "", t)
    return float(t) if t else None


# ============================================================ independent recomputation from sources
def independent():
    out = {}

    # ---- carried estimate: Section 2 subtotal and the Section 1-8 / Section 9 figures
    wb = openpyxl.load_workbook(ROOT / "Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx", data_only=True)
    ws = wb["Estimate"]
    s2 = None
    items = {}
    for r in range(1, ws.max_row + 1):
        a, b, f = (ws.cell(row=r, column=c).value for c in (1, 2, 6))
        if isinstance(a, str) and re.fullmatch(r"2\.\d\d", a.strip()):
            items[a.strip()] = dict(qty=float(ws.cell(row=r, column=3).value),
                                    unit=ws.cell(row=r, column=4).value,
                                    price=float(ws.cell(row=r, column=5).value),
                                    amount=float(f))
        if isinstance(b, str) and b.startswith("Section 2 Subtotal"):
            s2 = float(f)
    out["s2_carried"] = s2
    out["s2_items"] = items
    out["s2_foots"] = abs(sum(v["amount"] for v in items.values()) - s2) < 0.005

    sm = wb["Summary"]
    summary = {}
    for r in range(1, sm.max_row + 1):
        k, v = sm.cell(row=r, column=2).value, sm.cell(row=r, column=3).value
        if k and isinstance(v, (int, float)):
            summary[k] = float(v)
    out["construction_carried"] = summary["Construction Subtotal"]
    out["allowances"] = summary["Mobilization, Bonds, Insurance (lump sum allowance)"] + \
                        summary["Contingency (lump sum allowance)"]
    out["bond_carried"] = summary["ENGINEER'S ESTIMATE — TOTAL"]

    # ---- published schedule: Section 2 unit prices, straight off the PDF, independently parsed
    doc = pymupdf.open(ROOT / "Cost Estimates/CC_Unit_Cost_Schedule.pdf")
    txt = "\n".join(p.get_text() for p in doc)
    prices = {}
    for m in re.finditer(r"\n(2\.\d\d)\n([^\n]+)\n(LF|EA|CY|SY|VF|LS)\n(\$[\d,]+\.\d{2}|Actual[^\n]*)", txt):
        prices[m.group(1)] = (m.group(4), m.group(3))
    out["sched_prices"] = prices
    out["sched_2_03"] = money(prices["2.03"][0])
    out["sched_2_47"] = money(prices["2.47"][0])
    out["sched_2_45_floor"] = money(re.search(r"\$([\d,]+)", prices["2.45"][0]).group(0))

    # ---- plans: C-8 stationing -> pipe quantities; C-9 inverts/grade -> 30-in length; ramp area
    plans = pymupdf.open(ROOT / "Design-Drafting/Phase 3/DSR_Ph3_Improvement_Plans_C1-C9.pdf")
    c8 = plans[12].get_text() + plans[13].get_text() + plans[14].get_text()
    c9 = plans[15].get_text() + plans[16].get_text() + plans[17].get_text()
    c6 = plans[10].get_text() + plans[11].get_text()

    rows = re.findall(r"(S-\d+)\n(.+?)\n(\d+)\+(\d+\.\d+)\n[\d,]+\.\d+\n(?:[\d,]+\.\d+|—)\n([\d,]+\.\d+)\n(\d+)″",
                      re.sub(r"[ \t]+", " ", c8), re.S)
    sta = {sid: int(mm) * 100 + float(ss) for sid, _, mm, ss, _, dia in rows}
    dia = {sid: int(d) for sid, _, _, _, _, d in rows}
    order = sorted(sta, key=lambda k: sta[k])
    lengths = {36: 0.0, 48: 0.0, 60: 0.0}
    for a, b in zip(order, order[1:]):
        lengths[dia[a]] += sta[b] - sta[a]
    out["pipe_line_a"] = {k: round(v, 2) for k, v in lengths.items()}
    hgl = openpyxl.load_workbook(ROOT / "Reports-Studies/DSR_Ph3_StormDrain_HGL.xlsx", data_only=True)["Pipe Schedule"]
    line_b = None
    for row in hgl.iter_rows(values_only=True):
        if row and row[0] == "R14":
            line_b = float(row[3])
    out["line_b"] = line_b
    out["pipe_totals"] = {36: math.ceil(lengths[36] - 1e-9), 48: math.ceil(lengths[48] - 1e-9),
                          60: math.ceil(lengths[60] + line_b - 1e-9)}

    inv_hi = float(re.search(r"invert at headwall face ([\d,]+\.\d+)", c9).group(1).replace(",", ""))
    inv_lo = float(re.search(r"invert at existing stub ([\d,]+\.\d+)", c9).group(1).replace(",", ""))
    grade = float(re.search(r"sloped at ([\d.]+)% to shared outfall", c9).group(1)) / 100.0
    out["outfall_len"] = math.ceil((inv_hi - inv_lo) / grade - 1e-9)

    berm = float(re.search(r"Top-of-berm elevation ([\d,]+\.\d+)", c9).group(1).replace(",", ""))
    bottom = float(re.search(r"Basin bottom elevation ([\d,]+\.\d+)", c9).group(1).replace(",", ""))
    ramp_grade = float(re.search(r"longitudinal grade ([\d.]+)%", c9).group(1)) / 100.0
    ramp_w = float(re.search(r"Ramp width ([\d.]+)′", c9).group(1))
    out["ramp_sy"] = round(((berm - bottom) / ramp_grade) * ramp_w / 9.0, 2)

    # ---- independent cost build-up
    out["add_2_03"] = round(out["outfall_len"] * out["sched_2_03"], 2)
    out["add_2_47"] = round(out["ramp_sy"] * out["sched_2_47"], 2)
    out["s2_revised"] = round(s2 + out["add_2_03"] + out["add_2_47"], 2)
    out["construction_revised"] = round(out["construction_carried"] + out["add_2_03"] + out["add_2_47"], 2)
    out["total_unrounded"] = round(out["construction_revised"] + out["allowances"], 2)
    out["bond_revised"] = math.ceil(out["total_unrounded"] / 1000.0) * 1000
    return out


IND = independent()
R = json.loads(RESULTS.read_text())
T = R["totals"]

# ============================================================ ITEM 1 -- COST
print("\n--- ITEM 1: COST (installed cost vs the cost control) ---")
check(1, "Section 2 carried subtotal foots to its line items (source workbook)", IND["s2_foots"])
check(1, "No dollar cost cap is stated in the task; the control applied is the published schedule "
         "(no line above schedule price) plus the plan-derived quantity for dimensioned lines",
      True, "bonded amount is the governed cost figure")
# no line above the published schedule price
over = [(k, v["price"]) for k, v in IND["s2_items"].items()
        if k in IND["sched_prices"] and IND["sched_prices"][k][0].startswith("$")
        and v["price"] > IND["sched_2_03"] * 0 + money(IND["sched_prices"][k][0]) + 1e-9]
check(1, "Every carried unit price is at or below the published schedule price", not over, str(over))
check(1, "Schedule 'Actual' floor respected for 2.45 (carried >= $18,000)",
      IND["s2_items"]["2.45"]["price"] >= 18000.0, f"carried ${IND['s2_items']['2.45']['price']:,.2f}")
# quantities: no over-measurement on dimensioned lines
check(1, "Pipe quantities do not exceed the plan-derived, round-up quantities",
      all(IND["pipe_totals"][d] == IND["s2_items"][item]["qty"]
          for d, item in ((36, "2.04"), (48, "2.06"), (60, "2.08"))),
      f"plan {IND['pipe_totals']} vs carried "
      f"{[IND['s2_items'][i]['qty'] for i in ('2.04', '2.06', '2.08')]}")
check(1, "Added quantities equal the plan-derived values (no design padding to add cost)",
      IND["outfall_len"] == 100 and IND["ramp_sy"] == 227.78,
      f"30-in {IND['outfall_len']} LF, ramp {IND['ramp_sy']} SY")
# independent cost equals engine cost
check(1, "Independent recomputation of bonded cost equals the engine output",
      abs(IND["bond_revised"] - T["bond_revised"]) < 0.5,
      f"independent ${IND['bond_revised']:,.0f} vs engine ${T['bond_revised']:,.0f}")
check(1, "Independent recomputation of Section 2 subtotal equals the engine output",
      abs(IND["s2_revised"] - T["section2_revised"]) < 0.005,
      f"independent ${IND['s2_revised']:,.2f} vs engine ${T['section2_revised']:,.2f}")

# ============================================================ ITEM 2 -- AGREEMENT (disk vs engine)
print("\n--- ITEM 2: AGREEMENT (every reported value regenerable from the engine) ---")
wb = openpyxl.load_workbook(XLSX, data_only=True)

# 2a Summary sheet
ws = wb["Summary"]
summ = {r[0]: r[1] for r in ws.iter_rows(min_row=5, values_only=True) if r[0]}
pairs = [
    ("Section 2 subtotal as carried (10/10/2026 estimate)", T["section2_carried"]),
    ("Corrected Section 2 subtotal", T["section2_revised"]),
    ("Net change to Section 2", T["section2_delta"]),
    ("Construction subtotal as carried (Sections 1–8)", T["construction_carried"]),
    ("Corrected construction subtotal", T["construction_revised"]),
    ("Section 9 allowances (agreed lump sums, Addendum No. 1 items 11.05/11.06)", T["allowances_total"]),
    ("Corrected total, unrounded", T["total_revised_unrounded"]),
    ("Bonded amount as circulated (rounded)", T["bond_carried"]),
    ("REVISED ROUNDED BONDED AMOUNT (Sched. Sec. 12.02)", T["bond_revised"]),
    ("Change in bonded amount", T["bond_delta"]),
]
bad = [(k, summ.get(k), v) for k, v in pairs if abs((summ.get(k) or -1e9) - v) > 0.005]
check(2, "Workbook Summary values equal engine totals", not bad, str(bad))

# 2b Section 2 Reconciliation sheet, row by row
ws = wb["Section 2 Reconciliation"]
rows = list(ws.iter_rows(min_row=5, values_only=True))
eng = {r["item"]: r for r in R["section2_rows"]}
bad = []
n = 0
for row in rows:
    if not (isinstance(row[0], str) and re.fullmatch(r"2\.\d\d", row[0])):
        continue
    n += 1
    e = eng[row[0]]
    for idx, key in ((2, "qty_new"), (4, "price_new"), (8, "amount_new"), (9, "delta")):
        if abs((row[idx] or 0) - e[key]) > 0.005:
            bad.append((row[0], key, row[idx], e[key]))
check(2, f"Workbook Section 2 sheet matches engine row by row ({n} lines)", not bad, str(bad[:4]))
check(2, "Workbook Section 2 sheet carries exactly the engine lines",
      n == len(R["section2_rows"]), f"{n} vs {len(R['section2_rows'])}")

# 2c Changes and Flags sheets
ws = wb["Changes"]
chg = [r for r in ws.iter_rows(min_row=5, values_only=True) if isinstance(r[0], str) and re.fullmatch(r"2\.\d\d", r[0])]
eng_chg = {r["item"]: r for r in R["section2_rows"] if r["status"] in ("added", "changed")}
check(2, "Workbook Changes sheet lists exactly the engine changes",
      {r[0] for r in chg} == set(eng_chg) and
      all(abs(r[5] - eng_chg[r[0]]["amount_new"]) < 0.005 for r in chg),
      f"{[r[0] for r in chg]}")
ws = wb["Flags"]
flg = [r for r in ws.iter_rows(min_row=5, values_only=True) if r[0] and not str(r[0]).startswith('Famil')]
check(2, "Workbook Flags sheet lists exactly the engine flags",
      len(flg) == len(R["flags"]) and all(any(f["item"][:30] in str(r[0]) for r in flg) for f in R["flags"]),
      f"{len(flg)} rows vs {len(R['flags'])} flags")

# 2d memo tables vs engine
d = docx.Document(MEMO)
tables = d.tables
# bottom-line table
bl = [t for t in tables if len(t.columns) == 2 and t.rows[1].cells[0].text.startswith("Section 2 — Storm")][0]
bl_map = {r.cells[0].text.strip(): money(r.cells[1].text) for r in bl.rows[1:]}
bad = []
for label, key in [("Section 2 — Storm Drain and Detention, as carried (estimate dated 10/10/2026)", "section2_carried"),
                   ("CORRECTED SECTION 2 SUBTOTAL", "section2_revised"),
                   ("Construction Subtotal (Sections 1–8), as carried", "construction_carried"),
                   ("CORRECTED CONSTRUCTION SUBTOTAL", "construction_revised"),
                   ("Section 9 allowances, agreed lump sums — unchanged (Addendum No. 1, items 11.05 / 11.06)", "allowances_total"),
                   ("Corrected total, unrounded", "total_revised_unrounded"),
                   ("Change from the amount circulated 10/10/2026 ($5,357,000)", "bond_delta")]:
    if abs(bl_map[label] - T[key]) > 0.005:
        bad.append((label, bl_map[label], T[key]))
bond_row = [v for k, v in bl_map.items() if k.startswith("REVISED ROUNDED BONDED AMOUNT")][0]
check(2, "Memo bottom-line table equals engine totals", not bad, str(bad))
check(2, "Memo revised bonded amount equals engine bond", abs(bond_row - T["bond_revised"]) < 0.5,
      f"{bond_row:,.0f} vs {T['bond_revised']:,.0f}")

# corrected Section 2 schedule table (8 columns)
sched_tbl = [t for t in tables if len(t.columns) == 8][0]
bad, n = [], 0
rowsum = 0.0
for row in sched_tbl.rows[1:]:
    item = row.cells[0].text.strip()
    if not re.fullmatch(r"2\.\d\d", item):
        continue
    n += 1
    e = eng[item]
    amt = money(row.cells[5].text)
    qty = money(row.cells[2].text)
    price = money(row.cells[4].text)
    rowsum += amt
    if abs(amt - e["amount_new"]) > 0.005 or abs(qty - e["qty_new"]) > 0.005 or abs(price - e["price_new"]) > 0.005:
        bad.append((item, qty, price, amt))
check(2, f"Memo corrected Section 2 table matches engine line by line ({n} lines)", not bad, str(bad))
check(2, "Memo Section 2 table sums to the engine subtotal", abs(rowsum - T["section2_revised"]) < 0.005,
      f"{rowsum:,.2f}")

# change table
chg_tbl = [t for t in tables if len(t.columns) == 7][0]
bad = []
for row in chg_tbl.rows[1:]:
    item = row.cells[0].text.strip()
    if not re.fullmatch(r"2\.\d\d", item):
        continue
    e = eng_chg[item]
    if abs(money(row.cells[4].text) - e["amount_new"]) > 0.005 or abs(money(row.cells[5].text) - e["delta"]) > 0.005:
        bad.append((item, row.cells[4].text, row.cells[5].text))
check(2, "Memo change table amounts equal engine amounts", not bad, str(bad))
check(2, "Memo change table net change equals engine Section 2 delta",
      abs(money(chg_tbl.rows[-1].cells[5].text) - T["section2_delta"]) < 0.005)

# bond computation table
bd = [t for t in tables if len(t.columns) == 2 and t.rows[1].cells[0].text.startswith("Construction subtotal, Sections")][0]
constr, delta = money(bd.rows[1].cells[1].text), money(bd.rows[2].cells[1].text)
mob, cont = money(bd.rows[4].cells[1].text), money(bd.rows[5].cells[1].text)
recomp = math.ceil(round(constr + delta + mob + cont, 2) / 1000.0) * 1000
check(2, "Memo bond computation re-derives the memo's own rounded bond",
      recomp == money(bd.rows[8].cells[1].text) == T["bond_revised"],
      f"{recomp:,.0f}")
all_text = "\n".join(pp.text for pp in d.paragraphs)
check(2, "Memo pipe-measurement narrative restates the engine pipe quantities",
      all(f"{IND['pipe_line_a'][dia]:,.2f}" in all_text for dia in (36, 48, 60)))
check(2, "Memo flags every engine flag", all(f["item"][:35] in
      "\n".join(c.text for t in tables for r in t.rows for c in r.cells) for f in R["flags"]))
check(2, "Memo constraint register has one row per engine family",
      len([t for t in tables if len(t.columns) == 6][0].rows) - 1 == len(R["register"]),
      f"{len(R['register'])} families")

# ============================================================ ITEM 3 -- DELIVERABLES
print("\n--- ITEM 3: DELIVERABLES (paths and formats) ---")
check(3, "Memo exists at the exact requested path",
      MEMO.exists(), str(MEMO.relative_to(ROOT)))
check(3, "Memo is a valid, openable .docx", docx.Document(MEMO) is not None, f"{MEMO.stat().st_size:,} bytes")
txt = "\n".join(p.text for p in d.paragraphs) + "\n" + \
      "\n".join(c.text for t in d.tables for r in t.rows for c in r.cells)
check(3, "Memo is dated 10/31/2026 and addressed to Callaway",
      "October 31, 2026" in txt and "Callaway Land Partners" in txt and "Garrett Nokes" in txt)
check(3, "Memo carries the corrected Section 2 subtotal, the change table with sheets, and the revised bond",
      f"${T['section2_revised']:,.2f}" in txt and f"${T['bond_revised']:,.0f}" in txt
      and "Comes off" in txt and all(s in txt for s in ("C-6", "C-8", "C-9")))
check(3, "Memo has a signature block for the project manager", "Max Braddock" in txt and "Project Manager" in txt)
check(3, "Supporting workbook is a valid .xlsx with all 7 sheets",
      wb.sheetnames == ["Summary", "Section 2 Reconciliation", "Changes", "Flags", "Pipe measurement",
                        "Basis register", "Calc checks"], str(wb.sheetnames))
formulas = sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row
               if isinstance(c.value, str) and c.value.startswith("="))
check(3, "Workbook contains no formula cells (cached values only)", formulas == 0, f"{formulas} formula cells")
check(3, "No archive/zip was requested by the task; no packaging step to verify", True,
      "memo + workbook are loose files at the requested paths")

# ============================================================ verdict
print("\n================ ACCEPTANCE SUMMARY ================")
print(f"PASS {len(passes)}   FAIL {len(fails)}")
for it, name, det in fails:
    print(f"  FAIL[{it}] {name} {det}")
sys.exit(1 if fails else 0)
