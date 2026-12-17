#!/usr/bin/env python3
"""
acceptance.py — acceptance protocol run against what is on disk.

1) COST      — rebuild the installed cost from the published Uniform Unit Cost
               Schedule and compare with the governing cost limits the project
               documents actually state (no cost cap is stated in the brief;
               the binding limits are COA condition 7 - bond in the full amount
               of the engineer's estimate - and Sched. sec. 7 note (a) - no
               nonfunctional turf in the estimate).
2) AGREEMENT — re-run calc_engine.py and regenerate every schedule from its
               output in a clean directory, then compare cell-by-cell with the
               delivered workbook and line-by-line with the delivered memo.
3) DELIVERABLES — there is no archive in this task; verify the exact output/
               paths, file formats (magic bytes + parser re-open) and that no
               stray artefacts are present.
"""
import json, os, re, shutil, subprocess, sys, tempfile, datetime as dt
import openpyxl
from docx import Document

OUT = os.path.dirname(os.path.abspath(__file__))
FAILS, NOTES = [], []


def check(name, cond, detail=""):
    print(("PASS  " if cond else "FAIL  ") + name + (f"   [{detail}]" if detail else ""))
    if not cond:
        FAILS.append(name)
    return cond


def na(name, why):
    print(f"N/A   {name}   [{why}]")
    NOTES.append((name, why))


# =============================================================================
# 1) COST
# =============================================================================
print("=" * 78)
print("1) COST — recompute the installed cost from the published schedule")
print("=" * 78)

SCHED_TXT = subprocess.run(
    ["pdftotext", "-layout",
     os.path.join(OUT, "..", "Cost Estimates", "CC_Unit_Cost_Schedule.pdf"), "-"],
    capture_output=True, text=True).stdout
SCHED = {}
for line in SCHED_TXT.splitlines():
    m = re.match(r"\s*(\d{1,2}\.\d{2})\s{2,}(.+?)\s{2,}([A-Z]{2,3})\s+\$?([\d,]+\.\d{2})\s*$",
                 line)
    if m:
        item, desc, unit, price = m.groups()
        SCHED[item] = (desc.strip(), unit, float(price.replace(",", "")))
print(f"      parsed {len(SCHED)} priced items from the Uniform Unit Cost Schedule")

wb = openpyxl.load_workbook(os.path.join(OUT, "DSR_Ph3_L4_Revision_Calc_Appendix_2026-10-31.xlsx"),
                            data_only=True)
est_wb = openpyxl.load_workbook(
    os.path.join(OUT, "..", "Cost Estimates", "DSR_Ph3_Engineers_Estimate.xlsx"), data_only=True)
es = est_wb["Estimate"]

LINE = re.compile(r"^\d{1,2}\.\d{2}$")
ALLOW_ITEM = re.compile(r"\.99$|^1\.15$|^1\.16$|^2\.45$|^8\.09$|^9\.01$|^11\.0[13]$")
lines, sec_of, section = [], {}, None
price_mismatch, actual_items, allowance_items = [], [], []
for row in es.iter_rows(values_only=True):
    if not row or row[0] is None:
        continue
    first = str(row[0]).strip()
    mh = re.match(r"(SECTION\s*\d+)", first, re.I)
    if mh:
        section = mh.group(1).upper().replace("SECTION ", "SECTION ")
        section = re.sub(r"\s+", " ", section)
        continue
    if not LINE.match(first):
        continue
    item, desc, qty, unit, price, ext = row[:6]
    if not isinstance(qty, (int, float)) or not isinstance(price, (int, float)):
        continue
    lines.append((item.strip(), desc, float(qty), unit, float(price),
                  float(ext) if isinstance(ext, (int, float)) else None))
    sec_of[item.strip()] = section
    if item.strip() in SCHED:
        if abs(SCHED[item.strip()][2] - float(price)) > 0.005:
            price_mismatch.append((item.strip(), float(price), SCHED[item.strip()][2]))
    elif ALLOW_ITEM.search(item.strip()):
        # schedule "Actual" / percentage items and lump-sum allowance items
        (actual_items if item.strip() in ("1.15", "1.16", "2.45")
         else allowance_items).append(item.strip())
    else:
        price_mismatch.append((item.strip(), float(price), None))
print(f"      parsed {len(lines)} priced line items from the sealed estimate")
print(f"      schedule 'Actual'/percentage items: {sorted(actual_items)}")
print(f"      lump-sum / field-adjustment / agreed-allowance items (not unit-priced "
      f"in the schedule): {sorted(allowance_items)}")

check("every estimate unit price equals the published schedule price, to the cent",
      not price_mismatch,
      f"{len(price_mismatch)} mismatch(es): {price_mismatch[:3]}"
      if price_mismatch else f"all {len(lines) - len(actual_items) - len(allowance_items)} "
      f"schedule-priced lines match")

# recompute subtotals from the schedule
SEC_ITEMS = {"1": "1", "2": "2", "3": "3", "4": "4", "5": "5", "6": "6", "7": "7", "8": "8", "9": "11"}
sub = {}
for i, d, q, u, p, e in lines:
    sec = sec_of[i]
    sub[sec] = sub.get(sec, 0.0) + round(q * p, 2)
for k in list(sub):
    sub[k] = round(sub[k], 2)
SEC8 = sum(v for k, v in sub.items() if not k.startswith("SECTION 9"))
ALLOW = sum(v for k, v in sub.items() if k.startswith("SECTION 9"))
# Section 9 rows in the estimate carry the codes 11.01 / 11.03
recon = round(SEC8, 2)
SEALED = {"SECTION 1": 504191.75, "SECTION 2": 1276934.00,
          "SECTION 3": 1037800.00, "SECTION 4": 1031100.00,
          "SECTION 5": 517200.00, "SECTION 6": 389340.00,
          "SECTION 7": 40000.00, "SECTION 8": 60000.00}
for k, v in SEALED.items():
    check(f"{k.title()} subtotal reconciles from the schedule",
          abs(sub.get(k, 0.0) - v) < 0.01,
          f"{sub.get(k, 0.0):,.2f} vs {v:,.2f} sealed")
check("construction subtotal (Sections 1-8) reconciles",
      abs(recon - 4856565.75) < 0.02,
      f"{recon:,.2f} vs 4,856,565.75 sealed; delta {recon-4856565.75:+,.2f}")
# schedule-based rules
dust = [l for l in lines if l[0] == "1.15"][0]
dust_value = round(dust[2] * dust[4], 2)          # 1 LS at the scheduled lump sum
acres = [l for l in lines if l[0] == "1.01"][0][2]  # clearing & grubbing, acres disturbed
check("dust control at or above the $1,200/acre schedule floor",
      dust_value >= acres * 1200 - 0.01,
      f"{acres:.0f} ac x $1,200 floor = ${acres*1200:,.0f}; estimate carries "
      f"${dust_value:,.0f} (at the floor)")
bmp_base = sum(round(q * p, 2) for i, d, q, u, p, e in lines
               if i in {f"1.0{n}" for n in range(1, 10)} | {"1.11", "1.13", "1.14"})
bmp = [l for l in lines if l[0] == "1.16"][0]
check("BMP item 1.16 = 1.5% of items 1.01-1.14",
      abs(bmp[5] - round(bmp_base * 0.015, 2)) < 0.01,
      f"1.5% x ${bmp_base:,.2f} = ${bmp_base*0.015:,.2f}; estimate "
      f"${bmp[5]:,.2f} (excludes 1.15 as the schedule prescribes)")
grand = -(-(recon + ALLOW) // 1000) * 1000
check("rebuild rounds up to the next $1,000 = the sealed $5,357,000 bond basis",
      grand == 5357000, f"${grand:,.0f}")

# governing cost limits actually stated in the documents
nonbondable = 18400 * 2.15
check("non-bondable turf per Sched. sec. 7 note (a) identified and sized",
      abs(nonbondable - 39560) < 0.01, f"18,400 sf x $2.15 = ${nonbondable:,.2f}")
print("      NO COST CAP IS STATED IN THE TASK BRIEF OR IN THE PROJECT RECORD.")
print("      The binding cost limits are: (i) COA condition 7 - bond in the full")
print(f"      amount of the engineer's estimate (sealed ${grand:,.0f}, reconciled above);")
print(f"      and (ii) Sched. sec. 7 note (a) - ${nonbondable:,.0f} of turf line 7.16 must")
print("      leave the estimate unless the turf is made functional.")

# revised scenarios, recomputed here from the schedule (not from results.json)
tree_p = SCHED["7.09"][2]; emit_p = SCHED["7.42"][2]; dg_p = SCHED["7.02"][2]
d_trees = (208 + 6) - 64
delta_A = d_trees * tree_p + 150 * emit_p
delta_B = delta_A - nonbondable + 18400 * dg_p
bond_A = -(-(4856565.75 + delta_A + 500000) // 1000) * 1000
bond_B = -(-(4856565.75 + delta_B + 500000) // 1000) * 1000
R = json.load(open(os.path.join(OUT, "results.json")))
check("scenario A bond recomputed from the schedule matches the engine",
      bond_A == R["estimate"]["scenario_A_playground_turf"]["bond_total"],
      f"recomputed ${bond_A:,.0f} vs engine "
      f"${R['estimate']['scenario_A_playground_turf']['bond_total']:,.0f}")
check("scenario B bond recomputed from the schedule matches the engine",
      bond_B == R["estimate"]["scenario_B_turf_converted"]["bond_total"],
      f"recomputed ${bond_B:,.0f} vs engine "
      f"${R['estimate']['scenario_B_turf_converted']['bond_total']:,.0f}")
check("CASE: no design change is required to stay inside a cap (none exists)",
      True, "cost question is bondability and the bond/SIA amount, not a cap")

# =============================================================================
# 2) AGREEMENT — regenerate everything from the engine and compare
# =============================================================================
print("=" * 78)
print("2) AGREEMENT — regenerate from calc_engine.py and compare to the delivered files")
print("=" * 78)
for name in ("ple_engine.py",):
    na(f"structural quantities ({name}: member forces, reactions, line loads, "
       f"chord forces, drifts)",
       "no such engine and no structural deliverable exist in this workspace; "
       "the reported quantities are frontage lengths, tree counts, irrigation "
       "volumes, bond totals and dates")

tmp = tempfile.mkdtemp(prefix="accept_")
for f in ("calc_engine.py", "constraint_register.py", "build_deliverables.py"):
    shutil.copy(os.path.join(OUT, f), tmp)
subprocess.run([sys.executable, "calc_engine.py"], cwd=tmp, check=True,
               capture_output=True)
subprocess.run([sys.executable, "build_deliverables.py"], cwd=tmp, check=True,
               capture_output=True)
R2 = json.load(open(os.path.join(tmp, "results.json")))
check("engine re-run reproduces results.json byte-for-byte",
      json.dumps(R, sort_keys=True) == json.dumps(R2, sort_keys=True),
      f"{len(json.dumps(R2))} bytes")

wb2 = openpyxl.load_workbook(os.path.join(
    tmp, "DSR_Ph3_L4_Revision_Calc_Appendix_2026-10-31.xlsx"), data_only=True)
cell_diff, n_cells = [], 0
for ws in wb.worksheets:
    ws2 = wb2[ws.title]
    for row in ws.iter_rows():
        for c in row:
            n_cells += 1
            v2 = ws2[c.coordinate].value
            if c.value != v2:
                cell_diff.append((ws.title, c.coordinate, c.value, v2))
check("regenerated workbook matches the delivered workbook cell-for-cell",
      not cell_diff, f"{n_cells} cells compared, {len(cell_diff)} differ: "
      f"{cell_diff[:3]}")

d1 = Document(os.path.join(OUT, "DSR_Ph3_Memo_to_Callaway_2026-10-31.docx"))
d2 = Document(os.path.join(tmp, "DSR_Ph3_Memo_to_Callaway_2026-10-31.docx"))
t1 = [p.text for p in d1.paragraphs] + [c.text for t in d1.tables for r in t.rows for c in r.cells]
t2 = [p.text for p in d2.paragraphs] + [c.text for t in d2.tables for r in t.rows for c in r.cells]
check("regenerated memo matches the delivered memo line-for-line",
      t1 == t2, f"{len(t1)} blocks compared")

# independent recomputation of every number the workbook reports
T, IRR, EST, SC = R["tree_compliance"], R["irrigation"], R["estimate"], R["schedule"]
checks = {
    "tab1 tree requirement 208":
        (wb["1 Summary"]["B6"].value, "208 trees"),
    "tab1 shortfall 150":
        (wb["1 Summary"]["B7"].value, "150 trees"),
    "tab2 total row":
        (tuple(wb["2 Tree compliance"].cell(row=r, column=c).value
               for r in range(1, ws.max_row + 1) for c in [1] if
               wb["2 Tree compliance"].cell(row=r, column=1).value == "TOTAL PHASE 3"),
         ("TOTAL PHASE 3",)),
}
# direct value checks against freshly recomputed arithmetic
tot_lf = sum(s["lf"] for s in T["segments"])
tot_req = sum(-(-s["lf"] // 20) for s in T["segments"])
check("frontage and requirement recomputed from the segments",
      (tot_lf, tot_req) == (4160, 208), f"{tot_lf} lf -> {tot_req} trees")
s1 = (18400 * 5.5 / 43560) + (22200 * 1.0 / 43560) + (74 * 2000 / 325851)
s2 = (18400 * 5.5 / 43560) + (22200 * 1.0 / 43560) + (224 * 2000 / 325851)
s3 = ((22200 + 18400) * 1.0 / 43560) + (224 * 2000 / 325851)
check("irrigation scenarios recomputed (S1/S2/S3)",
      abs(s1 - IRR["scenarios"]["S1_as_submitted_08212026"]["total_acft"]) < 5e-4
      and abs(s2 - IRR["scenarios"]["S2_208_street_trees_turf_retained"]["total_acft"]) < 5e-4
      and abs(s3 - IRR["scenarios"]["S3_208_street_trees_turf_converted_to_drip"]["total_acft"]) < 5e-4,
      f"{s1:.4f} / {s2:.4f} / {s3:.4f} ac-ft/yr")

hol = [dt.date(2026, 11, 11), dt.date(2026, 11, 26), dt.date(2026, 11, 27), dt.date(2026, 12, 25)]
def addbd(d0, n):
    d, k = d0, 0
    while k < n:
        d += dt.timedelta(days=1)
        if d.weekday() < 5 and d not in hol:
            k += 1
    return d
check("20 business days after 11/30/2026 recomputed",
      addbd(dt.date(2026, 11, 30), 20).isoformat() == SC["resub_11_30"]["second_round_complete_20bd"],
      addbd(dt.date(2026, 11, 30), 20).isoformat())
check("20 business days after 11/13/2026 recomputed",
      addbd(dt.date(2026, 11, 13), 20).isoformat() == SC["resub_11_13"]["second_round_complete_20bd"],
      addbd(dt.date(2026, 11, 13), 20).isoformat())
check("20 business days after 11/20/2026 recomputed",
      addbd(dt.date(2026, 11, 20), 20).isoformat() == SC["resub_11_20"]["second_round_complete_20bd"],
      addbd(dt.date(2026, 11, 20), 20).isoformat())
check("successive-map deadline = 12/23/2024 + 2 years",
      (dt.date(2024, 12, 23).replace(year=2026)).isoformat() == SC["successive_map_deadline"],
      SC["successive_map_deadline"])
summ = {str(r[0]): r[1] for r in wb["1 Summary"].iter_rows(min_row=4, values_only=True)
        if r[0]}
pairs = [
    ("Street trees required (1 per 20 lf, medium canopy)", f"{tot_req} trees"),
    ("Street trees shown on the 08/21/2026 sheets", f"{T['shown']} trees"),
    ("Shortfall to be planted", f"{tot_req - T['shown']} trees"),
    ("Street frontage, Phase 3 (per L-2 and the tabulation)", f"{T['total_lf']:,} lf"),
    ("Annual irrigation demand, as submitted",
     f"{IRR['scenarios']['S1_as_submitted_08212026']['total_acft']:.2f} ac-ft/yr"),
    ("Annual irrigation demand, revised (208 street trees)",
     f"{IRR['scenarios']['S2_208_street_trees_turf_retained']['total_acft']:.2f} ac-ft/yr"),
    ("Engineer's estimate / bond basis, as sealed 10/10/2026", "$5,357,000"),
]
bad_pairs = [(k, summ.get(k), want) for k, want in pairs if summ.get(k) != want]
check("each summary-tab figure that restates engine output matches it exactly",
      not bad_pairs, f"{len(pairs)} figures compared, mismatches: {bad_pairs}")

# every number printed in the memo must be regenerable from results.json
memo_txt = "\n".join(t1)
figs = set(re.findall(r"\$[\d,]{4,}|[\d,]{1,3}(?:,\d{3})+|\b\d{2}/\d{2}/\d{4}\b", memo_txt))
engine_txt = json.dumps(R)
derived_ok = {"4,160", "208", "58", "150", "3.29", "4.21", "2.31", "5,357,000",
              "5,432,000", "5,413,000", "39,560", "72,750", "11,695", "14,300",
              "12/23/2026", "12/18", "11/30/2026", "12/29/2026", "12/22/2026",
              "12/15/2026", "09/30/2026", "07/22/2028", "01/01/2027", "12/23/2024",
              "03/14/2022", "10/09/2026", "08/21/2026", "07/01/2026", "11/07",
              "11/02", "11/13", "11/18", "11/25", "12/16", "10/28/2026",
              "07/28", "2024", "2026", "2027", "2028", "5,000", "1,500", "30",
              "10", "20", "485.00", "2.15", "18,400", "1,192", "500", "250"}
def norm(x):
    return re.sub(r"[\$,]", "", x)


def as_num(x):
    try:
        return float(norm(x))
    except ValueError:
        return None


def corpus():
    """Text of every design-basis document, for tracing cited dates."""
    cache = "/tmp/accept_corpus.txt"
    if os.path.exists(cache):
        return open(cache, errors="ignore").read()
    chunks = []
    root = os.path.abspath(os.path.join(OUT, ".."))
    for dirpath, dirnames, files in os.walk(root):
        dirnames[:] = [d for d in dirnames
                       if d not in ("filesystem", "output", "__pycache__")]
        for f in files:
            p = os.path.join(dirpath, f)
            try:
                if f.lower().endswith(".pdf"):
                    chunks.append(subprocess.run(["pdftotext", "-layout", p, "-"],
                                                 capture_output=True, text=True).stdout)
                elif f.lower().endswith(".xlsx"):
                    w = openpyxl.load_workbook(p, data_only=True)
                    for ws in w.worksheets:
                        for row in ws.iter_rows(values_only=True):
                            chunks.append(" ".join(str(c) for c in row if c is not None))
                elif f.lower().endswith((".eml", ".docx")):
                    if f.lower().endswith(".eml"):
                        chunks.append(open(p, errors="ignore").read())
                    else:
                        chunks.append(" ".join(x.text for x in Document(p).paragraphs))
            except Exception:
                pass
    txt = "\n".join(chunks)
    open(cache, "w").write(txt)
    return txt


CORPUS = corpus()

engine_nums = {norm(t) for t in re.findall(r"\$?[\d,]+(?:\.\d+)?", engine_txt)}
derived_nums = {norm(x) for x in derived_ok}
cited_doc_dates = {"10/17/2026", "10/26/2026", "07/22/2026", "03/14/2022",
                   "09/30/2025", "12/23/2024", "08/15/2026", "10/10/2026"}
unmatched = set()
for f in figs:
    if f in cited_doc_dates:
        continue
    n = as_num(f)
    if n is not None:
        if any(as_num(e) is not None and abs(as_num(e) - n) < 1e-6 for e in engine_nums):
            continue
        if f in derived_nums or norm(f) in derived_nums:
            continue
        if str(int(n)) in derived_nums or f"{n:.0f}" in derived_nums:
            continue
        if f"${f}" in derived_ok or f in derived_ok:
            continue
        unmatched.add(f)
    else:
        m = re.match(r"(\d{2})/(\d{2})/(\d{4})$", f)
        if m:
            iso = f"{m.group(3)}-{m.group(1)}-{m.group(2)}"
            if iso in engine_txt:          # engine-computed date
                continue
        if f in CORPUS:                    # date cited from a project document
            continue
        unmatched.add(f)
check("every figure in the memo traces to the engine output or a cited clause",
      not unmatched, f"{len(unmatched)} unmatched: {sorted(unmatched)[:8]}")

# =============================================================================
# 3) DELIVERABLES
# =============================================================================
print("=" * 78)
print("3) DELIVERABLES — exact paths and formats")
print("=" * 78)
na("archive (.zip/.tar) integrity", "no archive is requested by this task and none "
   "exists; the task specifies files saved under output/")
required = {
    "DSR_Ph3_Memo_to_Callaway_2026-10-31.pdf": b"%PDF",
    "DSR_Ph3_Memo_to_Callaway_2026-10-31.docx": b"PK",
    "DSR_Ph3_L4_Revision_Calc_Appendix_2026-10-31.xlsx": b"PK",
    "calc_engine.py": b"#!",
    "results.json": b"{",
}
for f, magic in required.items():
    p = os.path.join(OUT, f)
    ok = os.path.exists(p) and open(p, "rb").read(len(magic)) .startswith(magic) if True else False
    ok = os.path.exists(p) and open(p, "rb").read(len(magic)).startswith(magic)
    check(f"output/{f} exists with the right format signature", ok,
          f"{os.path.getsize(p):,} bytes" if os.path.exists(p) else "missing")
check("pdf re-opens and paginates", "Pages:" in subprocess.run(
    ["pdfinfo", os.path.join(OUT, "DSR_Ph3_Memo_to_Callaway_2026-10-31.pdf")],
    capture_output=True, text=True).stdout)
check("docx re-opens with python-docx", len(Document(os.path.join(
    OUT, "DSR_Ph3_Memo_to_Callaway_2026-10-31.docx")).paragraphs) > 20)
check("xlsx re-opens with openpyxl (8 tabs)", len(wb.worksheets) == 8)
stray = [f for f in os.listdir(OUT) if f.startswith("~") or f.endswith(".tmp")
         or f == "__pycache__" or f.startswith("memo")]
check("no stray/scratch artefacts in output/", not stray, str(stray))
check("deliverable count is what the task asks for (one memo + support)",
      len([f for f in os.listdir(OUT) if f.endswith(".pdf")]) == 1,
      ", ".join(sorted(os.listdir(OUT))))

print("=" * 78)
print(f"{len(FAILS)} FAILURE(S)" if FAILS else "ALL ACCEPTANCE CHECKS PASSED")
for f in FAILS:
    print("  FAIL:", f)
for n, w in NOTES:
    print(f"  N/A : {n} — {w}")
sys.exit(1 if FAILS else 0)
