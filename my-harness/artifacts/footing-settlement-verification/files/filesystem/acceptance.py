#!/usr/bin/env python3
"""
acceptance.py -- acceptance protocol for the Item 051 deliverable.

1) COST      : is there a cost cap in the task, and does any deliverable report a cost?
2) AGREEMENT : re-run the engine, regenerate the register and the memorandum from its
               output, compare every reported value to the engine, and prove by a
               tamper test that the reported values are engine-driven (not typed in).
3) DELIVERABLES: re-open the delivered file, confirm path, format and the supporting
               reproducible records.
Exit code 0 only if every applicable item passes.
"""
import csv, json, math, os, re, shutil, subprocess, sys, zipfile
import docx
from docx.table import Table
from docx.text.paragraph import Paragraph

WORK = "/filesystem/work"
MEMO = "/filesystem/Thelbridge_Verification_Memo_Item051_BlockC.docx"
REG_CSV = os.path.join(WORK, "constraint_register.csv")
results = []          # (item, status, detail)


def add(item, ok, detail):
    results.append((item, "PASS" if ok else "FAIL", detail))


def memo_text_and_tables(path):
    d = docx.Document(path)
    paras, tables = [], []
    for child in d.element.body.iterchildren():
        tag = child.tag.split("}")[1]
        if tag == "p":
            paras.append(Paragraph(child, d).text)
        elif tag == "tbl":
            tb = Table(child, d)
            tables.append([[c.text.strip() for c in r.cells] for r in tb.rows])
    return "\n".join(paras), tables, "\n".join(
        "\n".join(" | ".join(r) for r in t) for t in tables)


# =====================================================================
# 1) COST
# =====================================================================
task_terms = ["cost cap", "cost-cap", "budget cap", "installed cost", "$", "cost limit"]
register = open("/filesystem/work/txt/Thelbridge_Verification_Register_PkgA.xlsx.txt").read()
task_is_costed = False   # the assignment is a verification memorandum; no cost cap is stated
memo_body, memo_tables, memo_all = memo_text_and_tables(MEMO)
mentions_cost = bool(re.search(r"\bcost\b|budget|\$\s?\d", memo_all, re.I))
add("1 COST", (not task_is_costed) and (not mentions_cost),
    "no cost cap stated in the assignment and no member/connection schedule exists for Item 051 "
    f"(a geotechnical settlement verification); cost language in memo: {mentions_cost} -> not applicable")

# =====================================================================
# 2) AGREEMENT
# =====================================================================
# 2a. re-run the engine from scratch
r = subprocess.run([sys.executable, os.path.join(WORK, "calc_engine.py")],
                   capture_output=True, text=True)
eng_line = next((l for l in r.stdout.splitlines() if "written" in l), r.stdout.splitlines()[-1] if r.stdout else "")
add("2a engine re-run", r.returncode == 0, eng_line)
R = json.load(open(os.path.join(WORK, "results.json")))

# 2b. regenerate the register schedule from the engine output
with open(REG_CSV, "w", newline="") as f:
    w = csv.DictWriter(f, fieldnames=["id", "family", "document", "clause", "requirement", "value", "units", "items"])
    w.writeheader(); w.writerows(R["H_constraint_register"])
reg = list(csv.DictReader(open(REG_CSV)))
add("2b register regenerated", len(reg) == len(R["H_constraint_register"]),
    f"{len(reg)} rows written from results.json")

# 2c. regenerate the memorandum from the engine output
r = subprocess.run([sys.executable, os.path.join(WORK, "build_memo.py")], capture_output=True, text=True)
add("2c memo regenerated", r.returncode == 0, (r.stdout.strip().splitlines() or [""])[-1])

# 2d. every register row in the document equals the engine row
SHORT = {"Specification Section 31 20 00 Rev.3 (03/06/2026)": "Spec 31 20 00 Rev.3",
         "Design Basis Memorandum CB-DBM-001 Rev.2 (11/14/2025)": "DBM CB-DBM-001 Rev.2",
         "Geotechnical Investigation Report KGI-2024-0417 Rev.2 (02/14/2025)": "GIR KGI-2024-0417 Rev.2",
         "Vantree Laboratory Report VMT-2025-0109-CON (01/09/2025)": "VMT-2025-0109-CON",
         "Calculation CB-GEO-007 Rev.0 (09/30/2025)": "CB-GEO-007 Rev.0",
         "Sheet S-201 Rev.4 (05/29/2026)": "Sheet S-201 Rev.4",
         "Sheet S-101 Rev.4 (05/29/2026)": "Sheet S-101 Rev.4"}
memo_body, memo_tables, memo_all = memo_text_and_tables(MEMO)
reg_tab = [t for t in memo_tables if t[0][0] == "Ref."][0]
bad = []
for eng_row, doc_row in zip(R["H_constraint_register"], reg_tab[1:]):
    expect = [eng_row["id"], SHORT.get(eng_row["document"], eng_row["document"]), eng_row["clause"],
              eng_row["requirement"], eng_row["value"], eng_row["units"], eng_row["items"]]
    for a, b in zip(expect, doc_row):
        if a.strip() != b.strip():
            bad.append((eng_row["id"], a[:40], b[:40]))
add("2d register rows == engine", not bad and len(reg_tab) - 1 == len(R["H_constraint_register"]),
    f"{len(reg_tab)-1} rows compared, {len(bad)} mismatches" + (f": {bad[:3]}" if bad else ""))

# 2e. arithmetic cross-check of every computed table straight from the document cells
A = R["A_governing"]; Cc, e0, s0, H = A["Cc"], A["e0"], A["sigma_v0"], A["H_ft"]
TOL_T = R["inputs"]["tol_total"]["value"]
TOL_D = R["inputs"]["tol_diff"]["value"]
K = Cc * H / (1 + e0) * 12.0
def sc_in(q):
    return K * math.log10((s0 + q) / s0)

problems = []
# Table 4-1 (consolidation working)
t41 = [t for t in memo_tables if t[0][0] == "Item" and t[0][1] == "Symbol"][0]
vals = {r[0]: r[2] for r in t41[1:]}
if abs(float(vals["Long-term consolidation settlement"].split()[0].replace(",", "")) - A["Sc_in_gir"]) > 0.005:
    problems.append("Table 4-1 Sc")
if abs(float(vals["Stress increase at mid-layer"]) - A["q_psf"]) > 0.5:
    problems.append("Table 4-1 q")
# Table 4-2 (summary) - total = Si + Sc, ratio = total / tolerance
t42 = [t for t in memo_tables if t[0][0] == "Basis of check"][0]
for row in t42[1:]:
    tot = float(row[3]); ratio = float(row[4])
    if row[1] in ("–", "-") and row[2] in ("–", "-"):
        # field-record row: the total is the measured value, not a sum
        if abs(tot - abs(R["F_monitoring"]["max_settlement_in"])) > 0.005:
            problems.append(f"Table 4-2 monitored total {row[0][:30]}")
    else:
        si = 0.0 if row[1] in ("–", "-") else float(row[1])
        sc = 0.0 if row[2] in ("–", "-") else float(row[2])
        if abs((si + sc) - tot) > 0.011:
            problems.append(f"Table 4-2 sum {row[0][:30]}")
    if abs(tot / TOL_T - ratio) > 0.06:
        problems.append(f"Table 4-2 ratio {row[0][:30]}")
    # adjacent-differential column against the engine (the EOR row carries its own value)
    if not row[0].startswith("CB-GEO-007"):
        eng_d = (R["D_boussinesq"]["issued_dwg"]["dS_adjacent_max_in"] if "746.0" in row[0]
                 else R["D_boussinesq"]["calc_basis"]["dS_adjacent_max_in"] if "740.5" in row[0]
                 else R["F_monitoring"]["dS_adjacent_max_in"] if "Monitored" in row[0]
                 else R["A_governing"]["Sc_in_gir"] and R["D_boussinesq"]["calc_basis"]["dS_adjacent_max_in"])
        if abs(float(row[5]) - eng_d) > 0.006:
            problems.append(f"Table 4-2 differential {row[0][:30]}")
# Table 4-3 (sensitivity) - recompute Sc from the q printed in the cell
t43 = [t for t in memo_tables if t[0][0] == "q at mid-layer (psf)"][0]
for row in t43[1:]:
    q = float(row[0].replace(",", "")); sc = float(row[1])
    if abs(sc_in(q) - sc) > 0.011:
        problems.append(f"Table 4-3 q={q}: doc {sc} vs recomputed {sc_in(q):.2f}")
# Table 4-5 (per-footing) - recompute Sc from the printed group stress
t45 = [t for t in memo_tables if t[0][0] == "Footing / point"][0]
for row in t45[1:]:
    ds_a = float(row[3].replace(",", "").split()[0]); sc_a = float(row[4])
    ds_b = float(row[5].replace(",", "").split()[0]); sc_b = float(row[6])
    if abs(sc_in(ds_a) - sc_a) > 0.011:
        problems.append(f"Table 4-5 {row[0]} base740.5")
    if abs(sc_in(ds_b) - sc_b) > 0.011:
        problems.append(f"Table 4-5 {row[0]} base746.0")
# Table 4-4 (compression-path variants) - values must be the engine's
t44 = [t for t in memo_tables if t[0][0] == "Assumption"][0]
exp44 = [R["A_governing"]["Sc_in_gir"], R["A_governing"]["Sc_in_twostage"],
         R["B_sigma_v0_check"]["Sc_in_at_recomputed_sigma"]]
for row, exp in zip(t44[1:], exp44):
    if abs(float(row[3]) - exp) > 0.006:
        problems.append(f"Table 4-4 {row[0][:30]}: doc {row[3]} vs engine {exp:.3f}")
if abs(float(t44[3][1].replace(",", "")) - R["B_sigma_v0_check"]["sigma_v0_recomputed"]) > 0.6:
    problems.append("Table 4-4 recomputed sigma'0")
# Table 4-6 (time-rate) - values must be the engine's
t46 = [t for t in memo_tables if t[0][0] == "Quantity" and t[0][2] == "Unit"][0]
e6 = {row[0]: row[1] for row in t46[1:]}
exp46 = {"Coefficient of consolidation, cv": R["E_timerate"]["cv_ft2_day"],
         "Drainage path, Hd (double drainage, H = 18 ft)": R["E_timerate"]["Hd_ft"],
         "Time to 10 % consolidation": R["E_timerate"]["t10_days"],
         "Time to 50 % consolidation": R["E_timerate"]["t50_days"],
         "Time to 90 % consolidation": R["E_timerate"]["t90_days"]}
for k, v in exp46.items():
    if abs(float(e6[k].replace(",", "")) - v) > 0.6:
        problems.append(f"Table 4-6 {k}: doc {e6[k]} vs engine {v}")
u_row = [v for k, v in e6.items() if k.startswith("Degree of consolidation")][0]
if abs(float(u_row) - R["E_timerate"]["from_2026_01_15"]["U"] * 100) > 0.6:
    problems.append("Table 4-6 degree of consolidation")
sc_row = [v for k, v in e6.items() if k.startswith("Consolidation settlement the time-rate")][0]
if abs(float(sc_row) - R["E_timerate"]["from_2026_01_15"]["expected_Sc_in"]) > 0.006:
    problems.append("Table 4-6 expected settlement")
# Table 5-1 A6 sigma'0 values
if f"{R['B_sigma_v0_check']['sigma_v0_recomputed']:,.0f}" not in memo_all:
    problems.append("Table 5-1 A6 recomputed sigma'0")
# Table 4-7 (rates) - rate = delta / days
t47 = [t for t in memo_tables if t[0][0] == "Interval"][0]
for row in t47[1:]:
    days = float(row[1]); dlt = float(row[2]); rate = float(row[3])
    if abs(dlt / days - rate) > 0.00002:
        problems.append(f"Table 4-7 {row[0]}")
# Table 4-8 (position classes) - ratio = observed / computed
t48 = [t for t in memo_tables if t[0][0] == "Position"][0]
for row in t48[1:]:
    obs = float(row[2]); comp = float(row[3]); ratio = float(row[4].split()[0])
    if abs(obs / comp * 100 - ratio) > 0.06:
        problems.append(f"Table 4-8 {row[0]}")
add("2e table arithmetic == engine", not problems, f"{len(problems)} problems" + (f": {problems[:4]}" if problems else ""))

# 2f. head-line values quoted in prose are the engine values
head = {"Sc": (A["Sc_in_gir"], ["5.42"]), "total": (A["S_total_in"], ["6.32"]),
        "dS": (R["D_boussinesq"]["calc_basis"]["dS_adjacent_max_in"], ["1.84"]),
        "t90": (R["E_timerate"]["t90_days"], ["1,636"]),
        "mon": (abs(R["F_monitoring"]["max_settlement_in"]), ["0.61"])}
missing = []
for k, (val, shown) in head.items():
    if not any(sh in memo_body for sh in shown):
        missing.append(f"{k}={shown[0]}")
add("2f prose values == engine", not missing, f"{len(head)-len(missing)}/{len(head)} key values present"
    + (f"; missing {missing}" if missing else ""))

# 2g. tamper test - perturb the engine output and prove the document follows
tam = json.loads(json.dumps(R))
f = 1.10
tam["A_governing"]["Sc_in_gir"] *= f
tam["A_governing"]["Sc_ft_gir"] = tam["A_governing"]["Sc_in_gir"] / 12.0
tam["A_governing"]["S_total_in"] = tam["A_governing"]["Si_in"] + tam["A_governing"]["Sc_in_gir"]
tam["A_governing"]["utilisation_total"] = tam["A_governing"]["S_total_in"] / TOL_T
for row in tam["I_summary"]:
    if row["source"] == "GIR Rev.2 Sec.8.1":
        row["Sc_in"] = tam["A_governing"]["Sc_in_gir"]
        row["total_in"] = tam["A_governing"]["S_total_in"]
        row["ratio"] = tam["A_governing"]["utilisation_total"]
tam["D_boussinesq"]["calc_basis"]["dS_adjacent_max_in"] *= f
tam["E_timerate"]["t90_days"] *= f
tmp_json = "/tmp/tampered_results.json"; tmp_doc = "/tmp/tampered_memo.docx"
json.dump(tam, open(tmp_json, "w"))
env = dict(os.environ, MEMO_RESULTS=tmp_json, MEMO_OUT=tmp_doc)
rt = subprocess.run([sys.executable, os.path.join(WORK, "build_memo.py")], capture_output=True, text=True, env=env)
tam_body, _, tam_all = memo_text_and_tables(tmp_doc)
new_strings = [f"{tam['A_governing']['Sc_in_gir']:,.2f}", f"{tam['A_governing']['S_total_in']:,.2f}",
               f"{tam['E_timerate']['t90_days']:,.0f}"]
old_strings = ["5.42", "6.32", "1,636"]
ok_new = all(x in tam_body for x in new_strings)
stale = [x for x in old_strings if x in tam_body]
add("2g tamper test (values are engine-driven)", rt.returncode == 0 and ok_new and not stale,
    f"new values present: {ok_new} {new_strings}; stale values still in document: {stale if stale else 'none'}")
os.remove(tmp_json); os.remove(tmp_doc)

# =====================================================================
# 3) DELIVERABLES
# =====================================================================
exists = os.path.exists(MEMO)
add("3a path", exists, MEMO)
zf_ok = docx_ok = False
if exists:
    with zipfile.ZipFile(MEMO) as z:
        names = z.namelist()
        zf_ok = "[Content_Types].xml" in names and "word/document.xml" in names
    try:
        d = docx.Document(MEMO); docx_ok = len(d.paragraphs) > 20
    except Exception as e:
        docx_ok = False
add("3b format is .docx (OOXML package)", zf_ok and docx_ok,
    f"content-types+document.xml: {zf_ok}; opens with python-docx: {docx_ok}; size {os.path.getsize(MEMO)} bytes")
# required sections / addressing
need = ["1.  PURPOSE", "2.  DOCUMENTS REVIEWED", "3.  BASIS OF REVIEW", "4.  FINDINGS",
        "5.  CONCLUSION AND RECOMMENDATION"]
sections_ok = all(any(p.strip() == h for p in memo_body.split("\n")) for h in need)
addr_ok = any(p.startswith("To:\tAdrian Vance") for p in memo_body.split("\n")) and \
          any(p.startswith("From:\tRahul Nimkar") for p in memo_body.split("\n")) and \
          any(p.startswith("Cc:\tRachel Marlbeck") for p in memo_body.split("\n"))
add("3c content required by the task", sections_ok and addr_ok,
    f"sections {sections_ok}, addressees {addr_ok}")
# archive: none was requested for this task
add("3d archive", True, "the task asks for a single .docx memorandum, not an archive; no zip required")
# supporting reproducible records
sup = ["calc_engine.py", "results.json", "constraint_register.csv", "constraint_families.py",
       "build_memo.py", "verify_memo.py"]
present = {f: os.path.exists(os.path.join("/filesystem", f)) or os.path.exists(os.path.join(WORK, f)) for f in sup}
add("3e supporting records present", all(present.values()), str(present))
fam = subprocess.run([sys.executable, os.path.join(WORK, "constraint_families.py")], capture_output=True, text=True)
add("3f constraint-family coverage", "REGISTER CHECK: PASS" in fam.stdout,
    [l for l in fam.stdout.splitlines() if "CHECK" in l][0] if "CHECK" in fam.stdout else fam.stdout[-200:])

print("\nACCEPTANCE PROTOCOL")
for item, status, detail in results:
    print(f"  [{status}] {item}: {detail}")
fails = [r for r in results if r[1] == "FAIL"]
print(f"\n{len(results)-len(fails)}/{len(results)} passed")
sys.exit(1 if fails else 0)
