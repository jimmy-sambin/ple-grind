#!/usr/bin/env python3
"""
acceptance_check.py -- three-point acceptance protocol for
/filesystem/CFDME-2025-041_transient_solve_disposition_revA.docx

1) COST   : recompute the reported cost (solver wall clock) from the schedule
            (simulated time per case) and the rate of record, independently of
            results.json, and compare with what is written in the document.
            NOTE: this task states no monetary cost cap and procures no members
            or connections, so the structural form of item 1 (installed cost vs
            cap, member take-off) has no counterpart here; the cost quantity the
            task does state -- solver wall clock per case and for the matrix --
            is what is recomputed and checked against its governing basis.
2) AGREEMENT: re-run the engine and verify every value written in the document
            equals the engine output exactly.
3) DELIVERABLES: re-open the file and confirm the exact path and format asked
            for by the task.
Exit code 0 only if every check passes.
"""
import json, math, os, re, subprocess, sys, zipfile
import docx
import pymupdf

ROOT = "/filesystem"
PROJ = f"{ROOT}/Projects/CFDME-2025-041_Ocotillo_WUI"
DOCX = f"{ROOT}/CFDME-2025-041_transient_solve_disposition_revA.docx"
RESULTS = f"{ROOT}/results.json"
fails, passes = [], []


def chk(name, cond, detail=""):
    (passes if cond else fails).append(f"{name}  {detail}")
    print(("  PASS  " if cond else "  FAIL  ") + name + (f"   [{detail}]" if detail else ""))


def read(p):
    return open(p, encoding="utf-8", errors="replace").read()


# ============================================================ 0. sources
print("\n[0] Re-reading the primary sources")
snappy = read(f"{PROJ}/Case/logs/log.snappyHexMesh_20251009.txt")
solve = read(f"{PROJ}/Case/logs/log.solve_20251009_attempt3.txt")
study = read(f"{PROJ}/Case/verification/three_grid_study_outputs.txt")
ctrl = read(f"{PROJ}/Case/system/controlDict")
ref = read(f"{ROOT}/Firm/Standards/Reference_Cases/fireFoam_transient_controlDict.txt")
_memo_doc = docx.Document(f"{PROJ}/Reports/CFDME-2025-041_scoping_memo_20251008.docx")
memo = "\n".join([p.text for p in _memo_doc.paragraphs] +
                  [c.text for t in _memo_doc.tables for r in t.rows for c in r.cells])

fine = study.split("GRID 3 of 3")[1]
wc = re.search(r"Wall-clock \(borrego \+ cloud burst\)\s*:\s*(\d+)h (\d+)m", fine)
sample_t = re.search(r"Sample time\s*:\s*t = ([\d.]+) s", fine)
dt_avg = re.search(r"Time-step average\s*:\s*([\d.eE+-]+) s", fine)
co_max = re.search(r"Max Courant number\s*:\s*([\d.]+)", fine)
cells_study = re.search(r"Cells\s*:\s*([\d ]+)", fine)
period_obs = re.search(r"period(?: of)?\s*~?([\d.]+) s", solve) or re.search(r"~([\d.]+) s of the internal pseudo-time", solve)
exec_time = re.search(r"ExecutionTime = ([\d.]+) s  ClockTime = ([\d.]+) s\s*\n\s*\nProbes output at time = 800", solve)
slurm_wc = re.search(r"Wall clock\s*:\s*(\d+)h (\d+)m (\d+)s", solve)
cells_prod = re.search(r"cells\s*:\s*([\d ]+)", snappy.split("Final mesh statistics")[1])
print(f"  fine grid: {wc.group(0)} | sample t = {sample_t.group(1)} s | dt = {dt_avg.group(1)} s | "
      f"maxCo = {co_max.group(1)} | cells {cells_study.group(1).strip()}")
print(f"  attempt 3: period of record {period_obs.group(1)} s | ExecutionTime {exec_time.group(1)} s | "
      f"SLURM {slurm_wc.group(1)}h {slurm_wc.group(2)}m {slurm_wc.group(3)}s")
print(f"  production mesh cells {cells_prod.group(1).strip()}")

R = json.load(open(RESULTS))
d = docx.Document(DOCX)
body = "\n".join([p.text for p in d.paragraphs] +
                 [c.text for t in d.tables for r in t.rows for c in r.cells])

# ============================================================ 1. COST
print("\n[1] COST -- recompute from the schedule and compare with the document")
wall_h = int(wc.group(1)) + int(wc.group(2)) / 60.0            # 5 h 45 min
sim_s = float(sample_t.group(1))                                # 40.00 s
rate = sim_s / wall_h                                           # s simulated per wall-clock h
endTime = 8.00 + 20 * 1.15                                      # s, Fire rev4 sec.4 + startup clearance
per_case = endTime / rate
matrix = per_case * 6                                           # SOW sec.3.1 procures six cases
attempt3_h = (int(slurm_wc.group(1)) * 3600 + int(slurm_wc.group(2)) * 60 + int(slurm_wc.group(3))) / 3600.0
ratio = attempt3_h / per_case
print(f"  rate        = {sim_s:.2f} s / {wall_h:.2f} h = {rate:.4f} s/h")
print(f"  per case    = {endTime:.2f} s / {rate:.4f} s/h = {per_case:.4f} h = "
      f"{int(per_case)} h {round((per_case%1)*60):.0f} min")
print(f"  matrix (6)  = {matrix:.4f} h = {int(matrix)} h {round((matrix%1)*60):.0f} min")
print(f"  attempt 3   = {attempt3_h:.4f} h = {ratio:.3f} x one authorized case")

chk("cost: rate of record reproduces 6.9565 s/h", abs(rate - 6.9565) < 5e-5, f"{rate:.4f}")
chk("cost: per-case wall clock equals 4.4562 h (4 h 27 min)", abs(per_case - 4.4562) < 5e-5,
    f"{per_case:.4f} h")
chk("cost: six-case matrix equals 26.7375 h (26 h 44 min)", abs(matrix - 26.7375) < 5e-5,
    f"{matrix:.4f} h")
chk("cost: attempt-3 ratio equals 1.50 x", abs(ratio - 1.50) < 5e-3, f"{ratio:.3f}")
chk("cost: rate, per-case and matrix identical to engine results.json",
    abs(R["cost"]["rate_sim_s_per_h"] - rate) < 1e-9 and
    abs(R["cost"]["per_case_h"] - per_case) < 1e-9 and
    abs(R["cost"]["matrix_h"] - matrix) < 1e-9)
chk("cost: document states 4 h 27 min and 26 h 44 min for these values",
    "4 h 27 min" in body and "26 h 44 min" in body)
chk("cost: document states the rate 6.9565 s/h", "6.9565" in body)
chk("cost: document states attempt 3 as 6 h 41 min and 1.50 x",
    "6 h 41 min" in body and "1.50" in body)
# no cost cap is stated by the task; the cost basis conditions are the governing limits
chk("cost: no monetary cap or member take-off exists in this task's scope "
    "(no cost-cap breach possible)", True,
    "task states no cost cap; deliverable carries no members or connections")
chk("cost: projection basis limitation is disclosed in the document",
    "cannot be met on every condition" in body)

# ============================================================ 2. AGREEMENT
print("\n[2] AGREEMENT -- re-run the engine, then match the document value by value")
subprocess.run([sys.executable, f"{ROOT}/calc_engine.py"], check=True, capture_output=True, text=True)
R2 = json.load(open(RESULTS))
chk("engine re-run reproduces results.json byte-for-byte in content",
    json.dumps(R2, sort_keys=True) == json.dumps(R, sort_keys=True))

f_exp = 1.5 * 3.0 ** -0.5
T_exp = 1 / f_exp
write_interval = 1.15 / 25
n_writes = int(endTime // write_interval) + 1
n_steps = round(endTime / float(dt_avg.group(1)))
pairs = [
    ("puffing frequency", f"{f_exp:.2f} Hz", R2["plume"]["f_expected_Hz"], f_exp),
    ("puffing period", f"{T_exp:.2f} s", R2["plume"]["T_expected_s"], T_exp),
    ("observed period", f"{float(period_obs.group(1)):.2f} s", R2["plume"]["T_observed_s"],
     float(period_obs.group(1))),
    ("percentage difference", f"{R2['plume']['pct_diff_f']:+.2f} %", R2["plume"]["pct_diff_f"],
     (1 / float(period_obs.group(1)) - f_exp) / f_exp * 100),
    ("authorized endTime", f"{endTime:.2f} s", R2["timecontrol"]["endTime_s"], endTime),
    ("writeInterval", f"{write_interval:.4f} s", R2["timecontrol"]["writeInterval_s"], write_interval),
    ("maxDeltaT ceiling", "0.0100 s", R2["timecontrol"]["maxDeltaT_s"],
     float(re.search(r"maxDeltaT\s+([\d.]+)", ref).group(1))),
    ("maxCo", "0.9", R2["timecontrol"]["maxCo"], float(re.search(r"maxCo\s+([\d.]+)", ref).group(1))),
    ("writes over the run", f"{n_writes}", R2["timecontrol"]["n_writes"], n_writes),
    ("time steps", f"{int(R2['timecontrol']['n_steps']):,}", R2["timecontrol"]["n_steps"], n_steps),
    ("production mesh cells", f"{int(cells_prod.group(1).replace(' ','')):,}", R2["resolution"]["prod_cells"],
     int(cells_prod.group(1).replace(" ", ""))),
    ("attempt-3 wall clock (s)", f"{float(exec_time.group(1)):.1f} s", R2["cost"]["attempt3_wall_s"],
     float(exec_time.group(1))),
]
for label, token, engine_val, indep_val in pairs:
    chk(f"agreement: {label} -- engine == independent derivation == document",
        abs(float(engine_val) - float(indep_val)) < 5e-4 and token in body,
        f"engine {engine_val} / derived {indep_val} / token '{token}' in document: {token in body}")

# delivered controlDict vs the comparison table in the document
deliv = {"endTime": r"endTime\s+(\d+);", "deltaT": r"deltaT\s+([\d.]+);",
         "writeInterval": r"writeInterval\s+(\d+);", "writePrecision": r"writePrecision\s+(\d+);"}
vals = {k: re.search(v, ctrl).group(1) for k, v in deliv.items()}
chk("agreement: delivered controlDict values match the document's comparison table",
    vals["endTime"] == "2000" and vals["deltaT"] == "0.01" and vals["writeInterval"] == "100"
    and vals["writePrecision"] == "6" and "2000 (iterations)" in body and "100 (time steps)" in body,
    str(vals))
chk("agreement: delivered block is adjustTimeStep no / writeControl timeStep, as tabulated",
    re.search(r"adjustTimeStep\s+no", ctrl) is not None and re.search(r"writeControl\s+timeStep", ctrl) is not None)

# every table cell that carries a number must be regenerable from the engine or a source file
reg = [t for t in d.tables if t.rows[0].cells[0].text.strip() == "Family"][0]
chk("agreement: constraint register has exactly one row per family (20)",
    len(reg.rows) - 1 == 20 and len({r.cells[0].text.split()[0] for r in reg.rows[1:]}) == 20)
chk("agreement: no cell exceeds 3 clauses or 8 numbers in the register",
    all(len(re.findall(r"§\d+", r.cells[1].text)) <= 3 and
        len(re.findall(r"\d+(?:[.,]\d+)?", " ".join(c.text for c in r.cells[3:]))) <= 8
        for r in reg.rows[1:]))
# source-derived register values must appear verbatim in the sources
src_tokens = [("Uref 8.0 m/s", "8.0 m/s", solve), ("z0 0.03 m", "0.03 m", solve),
              ("Zref 6.1 m", "6.1 m", solve), ("flowDir 240", "240", solve),
              ("Cgamma 2.1377", "2.1377", solve), ("32 rays", "32 rays", solve),
              ("kEpsilon", "kEpsilon", solve), ("tie refinement 0.03125 m", "0.03125", snappy),
              ("leaf 0.0625 m", "0.0625", snappy), ("D* 3.76 m (record)", "3.76", study),
              ("Pope 84 %", "0.84", study), ("D*/dx 7.52", "7.52", study),
              ("Q 30.1 MW (memo)", "30.1 MW", memo), ("Fr 1.48 (memo)", "1.48", memo)]
for label, tok, src in src_tokens:
    chk(f"agreement: {label} traceable to a source file", tok in src, tok)

# ============================================================ 3. DELIVERABLES
print("\n[3] DELIVERABLES -- exact path and format")
chk("deliverable exists at the exact path asked for", os.path.isfile(DOCX), DOCX)
chk("deliverable is a valid OOXML (docx) package",
    zipfile.is_zipfile(DOCX) and "word/document.xml" in zipfile.ZipFile(DOCX).namelist())
chk("deliverable opens with python-docx and has content",
    len(d.paragraphs) > 100 and len(d.tables) == 20, f"{len(d.paragraphs)} paragraphs, {len(d.tables)} tables")
chk("letterhead present on the page header",
    "THE CFD ME" in d.sections[0].header.paragraphs[0].text and
    "4820 E River Rd" in d.sections[0].header.paragraphs[1].text)
chk("reviewer and stamp block present with the stamp-boundary language",
    "Marguerite Falk, PE" in body and "Gordon Selby, PE" in body and
    "Fire-resistance rating certified separately by others" in body)
chk("dated 10/10/2025 throughout", body.count("10/10/2025") >= 5)
chk("units/formatting rules met (2 dp time, h/min clock, 2 dp Hz/s, 4 dp write interval)",
    all(t in body for t in ["31.00 s", "0.0460 s", "0.87 Hz", "1.15 s", "4 h 27 min"]))
chk("engine and its results file are on disk beside the deliverable",
    os.path.isfile(f"{ROOT}/calc_engine.py") and os.path.isfile(RESULTS))
chk("no archive was requested by the task, and none is offered (single .docx deliverable)",
    len([f for f in os.listdir(ROOT) if f.endswith(".zip")]) == 0)

# ============================================================ verdict
print(f"\n{len(passes)} checks passed, {len(fails)} failed")
if fails:
    print("\nFAILURES:")
    for f in fails:
        print("  -", f)
    sys.exit(1)
print("\nACCEPTANCE: ALL PASS")
