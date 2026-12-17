#!/usr/bin/env python3
"""
Self-check of the deliverables in output/. Verifies that every number the memo
reports is the number calc_engine.py computed, that the register holds exactly one
row per family, and that the files parse. Prints PASS/FAIL per check and exits
non-zero on any failure.

Run: python3 verify_deliverables.py
"""
import csv, json, os, re, sys
import docx

HERE = os.path.dirname(os.path.abspath(__file__))
DOCX = os.path.join(HERE, "CFDME-2025-041_validation_memo_E119_20251010.docx")
R = json.load(open(os.path.join(HERE, "validation_results.json"), encoding="utf-8"))

fails = []


def check(name, cond, detail=""):
    print(("PASS  " if cond else "FAIL  ") + name + (f"   [{detail}]" if detail else ""))
    if not cond:
        fails.append(name)


# ---------------------------------------------------------------- memo text
d = docx.Document(DOCX)
chunks = [p.text for p in d.paragraphs]
for t in d.tables:
    for row in t.rows:
        for c in row.cells:
            chunks.append(c.text)
blob = "\n".join(chunks)
flat = re.sub(r"\s+", " ", blob)

check("memo opens and has body text", len(blob) > 20000, f"{len(blob)} chars")
check("memo tables present", len(d.tables) >= 15, f"{len(d.tables)} tables")
check("no unrendered placeholders", not re.search(r"\{[a-z_]+\}|None\b|nan\b|TODO", blob))

# ------------------------------------------------- one-line rollup, in order
S, D, E = R["S_min"], R["D_min"], R["E_min"]
roll = f"S = {S:.0f} min"
check("rollup: S appears with unit", f"S = {S:.0f} min" in flat)
check("rollup: D appears with unit", f"D = {D:.0f} min" in flat)
check("rollup: E carries its sign", f"E = S − D = +{E:.0f} min" in flat)
check("rollup: u_val appears with unit", f"u_val = ±{R['u_val_reported_min']:.0f} min" in flat)
box_start = flat.find("THE ROLLUP, IN THE FORM THE PROCEDURE REQUIRES")
box = flat[box_start:box_start + 1200]
i_s = box.find(f"S = {S:.0f} min"); i_d = box.find(f"D = {D:.0f} min")
i_e = box.find(f"E = S − D = +{E:.0f} min"); i_u = box.find(f"u_val = ±{R['u_val_reported_min']:.0f} min")
check("rollup box is present", box_start > 0)
check("rollup order in the box is S, D, E, u_val", 0 <= i_s < i_d < i_e < i_u, f"{i_s}<{i_d}<{i_e}<{i_u}")

# ------------------------------------------------- arithmetical consistency
check("E = S - D", abs(E - (S - D)) < 1e-9, f"{S} - {D} = {E}")
check("criterion = 10% of D", abs(R["criterion_min"] - 0.10 * D) < 1e-9, f"{R['criterion_min']}")
check("u_val = RSS(4,6,5)", abs(R["u_val_min"] - (4**2 + 6**2 + 5**2) ** 0.5) < 5e-3, f"{R['u_val_min']}")
check("primary criterion is NOT met", R["primary_criterion_met"] is False)
check("error exceeds u_val", R["within_u_val"] is False)
check("largest passing S = 1.10 D", abs(R["S_max_clearing_criterion_min"] - 1.10 * D) < 1e-9,
      f"{R['S_max_clearing_criterion_min']}")
check("memo states the largest passing prediction",
      f"{R['S_max_clearing_criterion_min']:.2f} min" in flat)
check("memo states |E| against criterion", f"{R['criterion_min']:.2f} min" in flat)
check("memo states |E| against u_val factor", f"{R['E_over_uval']:.1f}" in flat)

# ------------------------------------------------- crossings vs raw samples
_raw = [ln for ln in open(os.path.join(HERE, "E119_crossing_analysis.csv"), encoding="utf-8")
        if ln.strip() and not ln.lstrip('"').startswith("#")]
rows = [r for r in csv.DictReader(_raw) if r.get("quantity")]
by = {r["quantity"]: r for r in rows}
sp = by["single-point (governing)"]
check("single-point crossing brackets 202.0 degC",
      float(sp["bracket_T_lo_degC"]) < 202.0 < float(sp["bracket_T_hi_degC"]), sp["crossing_min"])
check("reported S is the nearest minute of the crossing",
      round(float(sp["crossing_min"])) == int(sp["crossing_min_reported"]) == int(S), sp["crossing_min"])
check("average crossing brackets 160.0 degC",
      float(by["average (nine-TC mean)"]["bracket_T_lo_degC"]) < 160.0
      < float(by["average (nine-TC mean)"]["bracket_T_hi_degC"]))
check("average crossing reported to nearest minute",
      round(float(by["average (nine-TC mean)"]["crossing_min"])) == int(R["S_avg_min"]))
check("crossing differs from the tripping sample (interpolation used)",
      float(sp["crossing_min"]) != float(sp["sample_trip_t_min"]),
      f"{sp['crossing_min']} vs {sp['sample_trip_t_min']}")

# ------------------------------------------------- diagnostics in the memo
dia = R["diagnostics"]
check("separation test = 45 min", dia["separation_test_min"] == 45.0)
check("separation run reported = 45 min", dia["separation_run_reported_min"] == 45)
check("separation in memo", f"{dia['separation_run_min']:.1f} min" in flat)
check("elevation test = 85 degC", dia["elevation_test_degC"] == 85.0)
check("elevation run in memo", f"{dia['elevation_run_degC']:.1f} °C" in flat)
check("elevation run > elevation test (bridge not under-represented)",
      dia["elevation_run_degC"] > dia["elevation_test_degC"], f"{dia['elevation_run_degC']} vs {dia['elevation_test_degC']}")

# ------------------------------------------------- dispositions present
for phrase, name in [("not admissible", "client figure rejected on §6"),
                     ("reissued", "reissued-report route stated"),
                     ("AZ PE #45106", "certifying PE identified"),
                     ("CFD thermal analysis only. Fire-resistance rating certified separately by others.",
                      "stamp block verbatim"),
                     ("CLOSED", "checklist item closed"),
                     ("STAYS OPEN", "checklist items open"),
                     ("10/27/2025", "confirmatory window addressed"),
                     ("E ± u_val", "future comparison form stated")]:
    check(f"memo covers: {name}", phrase in flat)

# ------------------------------------------------- register
reg = [r for r in csv.reader(open(os.path.join(HERE, "constraint_register.csv"), encoding="utf-8"))
       if r and not r[0].startswith("#")]
hdr, reg = reg[0], reg[1:]
fams = [r[0] for r in reg]
check("register: one row per family", len(fams) == len(set(fams)), f"{len(fams)} rows, {len(set(fams))} unique")
check("register: column count", all(len(r) == len(hdr) for r in reg), f"{len(hdr)} cols")


def nnums(txt):
    t = re.sub(r"(RBFMT-25-0918|IWFPE-CERT-25-0374|CFDME-[A-Z0-9\-]+|rev \d|§\s*[\d\.\-]+|Sec\.? ?[\d\.\-]+|"
               r"p\.\d+[\-\d]*|20\d\d-\d\d-\d\d|m3|m·K|kg·K|W/m2|hr-ft2)", "", txt)
    return re.findall(r"\d+(?:\.\d+)?", t)


worst = max(len(nnums(" | ".join(r[4:6]))) for r in reg)
check("register: <= 8 numbers in every value field", worst <= 8, f"max {worst}")
check("register: every row has a clause and an evidence cell",
      all(r[2] and r[6] for r in reg))
check("register: machine keys unique", len({r[7] for r in reg}) == len(reg))

# ------------------------------------------------- checker output
fc = open(os.path.join(HERE, "families_check.txt"), encoding="utf-8").read()
check("family checker ran with zero gaps", "GAPS (substantive family with no register row): 0" in fc)

print()
print("RESULT:", "ALL CHECKS PASSED" if not fails else f"{len(fails)} FAILURES -> {fails}")
sys.exit(0 if not fails else 1)
