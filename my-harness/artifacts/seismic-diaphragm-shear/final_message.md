The acceptance protocol has been run against the archive on disk and every item passes; one real defect was found and fixed (the capital-cap row sat in the COST sheet's AMOUNT column, so a column sum double-counted it — the budget block now sits outside the amount column).

## Acceptance results (from `work/acceptance_check.py`, run against `output/submission.zip`)

**1) COST — PASS.** The installed cost was re-derived independently from the schedule in the design record (PROC‑114 Rev 2 rates and quantity basis): deck on net zone area 69 928.00 + 67 joints × RPC‑24 25 795.00 + 92 panels × BA2 83 720.00 + 1 472 lin ft C1 16 780.80 + 106 WA2 anchors 18 232.00 + 92 panels × intermediate-precast premium 170 200.00 = **$384 655.80 ≤ $395 000 cap** (97.4 %, headroom $10 344.20). The COST sheet's amount-column sum and its total row both equal that value, and the sheet now keeps the cap/headroom outside the amount column.

**2) AGREEMENT — PASS, 516 numeric checks, 0 failures.** `calc_engine.py` was re-run (bit-identical results — 0 diffs against the previous run) and every deliverable regenerated from `results.json`: WEIGHTS, BASE_SHEAR, DIAPHRAGM_FORCES (zone areas, design unit shears, φSₙ, patterns), WALL_FORCES (4 walls × 12 cases + Aₓ), PARAPET_ANCHORAGE (kₐ, F_p, transfer, mark, spacing, demand, capacity), CHORD_FORCES (mark, demand, capacity), SEGMENT_FORCES (k_seg, segment force, joint shear, tie-down — each recomputed from Stage A), DEFLECTIONS (δ and C_dδ/I_e for all 12 cases), COST, every field of `design_record.json`, every DXF wall/zone/chord label and the w_px line loads, and the key numbers in the narrative.

**3) DELIVERABLES — PASS.** Archive contains exactly `design_record.json`, `diaphragm_plan.dxf`, `seismic_calculations.xlsx`, `constraint_register.xlsx`, `design_basis.md` (no enclosing folder, byte-identical to the generated sources, integrity test OK); the workbook has all six required sheets (plus SEGMENT_FORCES, DEFLECTIONS, COST); the DXF has all seven required layers in the layer table and in use; the register has the exact six-column header with 72 cited rows.

## Package summary
- **System:** intermediate precast shear walls, R = 4.0, Ω₀ = 2.5 → 2.0 (collectors, footnote b), C_d = 4.0, permitted in SDC D to 40 ft (UFC 3‑301‑01 Table 3‑1 row A.6) at hₙ = 31 ft; LRFD throughout.
- **Basis:** S_DS 0.44 / S_D1 0.24, Site Class D, RC III, I_e 1.25, SDC D, C_s 0.1375, **W = 2 270.5 kip, V = 312.2 kip**; w_px 1 105 plf (E‑W) / 947 plf (N‑S).
- **Design:** 12 deck zones P1–P5 with ≥10 % margin; C1 chords/collectors (Ω₀ = 2.0 on drag struts); 1 × RPC‑24 per joint (8.0 vs 18.0 kip); BA2 per panel (max 54.9 vs 66 kip); WA2 @ 8 ft (10.91 vs 13.95 kip); subdiaphragm 60 ft × 40 ft (L/D 0.67); max final diaphragm deflection 3.62 in ≤ 4.00 in.
- **Cost:** $384 656 against the $395 000 cap.

ACCEPTANCE: ALL PASS