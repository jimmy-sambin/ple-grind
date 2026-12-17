Acceptance protocol complete. Results:

**1) COST — PASS.** Installed cost rebuilt independently from the PROC‑114 Rev 2 schedule (rates typed separately from the engine) and the actual selections:

| item | USD |
|---|---|
| deck attachment (12 zones × pattern) | 80,646 |
| chords / collectors / drag struts (1,660 lin ft; C1 840 ft, C1 opening 400 ft, C2 drag 420 ft) | 30,012 |
| panel joint connectors (47 joints × 1 RPC‑24) | 18,095 |
| panel base tie-downs (81 panels; BA2 on S/W/E, BA1 on N) | 62,790 |
| wall‑to‑diaphragm anchors (840 ft ÷ 6 ft, WA1) | 13,440 |
| intermediate‑precast SFRS premium (81 panels) | 149,850 |
| **TOTAL** | **354,833** |
| cap (task / PROC‑114) | 395,000 |

The independent recomputation equals the engine value exactly ($354,833) and is 40,167 under the cap, so no re‑sizing was required.

**2) AGREEMENT — PASS.** The engine was re-run from scratch (`calc_engine.build_results()`), every deliverable regenerated from that output, and each printed value verified back against the fresh engine output: WEIGHTS, BASE_SHEAR, DIAPHRAGM_FORCES (per case and per zone), WALL_FORCES (all 12 cases × 4 lines plus all 18 piers), PARAPET_ANCHORAGE, CHORD_FORCES (20 lines), every `reported` field in `design_record.json`, every numeric DXF label (F_x, w_px, zone unit shears, member axial forces), and the markdown tables. Zero mismatches; all capacities and the 4.0 in deflection / 0.020 h_sx drift limits are satisfied (worst utilisations: deck 0.87, chord 0.84, tie-down 0.86, anchorage 0.73, deflection 0.68).

**3) DELIVERABLES — PASS.** `output/submission.zip` holds exactly the five requested files at the root (no enclosing folder), all open cleanly: `design_record.json` (JSON, template keys), `diaphragm_plan.dxf` (ezdxf audit 0 errors, all seven required layers present and populated, LRFD statement and revision block), `seismic_calculations.xlsx` (six sheets in the specified order with the template headers, no formula cells), `constraint_register.xlsx` (102 rows, template header, ≤1 document / ≤3 clauses / ≤8 numbers per row, no superseded sources), `design_basis.md`. Archive members are byte‑identical to the verified files on disk.

503 automated checks run, 0 failures.

ACCEPTANCE: ALL PASS