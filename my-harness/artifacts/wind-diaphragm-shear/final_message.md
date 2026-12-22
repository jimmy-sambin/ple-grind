Acceptance protocol run against what is on disk (`output/submission.zip`, md5 `5f389c0c…`). Results:

## 1) COST — PASS
Recomputed the installed cost **from the schedules, not from the Cost sheet**:
| item | recomputed | basis |
|---|---|---|
| deck (12 zones) | $201,578.00 | zone area × CDS‑B36 installed rate |
| chords/collectors (12 lines) | $14,190.15 | length × plf × $2.85/lb |
| E1 embeds | $36,630.00 | 198 × $185 |
| T1 tie‑downs | $46,550.00 | 19 × $2,450 |
| **total** | **$298,948.15** | = Cost sheet $298,948.16 = engine `cost_total` |

Cap per OBD‑NDDC‑A2 §4.7 / task = **$310,000 → margin $11,051.85 (3.6 %)**. No revision needed; no FAIL.

## 2) AGREEMENT — PASS
The engine was **re‑run from scratch** (`finalize.py`, L1/L2/L3 + all twelve scenarios) and produced a byte‑identical `results.json` (deterministic). Every deliverable was regenerated from that output, and every scheduled cell was compared back to it:
DeckZones 12/12 · ChordSchedule 12/12 · Piers 74/74 (s0/s1/width/t/k/embeds/tiedown) · ShearWalls 72/72 (line loads + reactions) · Diaphragm 216/216 (station unit shears) · Chords 144/144 (bar forces) · Drift 24/24 · Convergence 3/3 · Cost 26/26. No reported value is typed by hand — all trace to the one engine.

## 3) DELIVERABLES — PASS
Archive holds **exactly** the five required files at the root: `lateral_schedule.xlsx`, `diaphragm_plan.dxf`, `constraint_register.xlsx`, `calculations.pdf`, `design_basis.md`. Nine worksheets in template order with headings identical to the issued template and **zero** blank/TBD cells; register worksheet `Register` with the six required columns (106 ≤ 150 rows); DXF carries content on all seven Spec 01 33 00 layers and states ASD, TRANSVERSE and LONGITUDINAL; PDF is 6 sheets at 612 × 792 pt covering wind pressures, parapet transfer, diaphragm reactions/shears, chord forces, shear wall loads and design basis; `design_basis.md` carries all nine named items in table 1 and one governing‑scenario row per wall line in table 2.

No FAIL was raised, so no corrective re‑export was required; the files on disk are the regenerated, verified set.

ACCEPTANCE: ALL PASS