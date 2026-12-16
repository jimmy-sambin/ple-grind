`output/submission.zip` is written and validated — it contains exactly the five required files.

## Deliverables

| file | content |
|---|---|
| **lateral_schedule.xlsx** | 9 worksheets as specified: DeckZones (12 zones), ChordSchedule (12 lines), Piers (73 legs / 63 panels), ShearWalls (72 = 12 scenarios × 6 lines), Diaphragm (216 = 12 × 6 × 3 quarter-point stations), Chords (144 = 12 × 12), Drift (24), Convergence (3 levels), Cost (26 items) — no blanks |
| **diaphragm_plan.dxf** | Two plan views (TRANSVERSE and LONGITUDINAL) on the building grid in feet, on layers S-DIAP-SHEAR, S-DIAP-ZONE, S-WALL-REAC, S-CHRD, S-COLL, S-ANNO-TEXT, S-GRID, with unit-shear diagrams, wall reactions, grid, and an "ALL LOADS SHOWN ARE ASD" statement |
| **constraint_register.xlsx** | 128 rows, one document per row, citing issued (non-superseded) criteria, wind/topo studies, AHJ letter, survey/scan, catalogues, OBD, spec and drawing notes |
| **calculations.pdf** | 13 pages, 8.5 × 11 portrait: design basis, wind pressures, parapet cantilever transfer, DIAPH-MT + VE-1, diaphragm shears, shear-wall loads/reactions, chord forces, connections, drifts/convergence, deck design and cost, ASD statement |
| **design_basis.md** | Both required tables (9 named items; governing scenario per wall line) plus 17 documented document conflicts and their resolution |

## Key results

- **Wind:** V = 115 mph, Risk Cat. III, Exposure C, Kd = 0.85, Kzt = 1.19, Ke = 0.867 (zg = 3940 ft), q_h = 28.75 psf; 12 scenarios W01–W12.
- **As-built geometry:** 63 panels, 73 legs (S14 field-cut opening found; N108–N111 screen wall at 36.00 ft); 12 deck zones (39,600 sf).
- **Analysis:** DIAPH-MT reproduces every published VE-1 value exactly (240/273, 20.00 kips, 10.00/10.00, 185.2 plf, 2.57 kips, 0.1669 in); L2→L3 W-line reaction change **0.16 %** (limit 5 %).
- **Design:** 4 deck types — D18-36/9-4 (Z11, Z12, Z13, Z23, Z32), D16-36/9-6 (Z33), D22-36/7-4 (Z41, Z43), D22-36/4-2 (others, Z22 with G′×1.15); chords C-E2 = PL5x1/2, all others PL3x3/8; 161 E1 embeds; 40 T1 tie-downs.
- **Acceptance:** maximum diaphragm drift **0.505 in** (limit 0.55); all zone unit shears below ASD capacity at L2 (max 1263 plf in Z33 vs 2294 plf).
- **Cost:** installed $321,116 (deck $178,608; chords $14,723; embeds $29,785; tie-downs $98,000) — **$11,116 over** the $310,000 Owner cap; documented. The generator-yard E2 panels also exceed the standard B1 base capacity (recorded in the calculations as requiring a panel-specific connection by others).