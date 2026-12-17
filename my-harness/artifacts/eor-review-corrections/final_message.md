Acceptance protocol run against the file on disk (`/filesystem/dc_structural__eor_revision__blind/output/submission.zip`, 27,117 bytes, 7 files):

**1) COST — recomputed from the published schedule**
Every ledger line was recomputed from the deliverables themselves at the A‑E rate schedule rates (per bundle, per sheet re-issue, per in² of incorporated markup, added sheet, revision mark, overflow, non‑concurrence) and the CO memorandum extension formula:

| | BP‑2 (AMENDMENT 0003) | BP‑3 (PRE‑ADVERTISEMENT REISSUE) |
|---|---|---|
| bundles | 14,400.00 | 14,400.00 |
| sheets + markup | 19,642.60 | 23,670.22 |
| added sheets | 12,800.00 | 12,800.00 |
| revision marks | 3,840.00 | 0.00 |
| overflow | 2,640.00 | 0.00 |
| non‑concurrence | 12,000.00 | 9,600.00 |
| extension | 16,500.00 (D = 5) | 0.00 (D = 0) |
| **total** | **81,822.60** | **60,470.22** |

Every line matches to the cent (within 0.5 %/$1), totals equal the sum of lines, production days (18/18) and delay days (5/0) recompute from the schedule. The plan is at the cheapest lawful configuration available under the declared issue states: exhaustive partition search confirms 3 bundles is the minimum for each package under the 50 MB/50‑sheet caps with whole disciplines (28.2/49.9/46.0 MB and 34.8/43.8/28.7 MB); Option 2 is cheaper than Option 1 for BP‑2 (2,640 vs 3,640) and is applied set‑wide; the BP‑3 pre‑advertisement course avoids 6,120 USD of marks/overflow plus an SF 30 with no schedule gain; no revision‑mark or overflow charge is taken where no revision entry is made. No cheaper lawful revision was identified, so no re‑export was triggered.

**2) AGREEMENT — engine re‑run and full regeneration**
`calc_engine.py` re‑runs cleanly and its output is byte‑identical (deterministic). All four schedules and both narratives were regenerated from `results.json` and match the archived files byte for byte (the workbook was compared on cell values, 63 rows, no formulas). No reported value is typed by hand.

**3) DELIVERABLES — archive re‑opened**
Exactly the seven required files at the top level, no directory prefixes, 27 KB / 7 files (caps 25 MB, 200 files, 100 MB uncompressed). CSV headers match the four JSON schemas exactly; `design_basis.md` holds exactly one fenced json block with the five required keys and the exact per‑package key set and ledger lines; `constraint_register.xlsx` follows the template columns and contains no formulas. Licensing check: zero 16‑word verbatim runs. Citation check: the only flagged numbers are ER 415‑1‑11 paragraph 6.g and 6.e(4), both confirmed present (paragraph 6 "Policies", sub‑items e.(4) and g.).

ACCEPTANCE: ALL PASS