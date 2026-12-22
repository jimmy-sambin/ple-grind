Acceptance protocol run against what is on disk. Results:

**3) DELIVERABLES** (checked first, since it is what is graded) — `output/submission.zip` holds all six required files at the archive root plus `attribution.md`; every entry is byte-identical (md5) to the loose file it was built from; headers match the required column lists (extra columns only); row counts 294 / 42 / 42 / 176; `temporary_works.json` carries `designer`, `drawing_reference` and 42 `zone_lifts`, each with every field the verifier reads; `method_note.md` 2,188 words. Archive integrity test: OK.

**1) COST** — recomputed independently from the delivered files (component counts × catalogue cost units, TWP-09 10.1, plus 4 units per day to each zone-lift's declared finish, 10.2), not from the engine: **22,773 units of temporary works + 17,748 units of programme cost = 40,521 units** (965 per zone-lift; cheapest 451 at L2-Z-D-N, dearest 1,588 at L4-Z-B-N). Every zone-lift's declared `cost_units` block equals the recomputation to 1e-6. No cap is exceeded, so no design revision was required:

| cap (governing clause) | measured | limit | verdict |
|---|---|---|---|
| completion day (3.3) | 216 | 250 | PASS |
| crane hours/day (8.1) | 9.25 | 10 | PASS |
| gangs at work/day (8.2) | 5 | 8 | PASS |
| soffit area in yard (8.3) | 3,574.9 sf | 3,600 sf | PASS |
| scaffold face in yard (8.3) | 90 ft | 120 ft | PASS |
| laydown units (8.4) | 12 | 16 | PASS |
| stair cores shored/day (7.3) | 1 | 1 | PASS |

Measured on the *inclusive* day reading (the stricter of the two possible re-simulations). TWP-09 10.3 sets the price ceiling as "a certified bound", which is not published in the corpus; the only stated monetary/phasing ceiling is the day-250 completion date, which is met with 34 days of float.

**2) AGREEMENT** — the engine was re-run from `src/best_weights.json` and every delivered sheet regenerated from its output: price 40,521 and completion 216 reproduced exactly; **5,502 cell comparisons** (2,646 sequence, 210 stability, 336 occupancy, 2,310 temporary-works) with **0 mismatches**; the constraint register is emitted entirely by the generator from the engine's design dict and the in-force parameter schedule (130/130 families covered, 130/130 value agreement, no citation to rev B, the rev A baseline or MS-14); and re-running `write_deliverables.py` reproduces every deliverable **byte-for-byte**.

Final deliverables in `/filesystem/field_eng__constructability_4d__blind/output/` (packaged in `submission.zip`): `construction_sequence.csv` (294 activities, 42 zone-lifts, day 0–216), `stability_check.csv` (42 rows, all `temporary_bracing`, all `pass`, demand 5,792–9,512 lb vs capacity 8,000–12,000 lb), `temporary_works.json` (SP-16 shores at 4.0/3.5 ft grid, RS-16 reshores at 8 ft for all 42 lifts, SF-3 access scaffold tied at 13/32.5/52 ft, Option (3) crane study), `occupancy_report.csv`, `constraint_register.csv` (176 rows, 24 in-force documents), `method_note.md`, plus `attribution.md` carrying the LivingBIM CC BY 4.0 conditions.

ACCEPTANCE: ALL PASS