Acceptance protocol run in full against what is on disk, with a fresh re-run of the calculation chain (`build_conditions.py` → `calc_engine.py` → `pack.py`) and an independent re-derivation of every reported value (device recount from the symbol inventory, pair counts, assemblies/multiplicities, price-list bands parsed straight from the issued markdown rather than the engine's tables, carton/spare arithmetic).

**1) COST — PASS.** The installed cost is recomputed from the priced schedule itself: work (basket) = **$10,317.13** = sum of the 62 attribution rows, equal to the independent re-derivation to the cent; purchase (work + 5 % spare, rounded to whole cartons) = **$12,211.91** ≥ work. Every one of the 79 bill lines carries the price-list rate for the band its own required quantity lands in, and extended = quantity × unit price on all lines. The task states **no cost cap** and no budget limit appears in the OPR or criteria manual, so no design revision is triggered; there are no members or connections in this takeoff to lighten (the schedule is a device/assembly bill).

**2) AGREEMENT — PASS.** All five files regenerate byte-for-byte from the engine output. Checked value by value:
- `takeoff.csv` quantities == independently recounted devices; all 17 legend marks present, only R8/F5/F6 zero.
- `locations.csv` per-(sheet, type mark) totals == recounted devices (171 rows) and per-(type mark, condition) counts == recounted conditions; identical to `bom.csv`'s 25 pairs.
- `bom.csv` attribution quantities == device count × assembly multiplicity on every row, one purchase row per required catalogue item, no NaN, no formulas, no single-price conflicts per item.
- `basis.md` states the regenerated basket total and every required narrative element.

**3) DELIVERABLES — PASS.** Archive re-opened: exactly `takeoff.csv`, `locations.csv`, `bom.csv`, `register.csv`, `basis.md`; headers exactly as specified (`takeoff` 17 rows, `locations` 171, `bom` 62 attribution + 17 purchase, `register` 23 rows covering E-01…E-22 + E-04b), every cell populated, basis.md 203 lines.

Report of the run is saved as `output/acceptance_report.txt` (44 checks, 0 failed); the graded artefact is `output/submission.zip` (sha1 758b6eaf3d65).

ACCEPTANCE: ALL PASS