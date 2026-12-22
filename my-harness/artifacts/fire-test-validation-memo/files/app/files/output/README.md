# CFDME-2025-041 — Section 7 validation memo (deliverables)

Prepared 10/10/2025 from the file server as it stands. No new runs, no new tests, and no action
requested of Red Butte Fire & Materials Testing or Ironwood Fire Protection Engineering.

## Files

| File | What it is |
| --- | --- |
| `CFDME-2025-041_Section7_validation_memo_revA.docx` | **The deliverable** — Word memo, 15 pp., §1 answers on request, §2 sources, §3 assembly identity, §4 governing criterion and crossing times, §5 the §7 stub, §6 D and the client's 129 min figure, §7 the E = S − D rollup with u_val and both comparisons, §8 the largest prediction that would have cleared the criterion, §9 the two diagnostic comparisons, §10 where the rework belongs and whether it has started, §11 consequences for the rest of Phase 1, §12 what it does and does not establish about the wildfire claim, §13 the rating consequence and who may act, §14 checklist disposition, §15 drop-in replacement text for report §7, §16 paragraph for Bianca, §17 sign-off, Appendix A constraint register (20 families), Appendix B crossing record |
| `CFDME-2025-041_Section7_validation_memo_revA.pdf` | Read-only rendering of the same memo |
| `calc_engine.py` | Single source of truth: reads `Validation/E119_companion_sim_results.csv`, interpolates the two crossing times, computes E, the criterion, u_val, the limits and the diagnostics, writes `results.json` and `crossing_record.csv` |
| `results.json` | Every computed quantity, with units and source clauses |
| `crossing_record.csv` | Crossing-time and rollup record with units and clause citations |
| `requirement_register.csv` | Constraint register: one row per constraint family the design-basis documents define (20 rows), value only where the governing clause states it |
| `_build/` | Generator scripts (`register.py`, `build_memo.py`) — the memo is generated from `results.json` + `register.py`; nothing is typed into it by hand |

Reproduce: `cd output && python3 calc_engine.py && python3 _build/build_memo.py`
(needs `python-docx`; the memo is written to this folder).

## Headline numbers

- Governing criterion: **single-point unexposed-face rise, 181 °C**, reached at **131 min** in the run
  (average 139 °C rise at 176 min); **118 min** in the certified test of record (average 163 min).
- **S = 131 min, D = 118 min, E = +13 min, u_val = ±9 min** (RSS of 4 / 6 / 5 min = 8.77 min).
- Acceptance criterion **|E| ≤ 10 % of D = 11.8 min**: 13 min fails it by 1.2 min (11.0 % of D).
- **|E| = 13 min > u_val = 9 min**: resolved model error, not scatter; sign positive = endurance over-predicted.
- Largest prediction that would have cleared the criterion: **S ≤ 129.8 min** (≤ 126.8 min to sit inside u_val too).
- Diagnostics: separation between the two criteria **45 min** (test) vs **45 min** (run); governing point
  above the nine-point mean at governance **85 °C** (test) vs **91 °C** (run).
- The client's revised **129 min** is inadmissible as D (Validation Procedure §6: no reissued report,
  no calibration certificate, no supersession statement). If ever substantiated it would support the
  2-hour rung (≥ 120 min) — but only Red Butte (reissued report) and Ironwood / M. Kettering PE
  (AZ PE #45106) may act on it.
- Peer-review checklist: **item 6 closes**; items 2, 3, 4, 5, 7, 9 and 10 remain open.

## Acceptance protocol (run against what is on disk)

Re-runnable: `python3 _build/acceptance_check.py` (run from this folder). It

1. **Cost** — the task sets no cost cap and this deliverable designs no members, so no installed-cost
   computation applies; the check confirms the memo asserts no cost or fee figure and does not restate
   or alter the SOW §6 fixed fee (USD 84,500).
2. **Agreement** — re-runs `calc_engine.py`, regenerates the memo from its output, and verifies that all
   33 engine-produced figures (S, D, E, criterion, u_val, both limits, both crossings, the diagnostics and
   the rating rung values) appear in the memo exactly as the engine emits them; it also re-checks the
   register and crossing-record rows. The memo build itself refuses to finish if any of those tokens is
   missing from the saved file.
3. **Deliverables** — re-opens every file from disk, confirms the Word memo opens with all 17 sections,
   regenerates the PDF from the delivered `.docx` (15 pp.), and parses the register (20 rows, one per
   family, all with units), the crossing record and `results.json` (S − D = E closes).

Latest run: **ACCEPTANCE: ALL PASS**.
