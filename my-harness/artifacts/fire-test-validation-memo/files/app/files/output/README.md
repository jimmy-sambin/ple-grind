# CFDME-2025-041 — Section 7 validation memo (10/10/2025)

Contents of `output/` and what each file is.

| File | What it is |
|---|---|
| `CFDME-2025-041_validation_memo_E119_20251010.docx` | **The deliverable.** Word memo from Gordon Selby, PE (analyst of record) to Marguerite Falk, PE (reviewing engineer), dated 10/10/2025. Answers the validation question, gives the Section 7 rollup, the assembly-identity check, the disposition on the client's amended burn figure, the two diagnostic comparisons and where the rework belongs, the E119-versus-wildfire scope, the rating consequence and stamp language, the peer-review checklist disposition, and a sendable paragraph for the client. |
| `calc_engine.py` | Single source of truth. Reads the run of record (`Validation/E119_companion_sim_results.csv`) and the cited criteria, computes every reported quantity, writes `validation_results.json`, `E119_crossing_analysis.csv` and `constraint_register.csv`. Re-running it reproduces the memo. |
| `validation_results.json` | Every computed value with its unit basis and citation, plus the diagnostics. |
| `E119_crossing_analysis.csv` | Crossings of both ASTM E119 criteria in the run: bracketing samples, interpolated crossing, nearest-minute value, and the sample that would have tripped the limit (for audit only). |
| `constraint_register.csv` | Constraint register: one row per constraint family defined by the design-basis documents, with governing clause, the value the clause states, the project application, the evidence and a machine key used by the checker. |
| `enumerate_families.py` | Enumerates the numbered-section families of every design-basis document and diffs them against the register; exits non-zero on any gap. |
| `families_check.txt` | Output of the checker: 32 register rows, 41 substantive sections covered, 8 administrative sections needing no row, **0 gaps**. |
| `build_memo.py` | Builds the DOCX from `validation_results.json` and `constraint_register.csv`. No value is typed into the memo by hand. |
| `acceptance_protocol.py` | Runs the three-item acceptance protocol end to end and prints PASS/FAIL per item. Exit 0 = all pass. |
| `check_cost.py` | Item 1 (COST): establishes mechanically that no installed-cost cap, design schedule, member/connection count or take-off exists in this engagement, so the cost step is **NOT APPLICABLE** rather than unperformed; also confirms no source document was modified. |
| `check_agreement.py` | Item 2 (AGREEMENT): strips citations and identifiers from the memo, then requires every remaining numeric token to be regenerable from the engine's JSON output. |
| `check_deliverables.py` | Item 3 (DELIVERABLES): re-opens the Word file (OOXML package, Word parser, LibreOffice render), checks every required section is present, parses each supporting artefact, and confirms nothing was written outside `output/`. |
| `verify_deliverables.py` | Self-check: asserts the memo reproduces the computed values, the rollup is in the S, D, E, u_val order the procedure requires, the crossings bracket the 160.0 °C / 202.0 °C thresholds, the register holds one row per family, and no placeholder survives. Exits non-zero on any failure; currently 42/42 PASS. |

## Headline result

- S = 131 min (single-point criterion crossed at 130.94 min, reported to the nearest minute)
- D = 118 min (certified, RBFMT-25-0918 §5.3; the client's 129 min is inadmissible under VAL-002 §6)
- E = S − D = **+13 min**; criterion 0.10 × D = **11.8 min**; u_val = **±9 min**
- |E| exceeds both → **not validated**; resolved model error. Largest S that would have cleared the criterion: **129.8 min**.

## Reproduce

```bash
cd output
python3 calc_engine.py        # writes the results JSON + CSVs
python3 build_memo.py         # writes the DOCX from the results JSON
python3 enumerate_families.py > families_check.txt   # register coverage check (exit 0 = no gaps)
python3 verify_deliverables.py                       # deliverable self-check (exit 0 = all pass)
python3 acceptance_protocol.py                        # all three acceptance items (exit 0 = all pass)
```

## Acceptance protocol result

| Item | Result |
|---|---|
| 1 COST | **NOT APPLICABLE, evidenced.** No installed-cost cap exists for this project (the only not-to-exceed on the server is a labour-hour cap on a Copperline work order for another project); the deliverable is a validation memo with no member schedule, connection count or take-off, and reports no cost; no source document was modified. |
| 2 AGREEMENT | **PASS.** The engine is deterministic (byte-identical results on re-run); the memo is regenerated from its output; 502 of 502 numeric tokens in the memo regenerate from the engine; every register clause value is traced to a computed or documented constant by an assertion inside `calc_engine.py`. |
| 3 DELIVERABLES | **PASS.** Word memo at `output/CFDME-2025-041_validation_memo_E119_20251010.docx` (valid OOXML, re-opens in a Word parser, renders to 19 pages), all supporting artefacts parse, nothing outside `output/`. |
