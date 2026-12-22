All three protocol checks are run from disk and pass. Final state:

## 1) COST — N/A (no cap exists for this scope)
The task specifies one deliverable, a materials acceptance record: no cost cap, no member/connection schedule, no installed-cost basis. The only cost content in the project record is Monthly Progress Report No. 14 budget lines (earned value, change-order log, contingency draw, testing cost) and the Item 056 repair quotation — neither sets a cap to compare an installed cost against, and there is no design to lighten or re-export. Verified by `run_acceptance.py` (keyword sweep of all 37 PDFs + 12 workbooks), reported as N/A rather than a fabricated pass.

## 2) AGREEMENT — PASS (regenerated, then audited)
`calc_engine.py → exports/item054_results.json → build_record.py → .docx` is the only path to the document. Fixed during this pass: measurement facts that had been typed into the builder (gauge s/n 34-047162, standard counts 2,478/738, count time, probe depth, test/issue dates and times, proof-roll and test-strip dates, memo number, pass counts, lift 1–5 report set, haul CY, FD-16 margin) were moved into the engine; the constraint register is now engine data. `verify_agreement.py` then reconciles **1,264 numeric tokens** in the .docx against 642 engine-derived formats, allowing only identifier patterns (dates, clause refs, ASTM/spec numbers, report/RFI/Item numbers, doc tags, letterhead) — zero unreconciled values.

## 3) DELIVERABLES — PASS
`/filesystem/Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx` — 25,315 bytes, valid OOXML (zip signature + `wordprocessingml.document.main+xml`, not a renamed PDF), opens in python-docx and LibreOffice (11 pages), all five template sections present, masthead intact, template guidance text removed, "DETERMINATION: REJECTED" stated, six tables, no block outside margins.

## Register checkpoint (scored per family)
Spec 31 20 00 has **17 Articles**; the register now carries **30 families, one row each**, covering Articles 1.2–3.8, with 1.1 (Summary) and 1.3 (Definitions) explicitly declared as imposing no independent limit, plus the geotechnical design-basis family (GIR Sec. 9.5, p.19). `verify_register.py` re-extracts the Article headings from the PDF, diffs coverage, and checks every row's value against the cited clause text or recomputes it as a shown derivation — 30/30 PASS, and the docx table is byte-identical to the engine rows.

## Determination unchanged
**REJECTED** — basis ASTM D1557 Method C (128.4 pcf / 9.2 %), limits **≥ 121.98 pcf** and **8.20–11.20 %** moisture; density passes at all four locations, moisture fails at **FD-14 (−3.1 pts)** and **FD-17 (−3.4 pts)**; SF-26-0708 used the withdrawn D698 (118.6 pcf / 12.1 %) denominator and never evaluated moisture; 10 release conditions in Table 5.1 gate any construction on the fill.

Gate command: `python3 /filesystem/run_acceptance.py` → exit 0.

ACCEPTANCE: ALL PASS