Acceptance protocol run against the files on disk (script: `acceptance_check.py`, which deliberately does **not** import the engine — it re-derives everything from the source documents with independent code). **31 checks, 0 FAIL.**

**1) COST** — The task states no dollar cost cap; I mapped the control to the published schedule plus the plan-derived quantity, since the bonded amount *is* the governed cost:
- Section 2 carried subtotal foots to its 13 line items ($1,276,934.00) — verified from the source workbook.
- Every carried unit price is at or below the published 01/01/2026 schedule price; item 2.45 respects the "Actual, ≥ $18,000" floor at $28,000.
- No quantity exceeds the plans: pipes re-measured from C‑8 stationing give 870 / 687 / 1,334 LF (exactly as carried, rounded up), and the two additions are the bare plan-derived quantities (100 LF = 0.25 ft drop ÷ 0.25%; 227.78 SY = 136.67 LF × 15 ft ÷ 9). No padding, so nothing to lighten — the design quantities are the plan quantities.
- Independent cost build-up: Section 2 $1,298,022.96 and bond $5,378,000 — identical to the engine.

**2) AGREEMENT** — Engine re-run from deleted state (`calc_engine.py` → `results.json`, 18 internal checks), deliverables regenerated from that JSON only, then every sheet cross-checked cell-by-cell:
- Workbook Summary (10 figures), Section 2 Reconciliation (15 lines), Changes (2.03, 2.47), Flags (7) all match the engine exactly.
- Memo: bottom-line table, corrected Section 2 table (15 lines, sums to $1,298,022.96), change table, bond computation (re-derives its own $5,378,000), pipe narrative, all 7 flags and the 13-family register all match.
- Determinism: two consecutive regenerations produce byte-equal content dumps for both files; `results.json` is byte-identical.

**3) DELIVERABLES** — `Correspondence/Client/Memo_to_Callaway_2026-10-31.docx` exists at the exact requested path, opens as a valid .docx (7 rendered pages, no widow/split-number artifacts), is dated October 31, 2026, addressed to Garrett Nokes / Callaway Land Partners, from Max Braddock with signature block, and carries the corrected subtotal, the line-by-line change table with sheet references, and the revised bond. Supporting workbook `Cost Estimates/DSR_Ph3_Section2_Reconciliation.xlsx` has its 7 sheets and 0 formula cells (cached values only). No archive was requested in this task, so there was no package to unpack — paths and formats were verified directly.

Nothing was revised in the deliverables as a result of the protocol; the only fix was a variable-shadowing bug in the acceptance script itself.

**Deliverables:** `Correspondence/Client/Memo_to_Callaway_2026-10-31.docx` (memo), `Cost Estimates/DSR_Ph3_Section2_Reconciliation.xlsx` (support), `calc_engine.py` + `make_deliverables.py` + `calc/results.json` (reproducibility). **Key results: corrected Section 2 subtotal $1,298,022.96 (two additions: 100 LF 30″ RCP $13,800.00 off C‑9; 227.78 SY basin access ramp $7,288.96 off C‑6/C‑9); no unit-price changes; 7 items flagged with carried amounts left in; revised rounded bond $5,378,000 (+$21,000).**

ACCEPTANCE: ALL PASS