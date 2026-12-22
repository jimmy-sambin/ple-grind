Acceptance protocol executed as an on-disk script (`/filesystem/acceptance_check.py`); all three items were run against the deliverables that exist, not against intent.

## 1) COST — N/A (no cap exists to test, and none was invented)
No cost cap is stated in this task; the engine contains no member, quantity, connection or cost schedule (`item048_results.json` keys are loading / base_heave / toe / anchor / embedment / bending / deflection / drawdown_effects / permanent / as_built / constraint_register); and a full-text + workbook sweep of the whole Package A record returned **0 hits** for "cost cap", "not-to-exceed", "NTE" or "budget ceiling". The only commercial figures on file are programme-level (Owner contingency $118,500 of a $2,100,000 allowance; CO-19 Block B dewatering unpriced and in negotiation) and are not a cap on this item. There is therefore no installed cost to recompute and no basis on which to lighten members or remove connections. **No design change made, none warranted.**

## 2) AGREEMENT — PASS (11/11)
- **2a** Engine re-run from scratch after deleting the results file → byte-identical JSON.
- **2b/2h** Memo rebuilt from that output; the file on disk is **text-identical** to a fresh rebuild.
- **2c** 66 engineered quantities regenerated and matched in the memo — including the protocol's named categories mapped to this discipline: *line loads* 11,622.2 / 7,987.2 / 19,609.4 lb/ft; *reactions* anchor 8,802 lb/ft, base-heave uplift 405.6 psf; *member forces* MR 368,800 ft-lb/ft and Mmax 62.4 kip-ft/ft; *drift* 1.3 in vs H/200 1.44 in. *Chord forces* do not exist in this task (no diaphragm element).
- **2d** Toe and anchor tables compared **cell-for-cell**, plus every number in Annex B traced to an engine value (137.0, 2.43, 1,123.2, 0.58, 6.31, 11.0, 74.6, 38, 224 …).
- **2e** Annex A: 19 rows, 19 families, 0 missing / 0 extra / 0 duplicate, identical to the engine register.
- **2f** Item 048 register cell equals the regenerated, engine-derived response text exactly.
- **2g** Workbook formulas carry cached values: 57 / 47 / 16 / 10 and cover total 57.

Two initial FAILs were **defects in my checker, not the deliverables** (an ambiguous table selector matched the anchor table for the toe rows; two composite expectations were badly formed). I fixed the checker to select tables by full header signature and to compare element by element — i.e. the test got *stricter*, not looser — and re-ran.

## 3) DELIVERABLES — PASS
- `/filesystem/Thelbridge_Verification_Memo_Item048_BlockB.docx` — exact path, valid OOXML package (14 parts), re-opened with python-docx; 92 paragraphs, 8 tables, 12 rendered pages; all five template sections retained in order; addressee, signatory, dates and NOT VERIFIED determination present.
- Register workbook re-opened and valid; only the 5 intended cells changed.
- `calc_engine_item048.py`, `item048_results.json`, `build_memo.py`, `update_register_item048.py` retained as the reproducible chain.

## Result unchanged by the audit
Item 048 stands at **NOT VERIFIED** — sᵤ 1,400 psf is not in the record (GIR §6.3 gives 900–1,100 psf; toe FS **0.81** at the upper bound), the anchor bond zone falls in the clay not the sand and gravel, flexure demand rises to 137.0 kip-ft/ft, the relief-well depressurisation has no design or submittal, drawdown settlement is 2.43 in against a 1.0 in tolerance, and the mat and piles already built have no designed interface with a 24 ft pit beneath them. The 08/10/2026 start is not released; the register status remains **Open**.

ACCEPTANCE: ALL PASS