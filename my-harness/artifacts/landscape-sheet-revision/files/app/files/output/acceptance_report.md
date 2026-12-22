# Acceptance protocol - report

Run against the artefacts in `output/` on 2026-12-21.

**71/71 checks pass. Result: ALL PASS.**

| Part | Check | Result | Detail |
|---|---|---|---|
| 0 ENGINE | calc_engine.py re-runs without error | PASS |  |
| 0 ENGINE | engine output is deterministic (identical results.json) | PASS |  |
| 0 ENGINE | all engine internal checks pass | PASS | 64/64 |
| 0 ENGINE | workbooks regenerate from results.json | PASS |  |
| 0 ENGINE | memo regenerates from results.json | PASS |  |
| 0 ENGINE | memo PDF re-converted from the DOCX | PASS |  |
| 1 COST | no cost cap exists in the assignment or the record (verified by full-text search) | PASS | No cost cap, not-to-exceed or ceiling is stated in the assignment or in any project docume |
| 1 COST | every estimate line extension = qty x unit price | PASS | [] |
| 1 COST | all 8 sections recompute to their stated subtotals | PASS | 8/8 |
| 1 COST | sections 1-8 recompute to the sealed construction subtotal $4,856,565.75 | PASS | $4,856,565.75 |
| 1 COST | sealed bond basis regenerates ($5,357,000) | PASS | $5,357,000 |
| 1 COST | revised installed cost re-extended from the same schedule ($74,625 delta) | PASS | delta $74,625.00 -> $5,432,000 |
| 1 COST | revised bond basis equals the revised engineer's estimate (Condition 7) | PASS | $5,432,000 |
| 1 COST | design cannot be lightened below the code minimum (no reduction recommended) | PASS | The 208-tree count is a code minimum, not a design choice. Cutting trees to hit  |
| 1 COST | cost-reduction lever quantified (large-canopy tier: 140 trees, saving $32,980) | PASS | 140 trees |
| 1 COST | resubmittal-phase budget recomputes (B-02..B-09 $116,950, B-10 $11,695, total $128,645) | PASS | 116,950 + 11,695 = 128,645 |
| 2 AGREE | sheet 2: 4,160 lf total present | PASS |  |
| 2 AGREE | sheet 2: 208 required present | PASS |  |
| 2 AGREE | sheet 2: 58 shown present | PASS |  |
| 2 AGREE | sheet 2: 150 shortfall present | PASS |  |
| 2 AGREE | sheet 2: per-frontage required counts match engine (128/59/21) | PASS |  |
| 2 AGREE | sheet 3: revised total 4.2077 ac-ft present | PASS |  |
| 2 AGREE | sheet 3: delta 0.9207 present | PASS |  |
| 2 AGREE | sheet 3: 224 trees and 300,000 gal present | PASS |  |
| 2 AGREE | sheet 4b: sealed construction subtotal 4,856,565.75 recomputed in-sheet | PASS |  |
| 2 AGREE | sheet 4b: sealed total 5,357,000 and revised 5,432,000 both present | PASS |  |
| 2 AGREE | sheet 4b: budget subtotal/contingency/total present | PASS |  |
| 2 AGREE | sheet 5: statutory deadline = 2026-12-23 | PASS |  |
| 2 AGREE | sheet 5: 20-business-day completion from 11/30 = 2026-12-29 | PASS |  |
| 2 AGREE | sheet 5: last submittal to hold 12/18 = 2026-11-18 | PASS |  |
| 2 AGREE | sheet 5: last submittal to hold 12/23 = 2026-11-23 | PASS |  |
| 2 AGREE | sheet 6: one row per reconciled comment item | PASS |  |
| 2 AGREE | sheet 7: 31 register rows, one per enumerated family | PASS |  |
| 2 AGREE | sheet 7: register values match the engine register | PASS |  |
| 2 AGREE | sheet 8: 10 actions match the engine action list | PASS |  |
| 2 AGREE | sheet 9: all 64 engine checks recorded as PASS | PASS |  |
| 2 AGREE | matrix: L-4 response quotes the engine figures (208 / 58 / 150 / 4.21 / 0.92) | PASS |  |
| 2 AGREE | memo: frontage lf = '4,160' | PASS |  |
| 2 AGREE | memo: required trees = '208 trees' | PASS |  |
| 2 AGREE | memo: trees shown = '58' | PASS |  |
| 2 AGREE | memo: added trees = '+150' | PASS |  |
| 2 AGREE | memo: baseline demand = '3.28 ac-ft/yr' | PASS |  |
| 2 AGREE | memo: revised demand = '4.21 ac-ft/yr' | PASS |  |
| 2 AGREE | memo: demand delta = '+0.92' | PASS |  |
| 2 AGREE | memo: added gallons = '300,000' | PASS |  |
| 2 AGREE | memo: sealed bond basis = '$5,357,000' | PASS |  |
| 2 AGREE | memo: revised bond basis = '$5,432,000' | PASS |  |
| 2 AGREE | memo: cost delta = '$74,625' | PASS |  |
| 2 AGREE | memo: recomputed construction subtotal = '$4,856,565.75' | PASS |  |
| 2 AGREE | memo: budget subtotal = '$116,950' | PASS |  |
| 2 AGREE | memo: budget total = '$128,645' | PASS |  |
| 2 AGREE | memo: successive-map deadline = 'December 23, 2026' | PASS |  |
| 2 AGREE | memo: review completion from 11/30 = 'December 29, 2026' | PASS |  |
| 2 AGREE | memo: last submittal to hold 12/18 = 'November 18, 2026' | PASS |  |
| 2 AGREE | memo: last submittal to hold 12/23 = 'November 23, 2026' | PASS |  |
| 2 AGREE | memo: memo date = 'October 31, 2026' | PASS |  |
| 2 AGREE | memo: signatory = 'Jonathan R. Kessler, PE' | PASS |  |
| 2 AGREE | memo: no stale / unregenerable figures | PASS | [] |
| 2 AGREE | memo: every numeric token traces to the engine or to a cited document value | PASS | [] |
| 3 FILES | Memo_Callaway_L4_Tree_Revision_2026-10-31.docx present and opens as docx | PASS | 46,116 bytes |
| 3 FILES | Memo_Callaway_L4_Tree_Revision_2026-10-31.pdf present and opens as pdf | PASS | 220,591 bytes, 7 pages |
| 3 FILES | DSR_Ph3_L4_StreetTree_Revision_Workbook.xlsx present and opens as xlsx | PASS | 42,992 bytes, 11 sheets |
| 3 FILES | DSR_Ph3_Landscape_Comment_Response_Matrix.xlsx present and opens as xlsx | PASS | 8,162 bytes, 1 sheets |
| 3 FILES | basis_of_review.md present and opens as md | PASS | 18,038 bytes |
| 3 FILES | README.md present and opens as md | PASS | 4,150 bytes |
| 3 FILES | calc_engine.py present and opens as py | PASS | 80,998 bytes |
| 3 FILES | results.json present and opens as json | PASS | 62,045 bytes |
| 3 FILES | all deliverables live under output/ (no stray copies elsewhere) | PASS | /app/files/output |
| 3 FILES | workbooks contain zero formula cells (values only) | PASS |  |
| 3 FILES | memo PDF is a readable memo of 5-10 pages | PASS | 7 pages |
| 3 FILES | memo is dated 10/31/2026 and addressed to Callaway | PASS |  |

## Notes

**Part 1 - cost.** The assignment states no cost cap, and no project document states one (verified by full-text search of every PDF, workbook, memo and e-mail in the workspace; the only 'cap' in the record is the Q100 = 78 cfs hydrologic cap in the master drainage study, which has nothing to do with landscape cost). The nearest documented controls are used instead: Condition 7 (bond = full engineer's estimate) and the tracker's resubmittal-phase fee budget. The installed cost was recomputed line-by-line from the estimate schedule rather than trusting its subtotals: every extension equals qty x unit price, all eight sections tie, and the revised cost re-extends to $5,432,000. No design reduction was made: the 208-tree count is a code minimum under sec. 30.64.030(k), so a lighter design would fail the comment it is meant to close. The one lever that would reduce cost (large-canopy tier at 1 per 30 lf, 140 trees, -$32,980) is quantified in results.cost_controls.design_levers and is not recommended, because it changes the approved palette and re-opens the Planning question.

**Part 2 - agreement.** The engine was re-run (output deterministic), then both workbooks and the memo were regenerated from results.json before the sheet-by-sheet comparison, so no reported quantity can survive that the engine does not produce. Every numeric token in the memo was traced either to a value in results.json or to a document value cited in basis_of_review.md.

**Part 3 - deliverables.** No archive was requested; the task specifies `output/`. Each file was re-opened with a maintained parser (python-docx, pypdf, openpyxl) and the formats are confirmed.
