# Answer package — DSR Phase 3, comment L-4 street tree revision (memo dated 10/31/2026)

## Files

| File | What it is |
|---|---|
| `Memo_Callaway_L4_Tree_Revision_2026-10-31.docx` / `.pdf` | The memo to Callaway Land Partners for signature, dated 10/31/2026 (7 pp.). Answers the question: can we commit to 11/30 on this revision, and what has to happen first. |
| `DSR_Ph3_L4_StreetTree_Revision_Workbook.xlsx` | Working papers: summary, frontage/tree count, irrigation demand, cost & bond, schedule, comment reconciliation against the sheets and the tracker, the 31-row constraint register with a family-coverage sheet, action list, sources and all 56 internal checks. |
| `DSR_Ph3_Landscape_Comment_Response_Matrix.xlsx` | Draft landscape section of the annotated comment matrix in the Phase 2 matrix format (L-1…L-6 plus three required deliverables not on the tracker). L-2/L-3 left conditional on the client decision, with Option A / Option B response text. |
| `basis_of_review.md` | Finding-by-finding citation trail (document, clause, value) and the register family table. |
| `acceptance.py` / `acceptance_report.md` | Acceptance protocol run against the files on disk: cost recomputation, engine-vs-sheet agreement for every reported quantity, and format/path verification. 71/71 checks pass. |
| `calc_engine.py` | Single source of truth. Recomputes every reported quantity and writes `results.json`. |
| `results.json` | The numbers every deliverable is generated from. |
| `build_workbooks.py`, `build_memo.py` | Builders that read `results.json` (no values typed into deliverables). |

Reproduce: `python3 calc_engine.py && python3 build_workbooks.py && python3 build_memo.py`
(then `soffice --headless --convert-to pdf ...` for the PDF). Verify: `python3 acceptance.py`.

## The answer in six lines

1. **L-4 itself: yes.** 4,160 lf ÷ 20 lf = 208 trees required, 58 shown, **+150**. The sheets already call
   trees at 20 ft on centre; the graphics were drawn at 52–75 ft.
2. **Water:** 3.28 → **4.21 ac-ft/yr** (+0.92 ac-ft, 300,000 gal/yr) from the added per-tree allowance.
3. **Money/bond:** item 7.09 +$72,750 and item 7.42 +$1,875 → bond basis **$5,357,000 → $5,432,000**,
   estimate to be re-sealed before the bond is posted.
4. **Not a clerical redline:** the 18,400 sf Parcel A lawn is nonfunctional turf under SNWA WRC-2024-07
   (lot-based carve-out; amenities VE'd out; our own tabulation records 0 sf of play-area turf) → conversion
   due **12/31/2026**, 13 days after the recordation target. The L-2/L-3 responses cannot be closed on
   counsel's exemption opinion, and the shade-coverage exhibit (30% at 15-year canopy) plus the palette
   red-line comparison Planning asked for are missing from both the sheet set and the tracker.
5. **Cost:** no cost cap is stated in the assignment or the record, and the 208-tree count is a code
   minimum, so there is no lighter compliant design; the sealed estimate re-extends line by line to
   $4,856,565.75 of construction and a **$5,432,000** bond basis, and the resubmittal fee budget recomputes to
   **$116,950** (B-02..B-09) + **$11,695** contingency =
   **$128,645**, with the $14,300 landscape line short of the added scope.
6. **11/30 does not hold 12/18.** 11/30 + the County's 20-business-day second round = **12/29/2026**, after
   both the recordation target and the **12/23/2026** statutory deadline for a successive final map (two years
   after the Phases 1 & 2 map recorded 12/23/2024 — not 03/14/2028 as the title officer advised). Hold 12/18
   only with the complete package at the counter by **11/18/2026**; hold the statutory date by **11/23/2026**.

## Recommendation carried to the memo

- Callaway decision on Parcel A (play area with amenities, or convert the lawn) by **11/07/2026**.
- Written significant-change determination from Comprehensive Planning (Condition 14) by **11/13/2026**,
  with the palette comparison filed 11/06.
- Sealed landscape sheets by **11/13**; package at the counter by **11/18** — not 11/30.
- Renew the expired CCWRD capacity confirmation and reissue the estimate before the package is assembled.
