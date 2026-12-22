**Acceptance protocol run against what is on disk — all three items pass.**

## 1) COST — recomputed from the published schedule, line by line *(adapted: this task prescribes no hard cost cap; the stated objective is minimisation against a certified relaxation bound, so I verified the plan sits at its feasible floor and that no line is understated)*

| line | BP‑2 recomputed | BP‑3 recomputed |
|---|---|---|
| bundles (4,800 × 3) | 14,400 | 14,400 |
| sheets (1,150 × N) + incorporation (26 × in²) | 26,619.40 (19 sheets, 183.44 in²) | 31,678.63 (23 sheets, 201.10 in²) |
| added sheets (6,400 × 2) | 12,800 | 12,800 |
| revision marks (240 × 17) | 4,080 | 0 |
| overflow (Option 2: 880 × 3 full‑and‑3+‑block sheets = 2,640 vs Option 1 520 × 7 = 3,640) | 2,640 | 0 |
| non‑concurrence (2,400 × 1) | 2,400 | 0 |
| delay (0 days to 2026‑09‑28 / 2026‑10‑10) | 0 | 0 |
| **total = sum of the seven lines** | **62,939.39** | **58,878.60** |

Floor checks that passed: bundles are at the volume floor (143.2 MB → 3 and 127.4 MB → 3, i.e. ceil(MB/50)); every bundle ≤ 50 MB (max 49.90 / 49.80); a discipline is split only where it alone exceeds the cap; overflow is the cheaper of the two options; and every *discretionary* disposition is independently at its marginal minimum — each incorporated clarification costs $166–$338 marginal against a $2,400 non‑concurrence, while the one non‑concurrence (EOR‑2‑011) would have swept C‑101, C‑102, C‑301 and C‑501 for $5,737. No extension charge accrues on either package.

## 2) AGREEMENT — engine re‑run, every schedule regenerated

`calc_engine.py` was re‑run from scratch into a clean `out/`; all seven artifacts regenerated **byte‑identically** (the xlsx differs only in zip metadata). Independent re‑derivation from primary sources (the sheet PDFs, the index exports, the review XML) confirms: production days 15 = ⌈N/4⌉ + 3×bundles + non‑concurrences for both; delay 0 from finish 2026‑09‑15; the issue set derived from the disposition register equals the `issue_plan`, `revision_log` and `sheet_index IN_THIS_ISSUE=YES` sets exactly (19 and 23 sheets); index order is monotone in discipline→type→sequence and `INDEX_ORDER` is contiguous; `BUNDLE_SEQ` is contiguous; disposition covers every review comment exactly once; the design‑basis void list equals the register's VOID rows; and the title‑block defects were **re‑derived from the title blocks** and matched (BP‑2: S‑301 CHK=DRW, E‑501 seal; BP‑3: A‑501 CHK=DES, M‑101 seal, T‑101 CHK=DRW).

## 3) DELIVERABLES — archive reopened

Exactly the seven required top‑level files, 25.9 KB, 56.4 KB uncompressed; each CSV header equals its shipped schema (`14/7/7/7` columns, 34/56/42/42 rows); `constraint_register.xlsx` headers equal the template, 59 rows, no formula cells; `design_basis.md` holds exactly one fenced JSON block with all required keys for both packages; `continuation_sheet.md` names Document 00 01 15 and carries the BP‑3 no‑change statement. Archive contents are SHA‑256 identical to the regenerated files on disk.

Two earlier FAILs in the first acceptance run were defects in my **checker** (a tuple-key lookup on `(package, sheet)` and a local variable shadowing the `chk()` function); both were fixed and the protocol re‑run — the deliverables never changed. Final tally: **201 checks passed, 0 failed.**

ACCEPTANCE: ALL PASS