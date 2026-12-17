Everything is on disk in `output/` and the acceptance protocol has been run against it (log saved as `output/acceptance_report.txt`).

## Deliverables

| File | What it is |
|---|---|
| `DSR_Ph3_Memo_to_Callaway_2026-10-31.pdf` / `.docx` | The memo to Callaway for your signature, dated 10/31/2026 — 5 pages, 5 tables, signature block, "not to be transmitted until signed" |
| `DSR_Ph3_L4_Revision_Calc_Appendix_2026-10-31.xlsx` | 8 tabs: summary, tree compliance, irrigation scenarios, bond impact, schedule clock, landscape comment register, 43-family constraint register, source register. Values only, 0 formula cells |
| `calc_engine.py` → `results.json` | Single authoritative engine; every figure in the memo and workbook is regenerated from it |
| `constraint_register.py`, `check_register.py` | 43 families, one verified row each; the checker enumerates requirement statements per design-basis document and diffs them (exit 0) |
| `acceptance.py`, `verify_outputs.py` | The two protocols; 90 PASS, 0 FAIL |

## The answer to Garrett

**No — not on this revision.** We can commit to a package at the counter on 11/30/2026 conditional on two decisions; we cannot commit to 11/30 as a clerical L‑2/L‑4 redline, and we cannot attach 12/18 recordation to it.

- **L‑4:** 4,160 lf ÷ 20 = **208 required, 58 shown → 150 short** (+258.6%). Lands on L‑2/L‑1, not Sheet L‑4 (entry monument). Windmill frontage reads 2,560 lf on L‑2 vs 2,640 in the tabulation (212 trees); local-street exclusion contradicts L‑2 Section A; the 30% shade exhibit doesn't exist.
- **L‑2/L‑3 can't close on counsel's letter:** SNWA WRC‑2024‑07 §2 — carve-out is *lot-based, not project-based*; the lawn fails both functional tests, and the L‑1 note doesn't even cite §30.64.030(j).
- **Cost/bond:** 150 trees +$72,750; the sealed estimate's 18,400 sf "functional turf sod" ($39,560) is not bondable under Schedule §7(a). Bond $5,357,000 → **$5,432,000** or **$5,413,000**; irrigation 3.29 → **4.21 ac‑ft/yr**, or 2.31 if converted.
- **Governing date is 12/23/2026** (12/23/2024 + 2 yrs, Bk 175 Pg 60); a 11/30 resubmittal plus the County's 20-business-day second round lands **12/29/2026**. The title officer's "3/14/2028" is wrong.
- **Also blocking:** CCWRD confirmation expired 09/30/2026; M‑5 signatory; Condition 14 design review (TAB 11/18 deadline passed 10/28, HOA speaking regardless).

## Acceptance protocol

1. **COST — pass.** No cost cap exists in the brief or record (stated explicitly); the binding limits are COA condition 7 and Schedule §7(a). Rebuilt all **113 estimate lines / 213 schedule items**: 100 unit-priced lines match the published price **to the cent**, all eight section subtotals and the $4,856,565.75 construction subtotal reconcile exactly, dust control sits at the $1,200/acre floor, BMP = 1.5% of 1.01–1.14, and the rebuild rounds to the sealed **$5,357,000**. Scenario bonds recomputed independently match the engine to the dollar. No design lightening needed — the issue is bondability, not a cap.
2. **AGREEMENT — pass.** Engine re-run reproduces `results.json` byte-for-byte; regenerated workbook matches cell-for-cell (1,014 cells, 0 differ); regenerated memo matches line-for-line (154 blocks); all counts, volumes, business-day dates and bond totals recomputed from first principles; every figure in the memo traces to the engine or to a cited clause. *N/A:* member forces, reactions, line loads, chord forces, drifts — no `ple_engine.py` and no structural deliverable exist in this workspace; reported quantities are frontage lengths, tree counts, irrigation volumes, bond totals and dates.
3. **DELIVERABLES — pass.** Correct paths and format signatures (`%PDF`, `PK`×2, script, JSON), all three re-open with their parsers, PDF paginates at 5 pages, no stray artefacts. *N/A:* archive integrity — this task specifies files under `output/`, no archive requested or present.

ACCEPTANCE: ALL PASS