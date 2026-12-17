All three protocol items were run against what is on disk, and each is now clean.

## 1. COST — recomputed, no cap breached, no design change needed

No cost cap is stated in the task or anywhere in the project record, so the test was run against the two controls that do exist: the sealed bond-basis estimate of **$5,357,000** (10/10/2026) and its **$150,000** contingency allowance. The revision is now priced line-for-line off the Clark County Uniform Unit Cost Schedule (eff. 01/01/2026) inside `calc_engine.py` — five lines, quantities taken from the §5 geometry:

| Line | Qty | Item | Extended |
|---|---|---|---|
| Weir crest extension (ACB), 32 ft × 6 ft | 21.3333 SY | 2.43 | $2,730.67 |
| Stilling-basin apron protection increase | 27.3057 SY | 2.43 | $3,495.13 |
| Stilling-basin excavation | 30.4094 CY | 2.44 | $296.49 |
| End sill + 2 rows of baffle blocks | 2.4074 CY | 2.39 | $2,768.52 |
| Crest training walls at each end | 2.0000 EA | 2.40 | $10,800.00 |
| **Total added construction cost** | | | **$20,090.81** |

= **13.3939 %** of the estimate contingency, **1.5734 %** of the $1,276,934 Storm Drain and Detention section, **0.3750 %** of the bond basis. The bonded amount does not change and **$129,909.19** of contingency remains. The previous hand-typed "$2,300 placeholders" line — which also used ungrouted 12 in rock contrary to my own §5.3 recommendation — is gone; §7.1 and Table 12 are now engine-generated. The weir is already at its minimum compliant length (50.3134 ft required → 52 ft adopted), so there is nothing to lighten.

## 2. AGREEMENT — every printed number regenerated from the engine

`calc_engine.py` re-run → `results.json` → `build_memo.py`. Two independent tests:
- `verify.py`: recomputes weir capacity (35.139721 cfs), required length (50.313433 ft), freeboard, specific energy, apron entry depth (satisfies the energy equation to 1e-9), gutter spread (38.703508 ft); confirms 18 unique register families, one complete row each; **ALL CHECKS PASS**.
- `audit_numbers.py` (new): scans every number in the memo. **Tier 1 (3+ decimals or currency): 0 unmatched. Tier 2 (number with an engineering unit): 0 unmatched.** Eleven values that were previously computed inside the memo template (the 1.44 in offset error, the 60.25/103.35/113.33/39.75 % ratios, the $129,909.19 headroom, the 6.91 ft interval, the record constants 2,850.75 / 2,830.67 / 2.04 / 42.05 / 2.05 / 2.42 / 66.5 / 8.1 / 65 / 0.50 / 15) were moved into the engine as cited `rec()` entries.

## 3. DELIVERABLES — path, format and integrity confirmed

`deliverable_check.py`: exact case-sensitive path `/filesystem/Memo_to_Callaway_Spillway_2026-10-31.docx` (134,996 bytes); valid OOXML ZIP with `[Content_Types].xml`, `word/document.xml`, `word/styles.xml`, `_rels/.rels`, two media parts, no corrupt members; opens in python-docx and renders headless to a 17-page PDF with no repair prompt; 16 tables, 2 figures, all 12 required sections, 7 committed dispositions; all eight supporting files present. **RESULT: PASS.**

Memo now reads: §1 four dispositions, §2–§6 as before, §7 actions with the new §7.1 cost-and-cap test, §8 limitations, Appendices A–D (Appendix D records the three protocol tests).

ACCEPTANCE: ALL PASS