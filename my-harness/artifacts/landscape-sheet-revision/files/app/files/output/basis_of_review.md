# Basis of review — Desert Sage Ranch Phase 3, comment L-4 street tree revision

Prepared 10/31/2026 to support `Memo_Callaway_L4_Tree_Revision_2026-10-31.docx`.
Every quantity below is produced by `calc_engine.py` (checks in section 9) and read from
`results.json`. Nothing here is typed by hand into a deliverable.

---

## 1. What comment L-4 actually requires

**Finding.** Comment L-4 is arithmetically correct; the sheet set is 150 trees short.

| Source | Clause / page | What it establishes |
|---|---|---|
| `Correspondence/Agency/CC-PW_1stReview_Comments_10092026.pdf` | Landscape, comment L-4 | "one (1) tree per twenty (20) linear feet of street frontage … Based on 4,160 linear feet of frontage, 208 trees are required; 58 trees are shown" |
| `Reference/CC_Shade_Canopy_Guidance.pdf` (CP-PW-GM-2025-04) | sec. 2 | Binding standard is **sec. 30.64.030(k)**: large canopy 1/30 lf, medium 1/20 lf, small 1/10 lf; this palette is medium canopy → **1 per 20 lf**. Measurement along the property line abutting each street; each frontage summed; fractions rounded up; lf tabulation and required count shown on the cover sheet |
| `Design-Drafting/Landscape/DSR_Ph3_Landscape_L1-L4.pdf` | L-2 Streetscape Frontage Summary; L-1 plant schedule | 2,560 + 1,180 + 420 = 4,160 lf; 34 + 16 + 8 = 58 street trees (CHL 18 + PAR 22 + PBR 18) |
| `Design-Drafting/Landscape/DSR_Ph3_Turf_Planting_Tabulation.xlsx` | "Frontage & Trees" tab | Same 4,160 lf / 58 trees; local street frontage expressly outside the submittal (owner-planted at building permit) |
| Sheets L-1 / L-2 | L-1 General Note 7; L-2 Sections A, B, C notes | Trees already specified **at 20 ft on centre** on every frontage — the graphics were drawn at 52–75 ft average spacing |

Computation: ceil(2,560/20) = 128; ceil(1,180/20) = 59; ceil(420/20) = 21 → **208**.
Same as ceil(4,160/20) = 208 (per-frontage round-up gives the same total). Shortfall **150**.
Sensitivity: if the 1,180 lf collector figure is per side (2,360 lf), the requirement is 267 (+59).

## 2. What the 150 trees cost in water

**Finding.** Annual demand rises 3.28 → 4.21 ac-ft/yr (+0.92; +300,000 gal/yr).

| Source | Clause | Value used |
|---|---|---|
| `Reports-Studies/DSR_Irrigation_Demand_Worksheet.xlsx` | Tab 1 rows 1–3 | spray turf 5.5 ft/yr; drip planting 1.0 ft/yr; 2,000 gal/tree/yr |
| same | Tabs 2–4 | 18,400 sf turf; 22,200 sf drip; 74 trees (58 street + 6 entry + 10 park) |
| `Reports-Studies/DSR_Ph3_Water_Budget.xlsx` | Hydrozones / Totals | 2.32 + 0.51 + 0.45 = 3.28 ac-ft/yr (sum of rounded components); exact 3.287 |
| `Reference/CC_Shade_Canopy_Guidance.pdf` | sec. 5 item 4 | Irrigation demand to use the SNWA delivery-method rates, spray and drip separately, per-tree allowances added |

Revised: trees 224 → 448,000 gal = 1.3749 ac-ft; total **4.2077 → 4.21 ac-ft/yr**.
Scenario, 18,400 sf lawn converted and drip-irrigated at 1.0 ft/yr: **2.31 ac-ft/yr**.

## 3. What the 150 trees cost in money and bond

**Finding.** Bond basis moves $5,357,000 → **$5,432,000** and the estimate must be re-sealed.

| Source | Clause | Value |
|---|---|---|
| `Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx` | Sec. 6A item 7.09 | 64 EA 24-in box tree @ $485 (58 street + 6 entry) |
| same | item 7.42 | 750 EA emitter assembly @ $12.50 (one per tree and per 5-gal+ shrub, Detail 4/L-1) |
| `Cost Estimates/CC_Unit_Cost_Schedule.pdf` | sec. 11; sec. 12.02 | Sec. 9 allowances ($500,000 agreed lump sums) applied to itemised cost; bonded total rounded up to next $1,000 |
| `Correspondence/Agency/TM-22-500041_Conditions_of_Approval_03142022.pdf` | Condition 7 | Bond = full amount of the engineer's estimate of probable cost |

Item 7.09: 64 → 214 EA, +$72,750. Item 7.42: 750 → 900 EA, +$1,875. Total +$75,000 (floor case
without the emitter line: +$73,000 → $5,430,000). Construction subtotal $4,856,565.75 →
$4,931,190.75; + $500,000 allowances = $5,431,190.75 → rounded up = **$5,432,000**.

Turf conversion order of magnitude (not bond basis): 18,400 sf × $2.85/sf = $52,440, less $39,560
of sod (item 7.16) if inside the bonded scope — rate from `Correspondence/Client/DSR_HOA_park_landscape_letter.pdf`
(10/17/2026, contractor quotes cited by Sagebrook).

## 4. Documentation the guidance memo requires that is not on the sheet set or the tracker

| Requirement | Source | Status |
|---|---|---|
| Shade Coverage Exhibit, 30% of streetscape area at 15-year canopy, with tabulation | CP-PW-GM-2025-04 sec. 3 and sec. 6 | **Not prepared**; SNWA Regional Plant List canopy tables not in the project record |
| Red-line comparison of the proposed palette against the 2022 approved palette | Pre-App notes 06/22/2026 sec. 3.3, action item 3; requested by O. Marchetti | **Not prepared**, not on the tracker |
| Turf classification with area, category and configuration per hydrozone | CC-PW comment L-2 | Not prepared; blocked on the client decision |
| Revised compliance note citing the applicable standard | CC-PW comment L-3; tracker outstanding item 4 | Not drafted |
| Revised irrigation worksheet and water budget | Comment L-4; CoA Condition 28 | Not issued for the revised count |

## 5. Why the turf comments cannot be closed on counsel's opinion

**Finding.** The 18,400 sf at Parcel A is nonfunctional turf on a 12/31/2026 conversion clock.

| Source | Clause | What it says |
|---|---|---|
| `Reference/FunctionalTurf_Compliance_Bulletin.pdf` (WRC-2024-07) | sec. 2 | Carve-out is **lot-based, not project-based**; HOA-owned or managed common-area parcels, "including but not limited to park parcels", remain subject; "the presence of a single-family residential zoning designation on the underlying parcel does not confer the carve-out" |
| same | sec. 3.1 | Playground turf requires a designated play area with **installed and operable** slides, swings and climbing structures; "a designated play area lacking installed playground amenities does not qualify … regardless of the sign or plan label attached" |
| same | sec. 3.2 | Athletic turf requires 1,500 sf **and** a 30 ft minimum dimension plus documented organised athletic use |
| same | sec. 1, sec. 5 | Conversion deadline 12/31/2026; continuing violation thereafter, with enforcement |
| `Correspondence/Client/Callaway_counsel_turf_exemption.eml` | 10/20/2026 | Argues project-wide single-family exemption applies, including to the park parcel |
| `Design-Drafting/Landscape/DSR_Ph3_Turf_Planting_Tabulation.xlsx` | "Common Area Areas" turf row | "Phase 3 turf located within a designated play area with playground amenities: **0 sf**" |
| `Correspondence/DSR_Ph3_internal_design_coordination.eml` | 07/28/2026 | Playground amenities (slides, swings, climbing structures) value-engineered out |
| `Design-Drafting/Landscape/DSR_Ph3_Landscape_L1-L4.pdf` | L-3 Park Program / notes | "passive-use lawn", "open lawn use, resident gathering and walking" |
| `Design-Drafting/Landscape/DSR_Ph1-2_Landscape_APPROVED_2022.pdf` | L-1 compliance note; L-3 | Phase 1/2's 4,200 sf was approved as functional **because** it sat inside a delineated play area with amenities (approved 03/14/2022) |
| `Correspondence/Client/DSR_HOA_park_landscape_letter.pdf` | 10/17/2026 | HOA asks whether the Phase 3 park will carry the same playground amenities; homeowners organising for the 11/18/2026 TAB public comment |

Consequence: filing an exemption response either invites a repeat comment into the second-round
matrix (`CC-PW_1stReview_Comments_10092026.pdf`, Resubmittal Instructions: "Comments carried
forward … will be repeated in the second-round comment matrix") or leaves the 18,400 sf noncompliant
13 days after the 12/18/2026 recordation target.

## 6. The three dates

| Date | Basis | Source |
|---|---|---|
| 11/30/2026 | Callaway's outside resubmittal date | `Nokes_redline_and_resubmit.eml` 10/22/2026; tracker Milestones |
| 12/18/2026 | Target recordation of FM-26-100290 | same |
| **12/23/2026** | **Statutory presentation deadline for the successive final map** | NRS 278.360 as quoted verbatim in `TM-22-500041_Conditions_of_Approval_03142022.pdf` ("each successive final map … within two (2) years after the date on which the immediately preceding final map is recorded") applied to the Phases 1 & 2 map recorded **12/23/2024** (`DSR_Ph1-2_FinalMap_recorded_12232024.pdf`); confirmed in the Planning response of 12/30/2024 secs. 2–4 (`DSR_ExtensionOfTime_request_and_response.pdf`) |
| 12/31/2026 | SNWA conversion deadline | WRC-2024-07 sec. 1 |

Correction to the record: the title officer's 10/26/2026 e-mail (`Title_officer_map_runway.eml`) reads the
clock as 03/14/2028 by adding a two-year extension to the four-year first-map period. The four-year period
was satisfied by the 12/23/2024 recording; the two-year successive-map period runs from that recording.
The 12/30/2024 Planning response also confirms an extension application filed **before** expiry is not
properly before the County (the 10/28/2024 application was dismissed on that ground).

Schedule arithmetic (business days exclude 11/11, 11/26, 11/27, 12/25, 1/1):

- 11/30/2026 + 20 business days = **12/29/2026** (18 business days to 12/23; the review cannot close first).
- Last complete resubmittal for a 20-business-day review finishing by **12/18/2026 = 11/18/2026**.
- Last complete resubmittal for a review finishing by **12/23/2026 = 11/23/2026**.
- 20-business-day period: `CC-PW_1stReview_Comments_10092026.pdf`, Resubmittal Instructions.

## 7. The Condition 14 process question

| Source | Clause | Effect |
|---|---|---|
| `TM-22-500041_Conditions_of_Approval_03142022.pdf` | Condition 14 | Significant change to approved plans, "including but not limited to landscape and streetscape treatments in common areas", requires design review as a public hearing before TAB and the Planning Commission before staff-level action |
| `CC-PW_1stReview_Comments_10092026.pdf` | Advisory A-3 | Reminder to review conditions before resubmitting landscape revisions; coordinate with Comprehensive Planning |
| `Meeting Notes/DSR_Ph3_PreApp_Meeting_Notes.docx` | sec. 3.3 | Ms. Marchetti: threshold is fact-specific; provide a red-line comparison of the proposed palette against the 2022 approved palette; no commitment that design review is or is not triggered |
| `Meeting Notes/EnterpriseTAB_Calendar_Agenda.pdf` | Section 1, Section 3 | 21-day application cutoff: TAB 11/18/2026 cutoff 10/28/2026 (passed); TAB 12/16/2026 cutoff 11/25/2026 |

## 8. Tracker reconciliation (landscape family)

| Tracker row | What the tracker says | What the record says |
|---|---|---|
| Item 9 (L-1) | In progress, due 11/22, seal at resubmittal | Agrees with the letter |
| Item 10 (L-2) | "Pending client", due 11/22; paraphrase adds "per Title 30 sec. 30.64.030(j)" and "Conversion plan required … against 12/31/2026" | Neither element is in the letter; L-2 asks for the classification analysis and tabulation under the *applicable* standard (the tree standard is sec. 30.64.030(k), the turf restrictions sec. 30.64.030(j)) |
| Item 11 (L-3) | "Pending client", due 11/22; note revision due 11/13 (outstanding item 4) | Two dates for one deliverable |
| Item 12 (L-4) | "Open", due 11/22; 4,160 lf / 208 / 58 | Agrees with the letter; B-04 scope omits the shade exhibit and palette comparison |
| Item 13 (L-5), 14 (L-6) | In progress, due 11/22 | Agree with the letter |
| Milestones | 12/18 recordation "contingent on second-round approval"; NRS 278.360 row reads "CONFIRM WITH PLANNING" | Must be filled with 12/23/2026 and confirmed on letterhead (outstanding item 1, due 11/06) |
| Outstanding 3 | Client direction on Parcel A, due 11/07 | Consistent with our recommended gate |
| Outstanding 9 | TAB decision due 11/10 | Moot for 11/18: the 21-day cutoff closed 10/28; earliest hearing is 12/16 |
| Budget B-01 | Bond basis $5,357,000 | Superseded: $5,432,000 after the L-4 revision |
| Budget B-04 | $14,300 landscape resubmittal | Scope excludes the shade coverage exhibit and the palette comparison; fee amendment to be confirmed with Ocotillo |

Delivery-date inconsistency across the record: revised sheets 11/04/2026 (10/30 weekly meeting action
item), 11/13/2026 (PM e-mail 10/09/2026), 11/22/2026 (tracker). The memo works to **11/13** as the
sheet date, which preserves a QC week.

## 9. Checks executed by `calc_engine.py`

56 assertions, all passing: frontage sums and round-ups, the 58-tree schedule subtotal, the 208/150
requirement, baseline demand reconciliation to the 3.28 ac-ft worksheet figure, tree-count arithmetic,
estimate line-item quantities and unit prices, the Sec. 6 / construction / grand-total roll-up and
$1,000 rounding, date arithmetic (successive-map deadline, 20-business-day review, TAB cutoffs), and
the constraint register (one row per enumerated family, no duplicates, ≤3 clauses and ≤8 numbers per
row, dates and document identifiers excluded from the number count).

## 10. Constraint register — families and the single row that covers each

Enumerated from the design-basis documents in `calc_engine.FAMILY_ENUMERATION` and diffed on every
run (31 families, 31 rows, missing = 0, extra = 0, duplicates = 0). Full row text is on sheet
**7 Constraint Register**; the coverage table is sheet **7b Family Coverage**.

| # | Family (document) | Value carried |
|---|---|---|
| 1 | Street frontage tree standard (30.64.030(k) via GM sec 2; L-1 Note 7; comment L-4) | 20 lf/tree → 208 |
| 2 | Turf placement restriction and 10 ft setback (30.64.030(j); CoA 26) | 10 ft |
| 3 | Understory and shrub massing standard (30.64.040 via GM sec 2) | not stated in the record |
| 4 | Alternative Standards mechanism (30.64.050 via GM sec 4) | discretionary route |
| 5 | Sight visibility zone planting (CoA 6 sec. 30.52.025; L-4 Note 4) | 24 in max height |
| 6 | Shade coverage performance target and exhibit (GM sec 3, 6) | 30 % at 15-yr canopy |
| 7 | Functional turf confirmation in HOA common areas (GM sec 5 item 2) | 0 sf confirmed functional |
| 8 | Submittal documentation content (GM sec 6) | 6 required items (4 absent) |
| 9 | Nonfunctional turf prohibition — applicability (WRC-2024-07 sec 2) | 18,400 sf subject |
| 10 | Functional turf qualifying test (WRC-2024-07 sec 3.1, 3.2) | 0 sf qualifying |
| 11 | Nonfunctional turf conversion deadline (WRC-2024-07 sec 1, 5) | 12/31/2026 |
| 12 | Waiver / alternative compliance route (WRC-2024-07 sec 4) | 3 required elements |
| 13 | Irrigation demand application rates (IDW Tab 1) | 4.21 ac-ft/yr revised |
| 14 | Landscape water budget parameters (Water Budget workbook) | 3.28 ac-ft/yr reported |
| 15 | Irrigation demand worksheet requirement (CoA 28) | 4.21 ac-ft/yr |
| 16 | LA seal and Title 30 compliance at submittal (CoA 25; comment L-1) | 4 sheets |
| 17 | Streetscape palette — Regional Plant List (CoA 26; GM sec 2) | list source |
| 18 | Significant change / design review trigger (CoA 14; A-3; Pre-App 3.3) | 21-day TAB cutoff |
| 19 | Street tree minimum installation size (L-1 Note 8, Detail 1) | 24 in box / 1.5 in caliper |
| 20 | Root barrier at street trees (L-1 Detail 6; L-2 note 4) | 24 in × 10 ft |
| 21 | Planting pit excavation and backfill (L-1 Note 9, Detail 1) | 2× / 1.5× / 1:3 |
| 22 | Decomposed granite mulch (L-1 Note 10, Detail 5) | 3 in |
| 23 | Irrigation controls and station separation (L-1 Notes 5, 6) | rain + freeze lockout |
| 24 | Planting within dedicated easements (L-1 Note 12; L-2 note 5) | 0 without permission |
| 25 | CC&R common-area maintenance obligation (CoA 18; L-1 Note 11) | recorded with map |
| 26 | Utility confirmations current at recordation (CoA 21–22; U-2) | 1 yr CCWRD / 2 yr LVVWD |
| 27 | Preliminary title report currency (comment M-4) | 6 months |
| 28 | Resubmittal package composition (CC-PW letter) | 4 components |
| 29 | County second-round review period (CC-PW letter) | 20 business days |
| 30 | Statutory presentation deadline (NRS 278.360) | 12/23/2026 |
| 31 | Performance security basis (CoA 7; UCS 11, 12.02) | $5,432,000 |

## 11. Cost control (acceptance protocol, part 1)

No cost cap, not-to-exceed or ceiling is stated in the assignment or in any project document; a full-text
search of every PDF, workbook, memo and e-mail in the workspace returns one "cap", the Q100 = 78 cfs
hydrologic cap in the master drainage study, which is unrelated. The documented cost controls are therefore
used instead: Condition 7 (bond = full engineer's estimate) and the tracker's resubmittal-phase fee budget.

The installed cost was recomputed from the estimate schedule rather than from its subtotals: every line
extension equals qty x unit price, all eight sections tie to their stated subtotals, sections 1-8 recompute to
**$4,856,565.75**, Sec. 9 allowances to $500,000, and the rounded bond basis to **$5,357,000**. The L-4
revision adds **$74,625** (item 7.09 +$72,750, item 7.42 +$1,875) for a revised installed cost of
**$5,432,000**.

No design reduction is made, because the 208-tree count is a code minimum under sec. 30.64.030(k) — a lighter
design would fail the comment it exists to close. The one lever that moves the number is quantified for the
client rather than adopted:

| Lever | Basis | Effect |
|---|---|---|
| Large-canopy tier | sec. 30.64.030(k): 1 tree per 30 lf | **140 trees** instead of 208; tree cost −**$32,980**; demand 3.79 ac-ft/yr |
| Alternative Standards | sec. 30.64.050 (GM sec. 4) | frontage-specific relief; written proposal, discretionary approval, adds process |
| Reduce the tree count | — | **not available**: fails sec. 30.64.030(k) and repeats comment L-4 |

Resubmittal-phase fee budget, recomputed from tracker Tab 3 (both cells are blank in the tracker):
B-02 **$58,400**, B-03 $18,700, B-04 $14,300, B-05 $6,500,
B-06 $4,200, B-07 $650, B-08 $12,000, B-09 $2,200
→ subtotal **$116,950**; B-10 at 10% = **$11,695**; total
**$128,645**. The B-04 landscape line does not carry the shade coverage exhibit or the palette
comparison and needs a small amendment.
