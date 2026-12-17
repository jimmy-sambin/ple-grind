#!/usr/bin/env python3
"""
constraint_register.py — one row per constraint family defined by the
design-basis documents, with the governing clause cited and a value only where
that clause states one (no derived numbers, no invented values).

Consumed by calc_engine.py (-> results.json -> appendix tab 7) and checked by
check_register.py against an automated scan of the design-basis texts.
"""

FAMILIES = [
    # ---------------- LANDSCAPE / TURF / TREES -------------------------------
    dict(family="Street tree count standard",
         document="CP-PW-GM-2025-04 Shade and Canopy Guidance (Mar 2025)",
         clause="sec. 2, quoting Clark County Code Title 30 sec. 30.64.030(k)",
         requirement="Large canopy trees at 30 lf spacing, medium canopy at 20 "
                     "lf, small canopy at 10 lf; measured along the property "
                     "line abutting each street; fractional lengths rounded up; "
                     "this palette is medium canopy class",
         value="30 / 20 / 10", units="lf per tree (large / medium / small)",
         items="L-2, L-1 plant schedule"),
    dict(family="Required street tree count, Phase 3",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Landscape item L-4",
         requirement="Street frontage planting at 1 tree per 20 lf of frontage; "
                     "the comment states the measured frontage, the number of "
                     "trees required and the number shown, and calls for a "
                     "revised planting plan and revised annual irrigation demand "
                     "with the resubmittal",
         value="4,160 / 208 / 58", units="lf / trees required / trees shown",
         items="L-2, L-1, irrigation demand worksheet"),
    dict(family="Minimum tree size at planting",
         document="DSR Ph3 Landscape L-1 (Ocotillo, 08/21/2026)",
         clause="General Landscape Note 8",
         requirement="24-inch box minimum, single trunk unless noted, minimum "
                     "caliper 1.5 in measured 6 in above finish grade",
         value="24 / 1.5 / 6", units="in box / in caliper / in above grade",
         items="L-1, L-2"),
    dict(family="Shade coverage performance target",
         document="CP-PW-GM-2025-04 Shade and Canopy Guidance (Mar 2025)",
         clause="sec. 3, with submittal items at sec. 6",
         requirement="30% of streetscape area at 15-year canopy, demonstrated by a "
                     "Shade Coverage Exhibit (per-tree canopy circles, canopy "
                     "area, streetscape area, ratio); added to, not instead of, "
                     "the numerical standard",
         value="30", units="% of streetscape area at 15-year canopy",
         items="Shade Coverage Exhibit (not yet produced)"),
    dict(family="Relief from tree and landscape standards",
         document="CP-PW-GM-2025-04 Shade and Canopy Guidance (Mar 2025)",
         clause="sec. 4, citing Title 30 sec. 30.64.050; sec. 4 closing paragraph",
         requirement="Alternative Standards proposal in writing, approved at "
                     "Comprehensive Planning's discretion and documented in "
                     "writing; expressly not available to modify or waive the "
                     "turf restrictions of sec. 30.64.030(j)",
         value="not available for sec. 30.64.030(j)", units="relief route",
         items="L-1, L-2, L-3"),
    dict(family="Nonfunctional turf prohibition - applicability",
         document="SNWA Compliance Bulletin WRC-2024-07 (Q4 2024)",
         clause="sec. 2 (single-family residential carve-out)",
         requirement="Carve-out is lot-based, not project-based; HOA-owned or "
                     "managed common-area property including park parcels remains "
                     "subject; a single-family zoning designation does not confer "
                     "the carve-out on common-area turf",
         value="lot line", units="basis of the carve-out",
         items="L-1 compliance note, L-3 (Parcel A turf)"),
    dict(family="Nonfunctional turf conversion deadline",
         document="SNWA Compliance Bulletin WRC-2024-07 (Q4 2024)",
         clause="sec. 1 (compliance deadline); sec. 5 (enforcement)",
         requirement="All nonfunctional turf on subject properties removed or "
                     "converted by the deadline; presence on or after that date "
                     "is a continuing violation",
         value="12/31/2026", units="date",
         items="L-2, L-3, L-1"),
    dict(family="Functional turf - playground category",
         document="SNWA Compliance Bulletin WRC-2024-07 (Q4 2024)",
         clause="sec. 3.1 (definition and qualifying test)",
         requirement="Turf within a designated play area containing installed and "
                     "operable playground amenities (slides, swings, climbing "
                     "structures) on HOA-owned or managed property; turf outside "
                     "the designated play area is classified separately",
         value="installed amenities required", units="qualifying test element",
         items="L-3 designated play area (0 sf on current sheets)"),
    dict(family="Functional turf - athletic field category",
         document="SNWA Compliance Bulletin WRC-2024-07 (Q4 2024)",
         clause="sec. 3.2 (definition and qualifying test)",
         requirement="Contiguous turf not less than 1,500 sf with no dimension "
                     "less than 30 ft, used or dedicated for organized athletic "
                     "activity; passive lawn use does not satisfy the use element",
         value="1,500 / 30", units="sf minimum / ft minimum dimension",
         items="L-3 turf area (18,400 sf)"),
    dict(family="Waiver and alternative compliance",
         document="SNWA Compliance Bulletin WRC-2024-07 (Q4 2024)",
         clause="sec. 4 (waiver and alternative compliance)",
         requirement="Waiver only where the turf substantially complies with a "
                     "functional category; a play area without installed "
                     "amenities cannot be waived by promising future amenities; "
                     "amenity installation complete on or before the deadline",
         value="12/31/2026", units="date (installation complete)",
         items="L-3"),
    dict(family="Turf setback from street or curb",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Landscape item L-5, citing Title 30 sec. "
                "30.64.030(j)",
         requirement="Confirm no turf within 10 ft of a street or curb and "
                     "dimension the desert-planting strip on each typical "
                     "streetscape section",
         value="10", units="ft",
         items="L-2 Sections A, B, C"),
    dict(family="Turf permitted locations",
         document="DSR Ph3 Landscape L-1 (Ocotillo, 08/21/2026)",
         clause="General Landscape Note 2, citing Title 30 sec. 30.64.030(j)",
         requirement="Turf permitted in conjunction with cemeteries, parks and "
                     "schools and prohibited within ten feet of a street or "
                     "curb; the restrictions may not be waived or varied",
         value="10", units="ft (setback within which turf is prohibited)",
         items="L-3, L-1"),
    dict(family="Landscape architect seal at resubmittal",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Landscape item L-1",
         requirement="Landscape sheets L-1 through L-4 sealed by the landscape "
                     "architect of record on the resubmittal; current sheets bear "
                     "an unsigned seal block",
         value="L-1 through L-4", units="sheets to be sealed",
         items="L-1, L-2, L-3, L-4"),
    dict(family="Turf excluded from the bond estimate",
         document="Clark County Uniform Unit Cost Schedule, eff. 01/01/2026",
         clause="Section 7, note (a)",
         requirement="Turf items estimated only for functional turf "
                     "classifications recognised under Chapter 30.64 and SNWA "
                     "guidance; nonfunctional turf not to be included in the "
                     "engineer's estimate for bonding",
         value="excluded", units="eligibility (no numeric threshold in clause)",
         items="Engineer's Estimate item 7.16 (18,400 sf sod)"),
    dict(family="Street tree price basis",
         document="Clark County Uniform Unit Cost Schedule, eff. 01/01/2026",
         clause="Section 7, note (b), with item 7.09",
         requirement="Trees on the street frontage tree schedule priced at the "
                     "24-inch box unit price at minimum",
         value="$485.00", units="USD per tree (24-inch box)",
         items="Engineer's Estimate item 7.09"),
    dict(family="Irrigation demand rate basis",
         document="DSR Irrigation Demand Worksheet, tab 'Inputs & Rates' (08/15/2026)",
         clause="tab 'Inputs & Rates', application rate table rows 1-3 and unit "
                "conversion notes",
         requirement="Annual gross application: spray-irrigated turf, "
                     "drip-irrigated desert planting, and a per-tree allowance "
                     "for drip-irrigated trees; acreage and volume conversions "
                     "per the worksheet unit-conversion notes",
         value="5.5 / 1.0 / 2,000",
         units="ft/yr / ft/yr / gal per tree per yr",
         items="revised annual irrigation demand (comment L-4)"),
    dict(family="Irrigation delivery method per hydrozone",
         document="DSR Ph3 Landscape L-1 (Ocotillo, 08/21/2026)",
         clause="General Landscape Note 6",
         requirement="Turf spray-irrigated on a dedicated station; all other "
                     "planted areas drip-irrigated on separate stations",
         value="separate stations", units="delivery configuration",
         items="L-1, L-2, L-3, L-4"),

    # ---------------- MAPPING / ENTITLEMENT ----------------------------------
    dict(family="Successive final map presentation deadline",
         document="TM-22-500041 Notice of Approval, 03/14/2022",
         clause="Statutory Presentation Requirements, quoting NRS 278.360",
         requirement="Each successive final map presented within two years after "
                     "the immediately preceding final map is recorded; extension "
                     "of not more than two years only on written application "
                     "filed after the period has expired",
         value="2 / 2", units="years (successive map period / maximum extension)",
         items="FM-26-100290 (preceding map recorded 12/23/2024)"),
    dict(family="Preliminary title report currency",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Mapping item M-4",
         requirement="Preliminary title report of current date, within six months "
                     "of resubmittal, with Schedule B exceptions plotted or "
                     "addressed in writing",
         value="6", units="months before resubmittal",
         items="SBT-2026-04188 (effective 07/01/2026)"),
    dict(family="Owner's certificate and notary form",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Mapping item M-5",
         requirement="Owner's Certificate and Dedication completed with the "
                     "current authorized signatory; notary acknowledgment in the "
                     "current Nevada statutory form",
         value="current signatory required", units="form requirement",
         items="FM-26-100290 Sheet 1"),
    dict(family="Lot closure precision",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Mapping item M-7",
         requirement="Closure sheets and geometric calculations per the Clark "
                     "County Land Surveyor's Manual, with curve and line tables "
                     "cross-referenced to the map faces",
         value="per Land Surveyor's Manual", units="standard (no number in clause)",
         items="closure sheets, FM-26-100290"),

    # ---------------- UTILITIES ----------------------------------------------
    dict(family="Sanitary sewer capacity confirmation currency",
         document="CCWRD capacity confirmation CCWRD-SCC-2025-1187 (09/30/2025)",
         clause="para. 3 Validity",
         requirement="Issued for one year; renewal requested in writing before "
                     "expiration; an expired confirmation requires re-review and "
                     "reissuance before plan approval",
         value="1 / 09/30/2026", units="year validity / expiry date",
         items="comment U-2; COA condition 22"),
    dict(family="Domestic water will-serve currency",
         document="LVVWD will-serve LVVWD-WS-2026-3341 (07/22/2026)",
         clause="Validity",
         requirement="Valid two years from issuance or until final map recordation, "
                     "whichever occurs first; renewal requires re-verification of "
                     "system capacity",
         value="2 / 07/22/2028", units="years / expiry date",
         items="comment U-2; COA condition 21"),
    dict(family="Water-to-sewer separation",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Utilities item U-4",
         requirement="Minimum 10 ft horizontal and 18 in vertical separation "
                     "between water main and sanitary sewer main at all "
                     "crossings; crossings at Sta. 3+15 and 7+90 to be called out",
         value="10 / 18", units="ft horizontal / in vertical",
         items="C-6, C-7, utility plan"),
    dict(family="Minimum public sewer main diameter",
         document="CCWRD capacity confirmation CCWRD-SCC-2025-1187 (09/30/2025)",
         clause="para. 5 Connection and Design Requirements",
         requirement="Minimum pipe diameter for public sewer mains is 8 in; "
                     "manholes, laterals and appurtenances to CCWRD standard "
                     "details",
         value="8", units="in",
         items="utility plan, C-7"),

    # ---------------- GRADING AND DRAINAGE -----------------------------------
    dict(family="Offsite contour extent",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Grading and Drainage item G-2",
         requirement="Existing contours at 1-ft interval shown a minimum of 50 ft "
                     "beyond the boundary on C-4 through C-7 for offsite tie-in "
                     "verification along the north and east limits",
         value="1 / 50", units="ft contour interval / ft beyond boundary",
         items="C-4, C-5, C-6, C-7"),
    dict(family="Storm drain minimum cover",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Grading and Drainage item G-5",
         requirement="Minimum cover over the pipe for the pipe class shown; cover "
                     "at Sta. 4+80 currently scales at approximately 2.6 ft "
                     "against the 3.0 ft minimum",
         value="3.0", units="ft minimum cover",
         items="C-8"),
    dict(family="Inlet capacity and gutter spread",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Grading and Drainage item G-6",
         requirement="Inlet capacity calculations for each on-grade and sag "
                     "inlet; gutter spread at the Windmill Ln. / Desert Sage "
                     "Pkwy. low point not to exceed the half-street width "
                     "criterion of the Uniform Standard Drawings",
         value="half-street width", units="spread criterion (no number in clause)",
         items="C-8"),
    dict(family="Detention basin summary content",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Grading and Drainage item G-3",
         requirement="Basin summary block on C-9 stating the required allocation, "
                     "the volume provided, and the governing accepted district "
                     "study by title and date",
         value="allocation / provided / study reference",
         units="content requirement (no number in clause)", items="C-9"),
    dict(family="Emergency spillway sizing and freeboard",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Grading and Drainage item G-4",
         requirement="Spillway sizing calculations, section and erosion "
                     "protection consistent with the RFCD Hydrologic Criteria and "
                     "Drainage Design Manual",
         value="per RFCD manual", units="design manual (no number in clause)",
         items="C-9"),
    dict(family="Construction stormwater coverage",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Grading and Drainage item G-8",
         requirement="Stand-alone ESC sheet per the Construction Site BMP Manual, "
                     "identifying coverage under NDEP General Permit NVR100000 and "
                     "the applicable NOI number",
         value="NVR100000", units="general permit number",
         items="new ESC sheet; C-1"),
    dict(family="Design storm criteria",
         document="DSR Master Drainage Study",
         clause="sec. 3.1 Design Storm; sec. 7.1 Summary",
         requirement="100-year 6-hour storm for peak discharge and storm drain "
                     "sizing; 100-year 24-hour storm for detention sizing; per the "
                     "CCRFCD Hydrologic Criteria and Drainage Design Manual",
         value="100-yr 6-hr / 100-yr 24-hr", units="return period / duration",
         items="C-1 narrative, C-8, C-9"),
    dict(family="Detention volume allocation, Phase 3",
         document="DSR Master Drainage Study",
         clause="sec. 7.1 Summary (phase allocations and outfall allowance)",
         requirement="Fixed shared-detention volume allocations by phase with a "
                     "site total and a capped shared-outfall allowance, adopted "
                     "under the CCRFCD manual",
         value="4.2 / 5.8 / 6.4 / 16.4 / 78",
         units="ac-ft by phase / ac-ft site / cfs cap",
         items="C-9 basin summary block"),
    dict(family="Pavement section",
         document="DSR Geotechnical Report",
         clause="sec. 6.4 Pavement Section Recommendations",
         requirement="Light-duty residential and heavy-duty collector sections, "
                     "asphalt concrete over Type II aggregate base, based on an "
                     "assumed subgrade R-value and relative compaction (D1557) "
                     "subject to verification by R-value testing",
         value="3.0 / 6.0 / 4.0 / 8.0 / 40 / 95",
         units="in AC / in base / in AC / in base / R-value / % compaction",
         items="C-5 pavement callouts"),

    # ---------------- FIRE ACCESS --------------------------------------------
    dict(family="Two-point fire access",
         document="TM-22-500041 Notice of Approval, 03/14/2022",
         clause="Conditions of Approval B, conditions 11-13 (secondary access)",
         requirement="Secondary emergency access provided in accordance with the "
                     "Fire Code; any secondary access designated temporary shall "
                     "be identified on the plans with the expiration event stated",
         value="second point required", units="access requirement",
         items="C-2; comment F-1"),
    dict(family="Fire hydrant spacing and coverage",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Fire Access item F-3",
         requirement="Maximum spacing along interior residential streets 500 ft, "
                     "with hydrants within 250 ft of the farthest lot corner; "
                     "locations, spacing and flow assumptions shown on the wet "
                     "utility plans",
         value="500 / 250", units="ft maximum spacing / ft to farthest lot corner",
         items="wet utility plan"),
    dict(family="Cul-de-sac turning radius",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Fire Access item F-2",
         requirement="Cul-de-sac inside radius to satisfy the fire apparatus "
                     "template minimum of 45 ft; turning-movement exhibits at the "
                     "two east-limit cul-de-sacs",
         value="45", units="ft inside radius",
         items="C-2, C-3"),
    dict(family="Fire lane signage threshold",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="General Comments, Fire Access item F-4",
         requirement="\"NO PARKING - FIRE LANE\" signage plan for all street "
                     "segments narrower than 32 ft face-to-face and for aerial "
                     "apparatus access at the common-area park",
         value="32", units="ft face-to-face width",
         items="signage plan, C-2"),

    # ---------------- PROCESS / SECURITY -------------------------------------
    dict(family="Design review of common-area landscape changes",
         document="TM-22-500041 Notice of Approval, 03/14/2022",
         clause="Conditions of Approval C, condition 14",
         requirement="Any significant change to approved plans, including "
                     "landscape and streetscape treatments in common areas, "
                     "subject to design review as a public hearing before the "
                     "Town Advisory Board and Planning Commission prior to "
                     "staff-level action",
         value="public hearing required", units="process requirement",
         items="L-2, L-3; advisory comment A-3"),
    dict(family="TAB design review submittal window",
         document="Enterprise TAB 2026 Calendar and Standard Agenda",
         clause="sec. 1 calendar (11/18/2026 and 12/16/2026 rows); sec. 3 "
                "submittal window",
         requirement="Complete application package received by Comprehensive "
                     "Planning no later than 21 days before the meeting; agenda "
                     "posted 10 days before the meeting",
         value="21 / 10", units="days before meeting",
         items="design review item (condition 14)"),
    dict(family="Second-round plan check duration",
         document="CC-PW first-round comment letter 10/09/2026",
         clause="Resubmittal Instructions, final paragraph",
         requirement="Second-round review generally completed within 20 business "
                     "days of receipt of a complete resubmittal, subject to "
                     "workload; matrix, red-lined set, clean set and revised "
                     "supporting documents required",
         value="20", units="business days",
         items="resubmittal package"),
    dict(family="Performance security before recordation",
         document="TM-22-500041 Notice of Approval, 03/14/2022",
         clause="Conditions of Approval A, condition 7",
         requirement="Performance bond, cash-in-lieu or other security acceptable "
                     "to the Director of Public Works in the full amount of the "
                     "engineer's estimate of probable cost, prior to recordation "
                     "of the final map",
         value="full amount of the engineer's estimate", units="USD",
         items="Engineer's Estimate 10/10/2026 ($5,357,000); SIA"),
    dict(family="Bonded amount rounding and basis",
         document="Clark County Uniform Unit Cost Schedule, eff. 01/01/2026",
         clause="Section 12.02 Rounding",
         requirement="Unit prices carried to the cent as published, total costs to "
                     "the dollar, and the final bonded amount rounded up to the "
                     "next $1,000",
         value="$1,000", units="USD rounding increment",
         items="Engineer's Estimate revision 1"),
]


def families():
    return [f["family"] for f in FAMILIES]


if __name__ == "__main__":
    for i, f in enumerate(FAMILIES, 1):
        print(f"{i:3d}  {f['family']}")
    print(f"\n{len(FAMILIES)} families")
