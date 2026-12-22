#!/usr/bin/env python3
"""
build_memo.py -- builds the 10/31/2026 memo to Callaway Land Partners FROM results.json.
Output: Memo_Callaway_L4_Tree_Revision_2026-10-31.docx  (PDF produced with LibreOffice)
"""
import json
import os

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from datetime import date as _date
_MONTHS = ["", "January", "February", "March", "April", "May", "June", "July", "August",
           "September", "October", "November", "December"]


def fdate(iso):
    y, m, d = (int(x) for x in str(iso).split("-"))
    return f"{_MONTHS[m]} {d}, {y}"


def money(x):
    return f"${x:,.0f}"


def money2(x):
    return f"${x:,.2f}"


HERE = os.path.dirname(os.path.abspath(__file__))
R = json.load(open(os.path.join(HERE, "results.json")))

f = R["frontage"]
i_ = R["irrigation"]
c_ = R["cost"]
s_ = R["schedule"]
navy = RGBColor(0x1F, 0x38, 0x64)

doc = Document()
sec = doc.sections[0]
sec.top_margin = Inches(0.8)
sec.bottom_margin = Inches(0.8)
sec.left_margin = Inches(0.95)
sec.right_margin = Inches(0.95)

style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(10.5)
style.paragraph_format.space_after = Pt(5)


def para(text="", bold=False, italic=False, size=10.5, align=None, space_after=5, color=None):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.size = Pt(size)
    if color:
        r.font.color.rgb = color
    if align:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    return p


def bullet(text, bold_lead=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    if bold_lead:
        r = p.add_run(bold_lead)
        r.bold = True
    p.add_run(text)
    return p


def heading(text, size=11.5):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size)
    r.font.color.rgb = navy
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    return p


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def table(rows, widths, header=True, font_size=9, shade_first_col=False):
    t = doc.add_table(rows=0, cols=len(widths))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for ci, val in enumerate(row):
            cells[ci].width = Inches(widths[ci])
            p = cells[ci].paragraphs[0]
            p.paragraph_format.space_after = Pt(1)
            run = p.add_run(str(val))
            run.font.size = Pt(font_size)
            if header and ri == 0:
                run.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                shade(cells[ci], "1F3864")
            elif shade_first_col and ci == 0:
                run.bold = True
                shade(cells[ci], "D9E1F2")
    return t


def rule():
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "12")
    bottom.set(qn("w:color"), "1F3864")
    pbdr.append(bottom)
    pPr.append(pbdr)
    p.paragraph_format.space_after = Pt(6)


# ----------------------------------------------------------------- letterhead
para("SUNDIAL ENGINEERING & SURVEY", bold=True, size=15, color=navy, space_after=0)
para("4720 South Rainbow Boulevard, Suite 210  ·  Las Vegas, Nevada 89103  ·  (702) 555-0142  ·  NV COA #C-3874",
     size=8.5, space_after=2)
rule()

para("MEMORANDUM", bold=True, size=13, color=navy, space_after=8)

hdr = [
    ("To:", "Garrett Nokes, Vice President — Land Development, Callaway Land Partners"),
    ("From:", "Jonathan R. Kessler, PE — Principal-in-Charge / Engineer of Record, Sundial Engineering & Survey"
              "   [for signature]"),
    ("Copy:", "M. Braddock (PM, Sundial); B. Cortland, PLA (Ocotillo Landscape Studio); "
              "A. Vogel, Esq. (Vogel & Marsh LLP); L. Chastain (Callaway Land Partners)"),
    ("Date:", "October 31, 2026"),
    ("Re:", "Desert Sage Ranch Phase 3 — comment L-4 street tree revision: whether we can commit to the "
            "11/30/2026 resubmittal, and what has to happen first"),
    ("Job / App:", "Sundial Job No. 2201-03  ·  TM-22-500041  ·  IP-26-100288  ·  FM-26-100290"),
]
for label, val in hdr:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Inches(0.85)
    p.paragraph_format.first_line_indent = Inches(-0.85)
    r1 = p.add_run(label + "\t")
    r1.bold = True
    r1.font.size = Pt(10)
    r2 = p.add_run(val)
    r2.font.size = Pt(10)
rule()

# ----------------------------------------------------------------- 1 bottom line
heading("1.  Bottom line")

para("You asked whether we can commit to 11/30/2026 on the L-4 street tree revision. The answer depends on what "
     "11/30 is being asked to hold, and it is not the answer in the 22 October e-mail.", space_after=4)

bullet(f"The L-4 revision itself is in hand and is not in dispute. Comment L-4 is arithmetically correct: "
       f"{f['total_lf']:,} lf of frontage at one tree per 20 lf is {f['required']} trees; the sheets show "
       f"{f['trees_shown']}. Ocotillo can re-space L-2, rebuild the L-1 plant schedule, reissue the irrigation "
       f"demand and have sealed sheets to us by 13 November 2026. Sundial will commit to that today.",
       "L-4 is a go. ")
bullet(f"11/30/2026 does not, however, preserve 18 December 2026 recordation. From a complete 11/30 submittal, "
       f"the County's own second-round period (20 business days, CC-PW letter of 09 October, Resubmittal "
       f"Instructions) runs to {fdate(s_['review_complete_from_1130'])} — eleven days after the recordation target and "
       f"six days after the {fdate(s_['successive_map_deadline'])} statutory presentation deadline. To hold 12/18 "
       f"the complete package must be at the counter by {fdate(s_['last_complete_resubmittal_for_1218'])}; to "
       f"hold the statutory date, no later than {fdate(s_['last_complete_resubmittal_for_1223'])}.",
       "11/30 is the wrong date. ")
bullet("Two items are not clerical and cannot be closed by redline: the turf classification (L-2/L-3) and the "
       "playground question at Parcel A. Counsel's 20 October opinion cannot carry L-2 or L-3 with County "
       "staff, and the turf at Parcel A is on a 12/31/2026 conversion clock that falls 13 days after the "
       "recordation date we are trying to protect.",
       "The landscape response is not a redline exercise. ")
bullet("We therefore recommend that Callaway commit to (i) a client decision on Parcel A by 07 November, and "
       "(ii) a complete resubmittal at the Public Works counter by 18 November 2026 — not 11/30. If 11/18 is "
       "not attainable, 11/30 becomes a filing date that carries the landscape comments into a second round and "
       "puts the map onto the statutory extension route, which is discretionary and cannot be promised.",
       "Recommendation. ")

# ----------------------------------------------------------------- 2 what we reviewed
heading("2.  What we checked this against")

para("Current landscape sheets L-1 through L-4 dated 08/21/2026 (Issue for Plan Check, Rev 0), the Phase 3 "
     "Common Area Turf and Planting Tabulation (08/15/2026), the Irrigation Demand Worksheet and Landscape Water "
     "Budget (08/15/2026), the resubmittal tracker dated 10/31/2026 (comment log, milestones, budget, "
     "outstanding items), the CC-PW first-round comment letter of 10/09/2026, the TM-22-500041 conditions of "
     "approval, Clark County guidance memorandum CP-PW-GM-2025-04, SNWA compliance bulletin WRC-2024-07, the "
     "sealed Engineer's Estimate of 10/10/2026 against the County unit cost schedule, the recorded Phases 1 & 2 "
     "final map, and the Agency and Client correspondence through 10/30/2026. Every quantity below is "
     "reproduced from a single calculation file (calc_engine.py) delivered with this memo.")

# ----------------------------------------------------------------- 3 L-4 numbers
heading("3.  The L-4 revision, quantified")

rows = [["Frontage", "Length (lf)", "Shown", "Required at 20 lf", "Added"]]
for r in f["rows"]:
    rows.append([r["frontage"], f"{r['lf']:,}", r["trees_shown"], r["required"], f"+{r['deficit']}"])
rows.append(["Total", f"{f['total_lf']:,}", f["trees_shown"], f["required"], f"+{f['deficit']}"])
table(rows, [3.05, 1.0, 0.7, 1.2, 0.7])

para("The sheets already call for trees at 20 ft on centre in Sections A, B and C on L-2 and in General Note 7 "
     "on L-1; the graphics were drawn at 52 to 75 ft average spacing. The correction is therefore consistent "
     "with the sheets' own stated standard, which is why we do not expect the count itself to be argued.",
     space_after=6)

para("What the extra 150 trees carry with them:", bold=True, space_after=3)
bullet(f"Water: the per-tree allowance in the Irrigation Demand Worksheet is 2,000 gal/tree/yr; street trees go "
       f"from {f['trees_shown']} to {f['required']} and total trees from {i_['baseline']['trees']} to "
       f"{i_['revised']['trees']}. Annual demand moves from 3.28 ac-ft/yr as reported "
       f"({i_['baseline']['total_ac_ft']:.3f} exact) to {i_['revised']['total_ac_ft']:.2f} ac-ft/yr — "
       f"+{i_['delta']['total_ac_ft']:.2f} ac-ft/yr ({i_['delta']['tree_gal']:,.0f} gallons), a "
       f"{i_['delta']['total_pct']}% increase. The worksheet and water budget must both be reissued; the "
       f"tracker's B-04 line covers that, but not the shade-coverage exhibit (below).")
bullet(f"Construction cost and bond: estimate item 7.09 (24-inch box tree, planted) goes from "
       f"{c_['line_items']['7.09_tree_24inbox']['qty_base']} to "
       f"{c_['line_items']['7.09_tree_24inbox']['qty_revised']} at $485, and item 7.42 (point-source emitter "
       f"assembly, one per tree per Detail 4/L-1) from {c_['line_items']['7.42_emitter_assembly']['qty_base']} to "
       f"{c_['line_items']['7.42_emitter_assembly']['qty_revised']} at $12.50. The total rises "
       f"{money(c_['revised']['bond_increase_full'])}. The Engineer's Estimate of 10/10/2026 must be revised and "
       f"re-sealed: the bond basis moves from {money(c_['estimate_basis']['grand_total'])} to "
       f"{money(c_['revised']['grand_total_full_rounded'])}. The surety broker is currently working to the old "
       f"number and needs the corrected one before the bond conversation goes any further.")
bullet("Documentation the guidance memo requires and the sheet set does not yet contain: CP-PW-GM-2025-04 "
       "section 3 applies a shade coverage target of 30% of streetscape area at 15-year canopy in addition to "
       "the numerical tree standard, demonstrated by a Shade Coverage Exhibit showing each tree's 15-year canopy "
       "circle with a canopy/streetscape-area tabulation. Neither the exhibit nor the canopy-area tabulation "
       "exists, and the SNWA Regional Plant List canopy tables are not in the project record. On a 20 ft "
       "spacing with medium-canopy species the target will very likely be met, but Planning will ask for the "
       "exhibit, and it is not in the tracker or in Ocotillo's scope under B-04. We will confirm the added fee "
       "with Ocotillo before authorising it.")
bullet("Root barriers (Detail 6) and the ten-foot turf-free dimensioning on L-2 (comment L-5) must be added at "
       "each of the 150 new locations, and the plant schedule must be rebuilt from the re-spaced graphic rather "
       "than scaled, or L-6 re-opens.")

heading("3a.  Cost control — there is no cap to design to, and the count is a code floor", size=10.5)
cc = R["cost_controls"]
t2 = cc["design_levers"]["large_canopy_tier"]
para(f"Neither your instruction nor any document in the project record states a cost cap for this work, and we "
     f"have not imposed one; the only cap in the record is hydrologic (Q100 of 78 cfs at the shared outfall, a "
     f"drainage matter). What the record does fix is that the bond equals the full engineer's estimate "
     f"(Condition 7), so understating the cost is not an option. We re-extended every line of the sealed "
     f"estimate rather than trusting its subtotals: all eight sections recompute exactly "
     f"({money2(cc['estimate_recompute']['construction_subtotal'])} of construction, "
     f"{money(cc['estimate_recompute']['allowances'])} of Sec. 9 allowances, "
     f"{money(cc['estimate_recompute']['grand_total'])} rounded bond basis), and the L-4 revision adds "
     f"{money(cc['revised_installed_cost']['delta'])} to give "
     f"{money(cc['revised_installed_cost']['grand_total_rounded'])}.")
para(f"The 208 trees are a code minimum, so there is no lighter design that still complies. The only lever that "
     f"moves the number is to change the tier that applies: a large-canopy palette at one tree per 30 lf would "
     f"require {t2['required']} trees, saving {money(t2['saving_vs_medium_tier'])} of tree cost and bringing "
     f"demand to {t2['irrigation_total_ac_ft']:.2f} ac-ft/yr. We do not recommend it here — it departs from the "
     f"2022-approved medium-canopy palette, re-opens the Planning question, and the 30% shade target could not "
     f"be verified without the Regional Plant List canopy tables. A sec. 30.64.050 alternative-standards "
     f"application is the other route and it adds discretionary process. Cutting trees to hit a cost number "
     f"would simply repeat comment L-4.")
para(f"On our own fee: the resubmittal-phase budget in the tracker recomputes to "
     f"{money(cc['budget']['subtotal_b02_b09'])} for B-02 through B-09 plus a 10% contingency of "
     f"{money(cc['budget']['contingency_b10_10pct'])}, i.e. {money(cc['budget']['total_b02_b10'])} in total "
     f"(the tracker leaves both cells blank). The {money(cc['budget']['lines']['B-04'])} landscape line covers "
     f"the plant schedule and revised irrigation demand but not the shade coverage exhibit or the palette "
     f"comparison; we will bring you a short amendment rather than absorb it silently.")

# ----------------------------------------------------------------- 4 turf
heading("4.  Why the turf comments are not a clerical redline")

para("The 22 October direction was to treat L-2 and L-4 as clerical redlines against the current sheets and to "
     "use counsel's memo on the turf issue. We have to put a caution on the record about the second half of "
     "that instruction, because it is the item most likely to cost us a review cycle — and possibly the "
     "recordation date.")

para("Counsel's 20 October letter concludes that because Phase 3 is zoned and mapped single-family "
     "residential, the nonfunctional turf prohibition does not apply, including to the common-area park. The "
     "SNWA compliance bulletin that the County applies, WRC-2024-07, says the opposite in terms. Section 2 "
     "states that the single-family carve-out is lot-based, not project-based, and lists HOA-owned or managed "
     "common-area parcels — 'including but not limited to park parcels' — as outside the carve-out, adding "
     "that 'the presence of a single-family residential zoning designation on the underlying parcel does not "
     "confer the carve-out on common-area turf.' Section 3.1 requires a designated play area containing "
     "installed slides, swings and climbing structures for playground turf; section 3.2 requires 1,500 sf with "
     "a 30 ft minimum dimension and documented organised athletic use for athletic turf.")

para("Against that test, the Phase 3 park as drawn does not qualify. The playground amenities were value "
     "engineered out in the July VE pass, L-3 describes a passive-use lawn, and our own tabulation of "
     "08/15/2026 records 'Turf located within a designated play area with playground amenities: 0 sf.' The "
     "18,400 sf at Parcel A is therefore nonfunctional turf, subject to conversion by 12/31/2026 — thirteen "
     "days after the 12/18 recordation target. By contrast, the approved 2022 Phase 1/2 set placed 4,200 sf of "
     "turf inside a delineated play area with amenities and was approved on exactly that basis (approved by "
     "Comprehensive Planning 03/14/2022, application TM-22-500041).")

para("If we file the L-2 and L-3 responses on counsel's reading, one of two things happens: either the "
     "reviewer repeats the comment into the second-round matrix (the letter provides for that expressly), which "
     "stalls plan approval and with it recordation; or the comment is left open while 12/31/2026 arrives and "
     "the HOA inherits a violating 18,400 sf lawn thirteen days after recordation. Neither outcome is one we "
     "can "
     "recommend. We need a decision from Callaway by 07 November, and there are two compliant "
     "configurations that can be drawn and filed in this window:", space_after=3)

bullet(f"Option A — reinstate a bounded designated play area with installed slides, swings and climbing "
       f"structures over a defined portion of the turf (restoring amenity parity with Phase 1/2, which is "
       f"exactly what the HOA has asked for in its 17 October letter), convert the balance of the lawn to "
       f"drip-irrigated desert planting, and classify each hydrozone in the tabulation. This is the only "
       f"configuration that closes L-2 and L-3 without deleting the park lawn.")
bullet(f"Option B — convert the full 18,400 sf to drip-irrigated desert planting. Demand drops to "
       f"{i_['scenario_turf_converted']['total_ac_ft']:.2f} ac-ft/yr even with 208 street trees. "
       f"Order-of-magnitude cost using the HOA's own contractor pricing of $2.85/sf (Sagebrook letter "
       f"10/17/2026) is {money(c_['turf_conversion_order_of_magnitude']['cost'])}, less the "
       f"{money(c_['turf_conversion_order_of_magnitude']['sod_line_credit'])} of sod no longer installed if the "
       f"conversion is inside the bonded scope. The HOA has signalled it will resist losing the park lawn and "
       f"homeowners are already organised to speak at the 18 November TAB meeting.")

para("Either option changes the park, which brings in the second process question. Condition 14 of the "
     "tentative map approval makes any significant change to approved plans, expressly including landscape and "
     "streetscape treatments in common areas, subject to design review as a public hearing before the Town "
     "Advisory Board and the Planning Commission before staff-level action. At the 22 June pre-application "
     "meeting Ms. Marchetti declined to draw that line in the abstract and asked for a red-line comparison of "
     "the proposed palette against the 2022 approved palette. That comparison has not been prepared and is not "
     "on the tracker. It should go to Planning on 06 November with a written request for the significant-change "
     "determination by 13 November. If Planning calls it significant, the earliest hearing is TAB on 16 "
     "December (application cutoff 25 November — the 18 November cutoff closed on 28 October), with the "
     "Planning Commission to follow; 12/18 recordation is then not achievable and the decision becomes how to "
     "hold the map, not how to hold the landscape.")

# ----------------------------------------------------------------- 5 dates
heading("5.  The date problem, and the correction to the map clock")

para("There are three dates in play and only one of them is hard:", space_after=3)
rows = [
    ["Date", "What it is", "Source", "Status"],
    ["11/30/2026", "Callaway's outside date for the resubmittal",
     "Nokes e-mail 10/22/2026; tracker Milestones", "Achievable, but does not hold 12/18"],
    ["12/18/2026", "Target recordation of FM-26-100290",
     "Nokes e-mail 10/22/2026; tracker Milestones", "Requires a complete package by "
     f"{fdate(s_['last_complete_resubmittal_for_1218'])}"],
    [fdate(s_["successive_map_deadline"]), "Statutory presentation deadline for the successive final map",
     "NRS 278.360, two years after the Phases 1 & 2 map recorded 12/23/2024",
     f"Hard — requires a complete package by {fdate(s_['last_complete_resubmittal_for_1223'])}"],
    ["12/31/2026", "SNWA nonfunctional turf conversion deadline",
     "WRC-2024-07 sec. 1", "Hard — 13 days after the recordation target"],
]
table(rows, [1.05, 2.05, 2.15, 1.45], font_size=8.5)

para("A correction is needed on the map clock, and it matters because it is being repeated in writing. The "
     "title officer's 26 October note puts the tentative map runway at 03/14/2028 by adding a two-year "
     "extension to the four-year first-map period. That is not the operative test for a successive map. The "
     "four-year period applied to the first final map and was satisfied when Phases 1 & 2 recorded on "
     "12/23/2024. NRS 278.360 then gives this map two years from that recording — 12/23/2026 — and the "
     "approval letter quotes the statute verbatim and warns that no informal communication extends it. "
     "Comprehensive Planning's 30 December 2024 response says the same and directs the applicant to confirm "
     "the successive-map deadline with the Department. The extension mechanism is not a pre-emptive "
     "cushion either: it is available only on written application filed after the period has expired, is "
     "discretionary, and the County declined to act on the 2024 application for exactly that reason.",
     space_after=4)

bullet(f"From a 11/30 submittal, second-round review completes {fdate(s_['review_complete_from_1130'])} "
       f"(20 business days, excluding 11/11, 11/26 and 11/27). That is "
       f"{s_['review_complete_vs_recordation_days_late']} days past the recordation target and "
       f"{s_['review_complete_vs_deadline_days_late']} days past the statutory date — and the clock only starts "
       f"on a resubmittal the County treats as complete, which an expired sewer confirmation would not be.",
       "The arithmetic. ")
bullet("Nothing about the recordation date should go to the County, the surety or the HOA in writing until "
       "Comprehensive Planning confirms the successive-map date on letterhead. The tracker milestone reads "
       "'CONFIRM WITH PLANNING' and the confirmation has not been sought. We will send Ms. Marchetti the "
       "Phases 1 & 2 recording reference and ask for the letterhead response by 06 November.",
       "Also outstanding. ")

# ----------------------------------------------------------------- 6 what first
heading("6.  What has to happen first")

rows = [["#", "Action", "Owner", "By"]]
for a in R["actions"]:
    rows.append([a["n"], a["action"], a["owner"], a["due"]])
table(rows, [0.3, 3.95, 1.45, 1.0], font_size=8)

para("Items 1, 2 and 8 are the ones that decide the date. Everything else can be worked in parallel.", space_after=6)

# ----------------------------------------------------------------- 7 commitment
heading("7.  What we are prepared to commit to")

bullet("Revised L-2 (re-spaced to 20 ft on centre), rebuilt L-1 plant schedule, L-5 dimensioning, the shade "
       "coverage exhibit, the revised Irrigation Demand Worksheet and Water Budget, the revised and re-sealed "
       "Engineer's Estimate, and the draft landscape response matrix: 13 November 2026.")
bullet("Sealed L-1 through L-4 and the landscape section of the annotated comment matrix: 16 November 2026, "
       "ahead of a package at the counter by 18 November 2026.")
bullet("If Callaway directs that the L-2 and L-3 responses be filed on counsel's exemption reading regardless "
       "of our recommendation, we will prepare them that way and file them — but we will not represent that "
       "they close the comments, and we will record the reservation in the response matrix and in the "
       "transmittal.")
bullet("What we cannot commit to is 11/30/2026 as a date that preserves 12/18/2026 recordation, or any date "
       "for recordation while the Parcel A decision is open and the planning determination is unresolved. The "
       "only route that remains if 12/23/2026 passes is a written extension application filed after expiry, "
       "which is discretionary with the governing body and outside our control. It would be better to compress "
       "the package to 11/18 than to spend the extension.")

# ----------------------------------------------------------------- 8 reservations
heading("8.  Reservations")

para("This memo reports engineering, code and schedule findings and is not a legal opinion. Whether the turf "
     "prohibition applies, and whether a revised landscape triggers Condition 14 design review, are questions "
     "for Callaway's counsel and for Clark County; our reading of the bulletin and the guidance memorandum is "
     "set out above so that the client can direct us with the conflict on the record. The quantities in this "
     "memo are reproducible from calc_engine.py, which carries the unit rates, citations and internal checks, "
     "and from the accompanying workbook and draft comment matrix. Ocotillo's revised sheets and the reissued "
     "irrigation and cost documents will supersede the figures above once issued; any change to the required "
     "tree count or to the Parcel A programme will change the water, cost and bond numbers and we will reissue "
     "them before the package is assembled.", space_after=10)

para("We are ready to walk through this with you and Ms. Vogel on a call today or Monday. Please give us the "
     "Parcel A direction by 07 November so that Ocotillo can hold 13 November.", space_after=14)

para("Respectfully submitted,", space_after=18)
para("_______________________________________", space_after=1)
para("Jonathan R. Kessler, PE", bold=True, space_after=0)
para("Principal-in-Charge / Engineer of Record", space_after=0, size=9.5)
para("Sundial Engineering & Survey  ·  Nevada P.E. License No. 14203  ·  NV COA #C-3874", size=9.5, space_after=2)
para("Date: October 31, 2026", size=9.5, space_after=10)

para("Prepared by: Max Braddock, Project Manager. Quantities, rates and citations: calc_engine.py / "
     "results.json; working papers: DSR_Ph3_L4_StreetTree_Revision_Workbook.xlsx; draft response: "
     "DSR_Ph3_Landscape_Comment_Response_Matrix.xlsx.", size=8.5, italic=True)

out = os.path.join(HERE, "Memo_Callaway_L4_Tree_Revision_2026-10-31.docx")
doc.save(out)
print("wrote", out)
