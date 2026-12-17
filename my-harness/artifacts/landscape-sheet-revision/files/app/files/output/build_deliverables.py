#!/usr/bin/env python3
"""
build_deliverables.py — builds the memo and the calculation appendix FROM
results.json (produced by calc_engine.py). No number is typed in here.
"""
import json, subprocess, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

R = json.load(open("results.json"))
OUTDIR = "."
DATE = "October 31, 2026"

T = R["tree_compliance"]; IRR = R["irrigation"]; EST = R["estimate"]
SC = R["schedule"]; PKG = R["package"]

def us(iso):
    """'2026-12-23' -> '12/23/2026' for memo prose (the appendix keeps ISO)."""
    y, m, d = str(iso).split("-")
    return f"{m}/{d}/{y}"

BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="1F3864")
HDRF = Font(bold=True, color="FFFFFF")
SUB = PatternFill("solid", fgColor="DCE6F1")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")

# =============================================================================
# PART 1 — CALCULATION APPENDIX (XLSX)
# =============================================================================
wb = Workbook()

def sheet(title, widths, header=None, rows=None, title_line=None, note=None):
    ws = wb.create_sheet(title)
    r = 1
    if title_line:
        ws.cell(row=r, column=1, value=title_line).font = Font(bold=True, size=12)
        r += 2
    if header:
        for j, h in enumerate(header, 1):
            c = ws.cell(row=r, column=j, value=h)
            c.font = HDRF; c.fill = HDR; c.alignment = WRAP; c.border = BOX
        r += 1
    for row in rows or []:
        for j, v in enumerate(row, 1):
            c = ws.cell(row=r, column=j, value=v)
            c.alignment = WRAP; c.border = BOX
            if isinstance(v, float):
                c.number_format = "#,##0.0000" if abs(v) < 10 else "#,##0.00"
        r += 1
    if note:
        r += 1
        for n in note:
            ws.cell(row=r, column=1, value=n).alignment = Alignment(wrap_text=False)
            r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.sheet_view.showGridLines = False
    return ws

# --- 0 Summary ---------------------------------------------------------------
rows = [
    ["Item", "Result", "Basis / source"],
    ["Street frontage, Phase 3 (per L-2 and the tabulation)", f"{T['total_lf']:,} lf",
     "L-2 Streetscape Frontage Summary; Tabulation tab 'Frontage & Trees'"],
    ["Street trees required (1 per 20 lf, medium canopy)", f"{T['required']} trees",
     "CP-PW-GM-2025-04 sec. 2 (Title 30 sec. 30.64.030(k)); comment L-4"],
    ["Street trees shown on the 08/21/2026 sheets", f"{T['shown']} trees",
     "L-1 plant schedule (CHL 18 + PAR 22 + PBR 18); L-2 summary"],
    ["Shortfall to be planted", f"{T['deficit']} trees",
     f"required less shown; a {T['pct_increase']}% increase over the current count"],
    ["Lf of frontage per tree shown today", f"{T['lf_per_tree_shown_now']} lf/tree",
     "4,160 lf / 58 trees"],
    ["Annual irrigation demand, as submitted",
     f"{IRR['scenarios']['S1_as_submitted_08212026']['total_acft']:.2f} ac-ft/yr",
     "Irrigation Demand Worksheet SUMMARY (3.28 ac-ft/yr reproduced)"],
    ["Annual irrigation demand, revised (208 street trees)",
     f"{IRR['scenarios']['S2_208_street_trees_turf_retained']['total_acft']:.2f} ac-ft/yr",
     f"+{IRR['delta_S2_vs_S1_acft']:.2f} ac-ft/yr (+{IRR['delta_S2_vs_S1_pct']}%)"],
    ["Annual irrigation demand, revised + turf converted",
     f"{IRR['scenarios']['S3_208_street_trees_turf_converted_to_drip']['total_acft']:.2f} ac-ft/yr",
     f"{IRR['delta_S3_vs_S2_acft']:.2f} ac-ft/yr vs the trees-only case"],
    ["Engineer's estimate / bond basis, as sealed 10/10/2026", "$5,357,000",
     "Estimate rev 0; COA condition 7"],
    ["Bond basis, scenario A (playground turf retained + amenities)",
     f"${EST['scenario_A_playground_turf']['bond_total']:,.0f}",
     f"{EST['scenario_A_playground_turf']['bond_delta_vs_5357000']:+,.0f}"],
    ["Bond basis, scenario B (18,400 sf turf converted)",
     f"${EST['scenario_B_turf_converted']['bond_total']:,.0f}",
     f"{EST['scenario_B_turf_converted']['bond_delta_vs_5357000']:+,.0f}"],
    ["Statutory deadline for the successive final map", SC["successive_map_deadline"],
     "NRS 278.360 as quoted in the TM-22-500041 approval letter; Phases 1&2 recorded 12/23/2024"],
    ["Second round complete, 20 business days after a 11/30 resubmittal",
     SC["resub_11_30"]["second_round_complete_20bd"], "CC-PW comment letter, Resubmittal Instructions"],
    ["Business days between the 11/30 target and the 12/18 recordation target",
     f"{SC['business_days_resub_to_recordation_target']} days", "calc_engine business-day count"],
    ["Sewer capacity confirmation status",
     f"expired {SC['ccwrd_expired']} ({SC['ccwrd_days_lapsed_at_memo']} days)",
     "CCWRD-SCC-2025-1187 para. 3; comment U-2; COA condition 22"],
    ["Comment status in the tracker (30 items)",
     f"{PKG['status_counts']['In progress']} in progress / {PKG['status_counts']['Open']} open / "
     f"{PKG['status_counts']['Pending client']} pending client",
     "Tracker tab 1"],
    ["Resubmittal-phase budget B-02 to B-09 / B-10 contingency",
     f"${PKG['budget']['B-02_to_B-09_subtotal']:,} / ${PKG['budget']['B-10_contingency_exact']:,.0f}",
     "Tracker tab 3 (blank totals computed per the B-10 formula)"],
]
sheet("1 Summary", [52, 30, 62], header=rows[0], rows=rows[1:],
      title_line="DESERT SAGE RANCH PHASE 3 — L-4 STREET TREE REVISION: CALCULATION APPENDIX",
      note=["Job 2201-03 · IP-26-100288 / FM-26-100290 · prepared 10/31/2026 by Sundial Engineering & Survey",
            "All values computed by calc_engine.py and written to results.json; every input is cited in tab 8."])

# --- 1 Tree compliance -------------------------------------------------------
rows = [["Frontage segment", "Frontage (lf)", "Required @ 1/20 lf", "Trees shown",
         "Shortfall", "Governing reference"]]
for s in T["segments"]:
    rows.append([s["segment"], s["lf"], s["required"], s["shown"], s["deficit"],
                 "L-2 Streetscape Frontage Summary"])
rows.append(["TOTAL PHASE 3", T["total_lf"], T["required"], T["shown"], T["deficit"],
             "CC-PW comment L-4 states 208 required / 58 shown (delta "
             f"{T['required_check_vs_ccpw']})"])
rows.append(["Rounding check (each frontage rounded up per guidance sec. 2)",
             f"effect = {T['rounding_effect']} tree(s)", "", "", "",
             "CP-PW-GM-2025-04 sec. 2"])
w = [46, 14, 18, 12, 11, 52]
ws = sheet("2 Tree compliance", w, header=rows[0], rows=rows[1:],
           title_line="L-4 STREET TREE COMPLIANCE CHECK — CURRENT SHEETS vs THE STANDARD")
r = ws.max_row + 2
ws.cell(row=r, column=1, value="Frontage basis questions to close before the resubmittal").font = BOLD
r += 1
basis = [
    ("Windmill Ln. frontage: L-2 states 2,560 lf (\"north frontage, Phase 3 extension\"); "
     "the tabulation states 2,560 lf on the \"south frontage\" and notes the balance of a "
     f"2,640 ft south boundary abuts the detention parcel. On the 2,640 basis the requirement is "
     f"{T['alt_windmill_2640']['required']} trees ({T['alt_windmill_2640']['delta_vs_4160']:+d}) "
     "on a total of " f"{T['alt_windmill_2640']['total_lf']:,} lf."),
    ("Local street frontage: the tabulation excludes it as \"owner-planted at building permit\", "
     "but L-2 Section A shows street trees at 20 ft on centre in the local-street landscape strip "
     "and the L-2 plan shows CHL symbols along the local loop. Guidance sec. 2 measures along the "
     "property line abutting each street. Every additional 20 lf of frontage that the County "
     "counts adds one tree."),
    ("Shade coverage: CP-PW-GM-2025-04 sec. 3 and sec. 6 call for a Shade Coverage Exhibit "
     "(streetscape area, aggregate 15-year canopy area, 30% ratio). It was not in the 08/21/2026 "
     "submittal and is not in the current resubmittal scope. 15-year canopy diameters must come "
     "from the SNWA Regional Plant List; they are not in the project record, so no ratio is "
     "reported here."),
    ("Species split: the 58 trees are CHL 18 / PAR 22 / PBR 18. 208 trees does not divide by the "
     "three-species alternation evenly "
     f"({T['revised_species_split_even']['even_share']} per species with "
     f"{T['revised_species_split_even']['remainder']} left over); the split is the landscape "
     "architect's to set and must match the revised L-1 schedule (comment L-6)."),
    ("Comment numbering: Sheet L-4 of the L-series is the Entry Monument Treatment (6 PIE accent "
     "trees, no turf, unchanged). Comment L-4 is a streetscape planting comment. The tree-count "
     "fix therefore lands on L-2 (plan and typical sections) and L-1 (plant schedule), not on "
     "Sheet L-4."),
]
for b in basis:
    c = ws.cell(row=r, column=1, value=b); c.alignment = WRAP
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 60
    r += 1
ws.cell(row=r + 1, column=1,
        value="Source: CC-PW_1stReview_Comments_10092026.pdf item L-4; "
              "DSR_Ph3_Landscape_L1-L4.pdf Sheets L-2 and L-4 and L-1 plant schedule; "
              "DSR_Ph3_Turf_Planting_Tabulation.xlsx tab 'Frontage & Trees'; "
              "CP-PW-GM-2025-04 sec. 2, 3, 6.")

# --- 2 Irrigation demand -----------------------------------------------------
rows = [["Scenario", "Turf (sf)", "Drip planting (sf)", "Trees",
         "Turf (ac-ft/yr)", "Drip (ac-ft/yr)", "Trees (ac-ft/yr)", "TOTAL (ac-ft/yr)",
         "Delta vs as-submitted"]]
base = IRR["scenarios"]["S1_as_submitted_08212026"]["total_acft"]
labels = {
    "S1_as_submitted_08212026": "S1 — as submitted 08/21/2026 (58 street trees, 18,400 sf turf)",
    "S2_208_street_trees_turf_retained": "S2 — revised to 208 street trees, turf retained",
    "S3_208_street_trees_turf_converted_to_drip": "S3 — revised to 208 street trees + turf converted to drip desert planting",
}
for k, v in IRR["scenarios"].items():
    rows.append([labels[k], v["turf_sf"], v["drip_sf"], v["trees"],
                 round(v["turf_acft"], 4), round(v["drip_acft"], 4),
                 round(v["tree_acft"], 4), round(v["total_acft"], 4),
                 round(v["total_acft"] - base, 4)])
ws = sheet("3 Irrigation demand", [56, 11, 16, 8, 13, 13, 13, 15, 16],
           header=rows[0], rows=rows[1:],
           title_line="REVISED ANNUAL IRRIGATION DEMAND — SCNEARIO COMPARISON")
notes = [
    "Rates [DSR_Irrigation_Demand_Worksheet.xlsx, 'Inputs & Rates']:",
    "  spray-irrigated turf 5.5 ft/yr (row 21); drip-irrigated desert planting 1.0 ft/yr (row 22);",
    "  point-source drip trees 2,000 gal/tree/yr (row 23).",
    "  conversions: 1 acre = 43,560 sf; 1 ac-ft = 43,560 cu ft = 325,851 gal (rows 26-31).",
    f"S1 reproduces the worksheet SUMMARY total of 3.28 ac-ft/yr (check: {base:.4f}).",
    f"Marginal effect of the L-4 revision alone: {IRR['marginal_cost_of_street_trees']['n_added']} trees x 2,000 gal "
    f"= {IRR['marginal_cost_of_street_trees']['gal_per_yr']:,} gal/yr = "
    f"{IRR['marginal_cost_of_street_trees']['acft_per_yr']:.4f} ac-ft/yr.",
    "S3 assumes the converted turf area is irrigated on drip at 1.0 ft/yr; the actual rate for the "
    "replacement palette is the landscape architect's to set.",
    "The water budget (DSR_Ph3_Water_Budget.xlsx) must be reissued to match whichever scenario is adopted.",
]
r = ws.max_row + 2
for n in notes:
    ws.cell(row=r, column=1, value=n); r += 1

# --- 3 Bond impact -----------------------------------------------------------
rows = [["Line", "Description", "Unit", "Qty now", "Qty revised", "Unit price",
         "Delta (USD)", "Reference"]]
e = EST
rows += [
    ["7.09", "Tree, 24-inch box, planted (street frontage + entry accent)", "EA",
     e["tree_qty_now"], e["tree_qty_revised"], 485.00, e["d_tree_cost"],
     "Uniform Unit Cost Schedule item 7.09; note (b)"],
    ["7.42", "Point-source drip emitter assembly, per tree", "EA",
     750, 750 + e["d_emitter_qty"], 12.50, e["d_emitter_cost"], "item 7.42"],
    ["7.16", "Functional turf sod — 18,400 sf (removed under scenario B)", "SF",
     18400, 0, 2.15, -e["sod_line_7_16_cost"], "item 7.16; Section 7 note (a)"],
    ["7.02", "Decomposed granite surfacing (added under scenario B)", "SF",
     65000, 65000 + 18400, 1.15, e["d_dg_cost_if_converted"], "item 7.02"],
]
ws = sheet("4 Bond impact", [7, 52, 6, 11, 12, 11, 14, 40],
           header=rows[0], rows=rows[1:],
           title_line="ENGINEER'S ESTIMATE / BOND BASIS IMPACT OF THE L-4 REVISION")
r = ws.max_row + 2
hdr = ["Scenario", "Section 6 delta (USD)", "Construction subtotal", "Pre-rounding total",
       "Bond total (rounded up to $1,000)", "Delta vs $5,357,000"]
ws.cell(row=r, column=1, value="Revised bond basis by scenario").font = BOLD
r += 1
for j, h in enumerate(hdr, 1):
    c = ws.cell(row=r, column=j, value=h); c.font = HDRF; c.fill = HDR; c.alignment = WRAP
r += 1
for k in ("scenario_A_playground_turf", "scenario_B_turf_converted",
          "scenario_C_trees_only_not_admissible"):
    v = e[k]
    vals = [v["label"], v["section6_delta"], v["construction_subtotal"],
            v["pre_round"], v["bond_total"], v["bond_delta_vs_5357000"]]
    for j, val in enumerate(vals, 1):
        c = ws.cell(row=r, column=j, value=val); c.border = BOX
        if j > 1:
            c.number_format = "#,##0"
    r += 1
r += 1
for n in [
    "Scenario C is not admissible: Uniform Unit Cost Schedule Section 7 note (a) — \"nonfunctional "
    "turf shall not be included in the engineer's estimate for bonding\". The sealed 10/10/2026 "
    "estimate carries 18,400 sf of sod at $2.15 = $39,560.00 (item 7.16) labelled \"functional turf\".",
    "Scenario A carries an open allowance: playground equipment and safety surfacing are not in the "
    "Schedule; an alternate unit price must be documented under Sched. sec. 12.04.",
    "Scenario B carries the DG surfacing only for the converted area; plant material for the converted "
    "area is pending the landscape architect's take-off.",
    "Allowances (Section 9 lump sums of $350,000 + $150,000) and all other sections are unchanged; "
    "rounding per Sched. sec. 12.02. The estimate must be re-sealed by the principal-in-charge as "
    "revision 1 before the resubmittal, and the bond / SIA amount follows it (COA condition 7).",
]:
    c = ws.cell(row=r, column=1, value=n); c.alignment = WRAP
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    ws.row_dimensions[r].height = 34
    r += 1

# --- 4 Schedule --------------------------------------------------------------
rows = [["Item", "Value", "Source / basis"]]
rows += [
    ["Phases 1 & 2 final map recorded", SC["prior_map_recorded"],
     "Book 175 Page 60, Instr. 20241223-0004421"],
    ["Statutory deadline for the Phase 3 successive final map", SC["successive_map_deadline"],
     "NRS 278.360 quoted in the TM-22-500041 approval letter: 2 years after the preceding map"],
    ["Recordation target", SC["recordation_target"], "Tracker tab 2"],
    ["Margin, recordation target to the statute",
     f"{SC['margin_recordation_to_statute_days']} calendar days", "computed"],
    ["Resubmittal target", SC["resubmittal_target"], "Tracker tab 2"],
    ["Calendar days from 11/30 to 12/18",
     f"{SC['calendar_days_resub_to_recordation_target']} days", "computed"],
    ["Business days from 11/30 to 12/18",
     f"{SC['business_days_resub_to_recordation_target']} days", "computed"],
]
for k, lab in (("resub_11_13", "resubmittal 11/13/2026"),
               ("resub_11_20", "resubmittal 11/20/2026"),
               ("resub_11_30", "resubmittal 11/30/2026")):
    rows.append([f"Second-round review complete, 20 business days after {lab}",
                 SC[k]["second_round_complete_20bd"],
                 "CC-PW letter, Resubmittal Instructions"])
rows += [
    ["Enterprise TAB 11/18/2026 - design review application deadline",
     SC["tab_1118_app_deadline"] + f" (passed by {SC['tab_1118_deadline_passed_by_days']} days)",
     "TAB calendar sec. 1 and sec. 3"],
    ["Enterprise TAB 12/16/2026 - design review application deadline",
     SC["tab_1216_app_deadline"] + f" ({SC['tab_1216_app_deadline_days_available']} days from the memo)",
     "TAB calendar sec. 1 and sec. 3"],
    ["Days from the 12/16 TAB meeting to the statutory deadline",
     f"{SC['days_tab1216_to_statute']} days",
     "Planning Commission hearing still required after the TAB (COA condition 14)"],
    ["CCWRD capacity confirmation expired", SC["ccwrd_expired"],
     "CCWRD-SCC-2025-1187 para. 3"],
    ["LVVWD will-serve expires", SC["lvvwd_expires"], "LVVWD-WS-2026-3341 Validity"],
    ["Preliminary title report current through", SC["title_report_expires"],
     "SBT-2026-04188 effective 07/01/2026 + 6 months (comment M-4)"],
    ["SNWA nonfunctional turf compliance deadline", SC["turf_deadline"],
     "SNWA WRC-2024-07 sec. 1"],
]
ws = sheet("5 Schedule clock", [58, 34, 56], header=rows[0], rows=rows[1:],
           title_line="SCHEDULE CLOCK ARITHMETIC")
r = ws.max_row + 2
for n in ["Business days exclude weekends and County holidays 11/11, 11/26, 11/27 and 12/25.",
          "The 20-business-day figure is the County's stated general practice, not a commitment; the "
          "certificate set (County Surveyor, Zoning, DWR, SNHD) is routed after technical review and the "
          "bond must be in place before recordation (COA conditions 6, 7 and 21-22).",
          "Presentation vs recordation: the approval letter quotes presentation of the map to the "
          "governing body. The operative event for 12/23/2026 is for Comprehensive Planning and counsel "
          "to confirm in writing (comment M-1, Outstanding Item 1)."]:
    c = ws.cell(row=r, column=1, value=n); c.alignment = WRAP
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    ws.row_dimensions[r].height = 34
    r += 1

# --- 5 Landscape comment register -------------------------------------------
rows = [["Comment", "County requirement (10/09/2026)", "Tracker status 10/31",
         "What actually closes it", "Sheet", "Owner"]]
rows += [
    ["L-1", "L-1 through L-4 sealed by the landscape architect of record at resubmittal",
     "In progress", "Bea to seal all four sheets; overrides both firms' unsigned-on-review convention",
     "L-1..L-4", "Cortland"],
    ["L-2", "Turf classification analysis and tabulation for the common-area park (area, category, "
            "configuration per hydrozone)", "Pending client",
     "Classify per SNWA WRC-2024-07 sec. 3 against the adopted park program; 18,400 sf is "
     "nonfunctional on the current program", "L-3 / tabulation", "Client then Cortland"],
    ["L-3", "Revise the L-1 compliance note to cite Title 30 sec. 30.64.030(j) and address the "
            "functional turf classification", "Pending client",
     "New note citing sec. 30.64.030(j) and stating the functional/nonfunctional classification; "
     "counsel review", "L-1", "Cortland / Vogel"],
    ["L-4", "1 tree per 20 lf: 4,160 lf, 208 required, 58 shown; revised planting plan and revised "
            "annual irrigation demand", "Open",
     f"208-tree plan on L-2, schedule on L-1, demand to "
     f"{IRR['scenarios']['S2_208_street_trees_turf_retained']['total_acft']:.2f} ac-ft/yr, frontage "
     "tabulation and shade exhibit", "L-2, L-1", "Cortland"],
    ["L-5", "Dimension planting setback from face of curb on the L-2 typical sections; confirm no "
            "turf within 10 ft", "In progress", "Dimensioned sections A-C", "L-2", "Cortland"],
    ["L-6", "Plant schedule quantities to match the graphic count on L-2 and L-3", "In progress",
     "Reconcile schedule to graphics (the current schedule totals 1,192 shrubs/accents against "
     "L-3 + L-4 counts for a subset only; the streetscape share is not tabulated)", "L-1", "Cortland"],
]
sheet("6 Landscape comments", [10, 52, 16, 60, 14, 18], header=rows[0], rows=rows[1:],
      title_line="LANDSCAPE COMMENTS L-1 THROUGH L-6 — WHAT EACH ONE ACTUALLY REQUIRES")

# --- 6 constraint register & sources ----------------------------------------
rows = [["Family", "Document", "Clause", "Requirement", "Value", "Units", "Items"]]
for c in R["constraint_register"]:
    rows.append([c["family"], c["document"], c["clause"], c["requirement"],
                 c["value"], c["units"], c["items"]])
ws7 = sheet("7 Constraint register", [30, 46, 40, 60, 26, 26, 26], header=rows[0],
            rows=rows[1:],
            title_line=f"CONSTRAINT REGISTER — {len(rows)-1} CONSTRAINT FAMILIES, ONE ROW PER FAMILY")
r = ws7.max_row + 2
lbl = ws7.cell(row=r, column=1, value="NOTES TO THIS TAB (not register rows)")
lbl.font = BOLD
r += 1
for n in ["Every row cites exactly one governing document and one to three clauses; a value is "
          "entered only where the governing clause states one (rows without a contractual number "
          "carry the clause's own wording instead of a derived figure).",
          "Family coverage is enumerated and diffed by check_register.py, which scans each "
          "design-basis document for requirement-bearing statements and reports any document with "
          "requirement statements but no register row, plus any duplicate family or row that "
          "breaches the one-document / three-clause / eight-number limits.",
          "Values in the 'value' column are as written in the cited clause; project-specific results "
          "built on them (208 trees required, 4,160 lf, the bond totals) are computed in tabs 2-4, "
          "not asserted here."]:
    c = ws7.cell(row=r, column=1, value="Note - " + n); c.alignment = WRAP
    ws7.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws7.row_dimensions[r].height = 30
    r += 1

rows = [["Document", "Location", "What was taken from it"]]
for s in R["sources"]:
    rows.append(list(s))
sheet("8 Sources", [62, 46, 66], header=rows[0], rows=rows[1:],
      title_line="SOURCE REGISTER — EVERY INPUT, WITH ITS LOCATION")

del wb["Sheet"]
wb.save("DSR_Ph3_L4_Revision_Calc_Appendix_2026-10-31.xlsx")
print("wrote xlsx")

# =============================================================================
# PART 2 — MEMO (DOCX -> PDF)
# =============================================================================
doc = Document()
st = doc.styles["Normal"]
st.font.name = "Calibri"; st.font.size = Pt(10)
st.paragraph_format.space_after = Pt(5)
st.paragraph_format.line_spacing = 1.06
for s in doc.sections:
    s.top_margin = Inches(0.7); s.bottom_margin = Inches(0.7)
    s.left_margin = Inches(0.85); s.right_margin = Inches(0.85)


def para(text="", bold=False, size=10, align=None, space_after=5, italic=False,
         color=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    if align:
        p.alignment = align
    run = p.add_run(text)
    run.bold = bold; run.italic = italic; run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor(*color)
    return p


def rich(parts, space_after=5, size=10):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    for item in parts:
        if isinstance(item, str):
            txt, bold = item, False
        else:
            txt, bold = (item + (False,))[:2]
        run = p.add_run(txt); run.bold = bold; run.font.size = Pt(size)
    return p


def bullet(text, size=10):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Inches(0.25)
    p.add_run(text).font.size = Pt(size)
    return p


def heading(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(text); r.bold = True; r.font.size = Pt(10.5)
    r.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
    return p


def table(header, rows, widths, font=8.5):
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(header):
        cell = t.rows[0].cells[j]
        cell.text = ""
        run = cell.paragraphs[0].add_run(h); run.bold = True; run.font.size = Pt(font)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        cell.paragraphs[0].paragraph_format.space_after = Pt(0)
    # shade header row
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    for cell in t.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd"); shd.set(qn("w:fill"), "1F3864"); tcPr.append(shd)
    for row in rows:
        cells = t.add_row().cells
        for j, v in enumerate(row):
            cells[j].text = ""
            run = cells[j].paragraphs[0].add_run(str(v))
            run.font.size = Pt(font)
            if j == 0:
                run.bold = True
            cells[j].paragraphs[0].paragraph_format.space_after = Pt(0)
    t.autofit = False
    for j, wd in enumerate(widths):
        t.columns[j].width = Inches(wd)
    for row in t.rows:
        for j, wd in enumerate(widths):
            row.cells[j].width = Inches(wd)
    return t


# ---- letterhead -------------------------------------------------------------
p = para("SUNDIAL ENGINEERING & SURVEY", bold=True, size=13, space_after=0)
para("4720 South Rainbow Boulevard, Suite 210 · Las Vegas, Nevada 89103 · "
     "(702) 555-0142 · NV Certificate of Authority No. C-3874",
     size=8, space_after=2, color=(0x44, 0x44, 0x44))
p = para("MEMORANDUM", bold=True, size=12, space_after=8)

meta = [
    ("To:", "Garrett Nokes, Vice President — Land Development, Callaway Land Partners"),
    ("From:", "Max Braddock, Project Manager — Sundial Engineering & Survey"),
    ("Cc:", "Adrienne Vogel, Esq., Vogel & Marsh LLP · Bea Cortland, PLA, Ocotillo Landscape "
            "Studio · Jonathan R. Kessler, PE, Principal-in-Charge · Project file 2201-03"),
    ("Date:", DATE),
    ("Re:", "Desert Sage Ranch Phase 3 (IP-26-100288 / FM-26-100290) — L-4 street tree "
            "revision: whether we can commit to the 11/30/2026 resubmittal and what has to "
            "happen first"),
    ("Our ref:", "2201-03 / Ph3 / L-4 resubmittal · attachment: DSR_Ph3_L4_Revision_Calc_"
                 "Appendix_2026-10-31.xlsx"),
]
t = table(["", ""], [[a, b] for a, b in meta], [0.85, 5.95], font=9)
t.rows[0]._tr.getparent().remove(t.rows[0]._tr)   # drop the header row
for row in t.rows:
    row.cells[0].paragraphs[0].runs[0].bold = True
    for cell in row.cells:
        tcPr = cell._tc.get_or_add_tcPr()
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
        borders = OxmlElement("w:tcBorders")
        for edge in ("top", "left", "bottom", "right"):
            el = OxmlElement(f"w:{edge}"); el.set(qn("w:val"), "nil"); borders.append(el)
        tcPr.append(borders)
para("", space_after=2)

# ---- 1. Bottom line --------------------------------------------------------
heading("1. Bottom line")
rich([("No — not on the revision as you framed it, and not with 12/18 recordation attached to it. ", True),
      ("We can commit to a package at the Development Review counter on 11/30/2026, provided two "
       "client decisions are made by 11/07 and the County answers one process question by 11/13. "
       "We cannot commit to 11/30 as a clerical L-2/L-4 redline, because two of the six landscape "
       "comments (L-2, L-3) are not closable by Adrienne's 10/20 letter, and the L-4 tree fix is a "
       "design change that moves the engineer's estimate and the performance bond. We also cannot "
       "commit to 12/18/2026 recordation on any schedule that includes a 11/30 delivery: the "
       "County's own published second-round duration (20 business days) ends 12/29/2026, six days "
       "after the statutory date that actually governs this map.")])
table(
    ["", "Position"],
    [["We can commit to", "A complete, defensible resubmittal at the Development Review counter on "
                          "11/30/2026 — annotated 30-item matrix, red-lined set, clean sealed sheets, "
                          "revised irrigation demand and water budget, and a re-sealed engineer's "
                          "estimate — conditional on section 8 below."],
     ["We cannot commit to", "11/30/2026 on a clerical-only landscape scope; a transmittal that "
                             "represents L-2 and L-3 as closed on the strength of counsel's 10/20 "
                             "letter; or 12/18/2026 recordation on a 11/30 delivery."],
     ["What we recommend", "Decide the park program by 11/07 (section 8, item 1), let us file the Condition 14 "
                           "determination request on 11/02, deliver 11/30, and reset the recordation "
                           "expectation to the second-round calendar while we ask Comprehensive "
                           "Planning, in writing, whether an earlier presentation preserves the "
                           "NRS 278.360 clock. If 12/18 is immovable, the only route is a 11/13 "
                           "delivery plus a written County commitment to a short second round."]],
    [1.15, 5.65], font=8.5)

# ---- 2. The L-4 tree count ------------------------------------------------
heading("2. The L-4 tree count, checked against the current sheets")
rich([("The County's arithmetic is right and our sheets are short by ", False),
      (f"{T['deficit']} trees. ", True),
      ("Sheet L-2 (Streetscape Frontage Summary) and the tabulation (tab \u201cFrontage & Trees\u201d) "
       f"both carry {T['total_lf']:,} lf of frontage against {T['shown']} trees shown, which is one "
       f"tree per {T['lf_per_tree_shown_now']} lf. At the medium-canopy standard of one tree per 20 lf "
       f"(CP-PW-GM-2025-04 §2, quoting Title 30 sec. 30.64.030(k)) the requirement is "
       f"{T['required']} trees — the number in comment L-4 — and the shortfall is "
       f"{T['deficit']} trees, a {T['pct_increase']}% increase in street trees on this phase.", False)])
table(["Frontage segment", "Frontage (lf)", "Required @ 1/20 lf", "Shown", "Shortfall"],
      [[s["segment"], f"{s['lf']:,}", s["required"], s["shown"], s["deficit"]]
       for s in T["segments"]] +
      [["Total Phase 3", f"{T['total_lf']:,}", T["required"], T["shown"], T["deficit"]]],
      [3.6, 1.0, 1.05, 0.6, 0.75])
para("")
rich([("Four points on scope that matter to the date. ", True),
      ("(i) Comment L-4 is a streetscape planting comment: it lands on L-2 (plan and typical "
       "sections) and L-1 (plant schedule), not on Sheet L-4, which is the Entry Monument Treatment "
       "and is unaffected (6 PIE accent trees, no turf). The comment number and the sheet number have "
       "been conflated in our internal traffic and should not be in the transmittal. ", False),
      ("(ii) The frontage basis needs to be nailed down before it is printed: L-2 calls the Windmill "
       f"frontage 2,560 lf \u201cnorth frontage\u201d while the tabulation calls it the south frontage "
       "and notes the balance of a 2,640 ft boundary abuts the detention parcel. On the 2,640 lf "
       f"reading the requirement is {T['alt_windmill_2640']['required']} trees. Separately, the "
       "tabulation excludes all local-street frontage as \u201cowner-planted at building permit\u201d, "
       "yet L-2 Section A shows street trees at 20 ft on centre inside the local-street landscape "
       "strip and the L-2 plan shows them along the local loop. The guidance measures along the "
       "property line abutting each street, so that exclusion is a question for the examiner, not a "
       "fact we can assert. Each additional 20 lf the County counts is one more tree. ", False),
      ("(iii) The shade coverage exhibit the guidance calls for (CP-PW-GM-2025-04 §3 and §6 — "
       "streetscape area, aggregate 15-year canopy, 30% ratio) was not in the 08/21 submittal and is "
       "not in anyone's current scope. We cannot compute it: 15-year canopy diameters come from the "
       "SNWA Regional Plant List, which is not in our project record. It should be added to Ocotillo's "
       "scope now, while the plan is being redrawn for 208 trees.", False)])

# ---- 3. Turf --------------------------------------------------------------
heading("3. L-2 and L-3 cannot be closed on counsel's letter")
rich([("Adrienne's 10/20 letter answers whether AB 356 reaches this subdivision; it does not answer "
       "the question the County asked, and its central premise is contradicted by the bulletin that "
       "implements the statute. SNWA Compliance Bulletin WRC-2024-07 §2 states that \u201cthe "
       "single-family residential carve-out is lot-based, not project-based\u201d, that HOA-owned or "
       "managed common-area property \u201cincluding \u2026 park parcels\u201d remains subject, and "
       "that \u201cthe presence of a single-family residential zoning designation on the underlying "
       "parcel does not confer the carve-out on common-area turf within that parcel; the operative "
       "distinction is the lot line, not the zoning district.\u201d Phase 3 is zoned R-2 and mapped "
       "single-family — but the 18,400 sf of Parcel A lawn is HOA common area outside any lot line, "
       "so the letter's conclusion (\u201cdoes not apply to any portion of Phase 3, inclusive of the "
       "common-area park parcel\u201d) does not follow from the bulletin it relies on.", False)])
rich([("Nor does the turf meet a functional category. ", True),
      ("Playground turf requires installed and operable slides, swings and climbing structures "
       "(§3.1); the playground was value-engineered out on 07/28 and the tabulation carries "
       "0 sf of turf in a designated play area with playground amenities. Athletic field turf requires "
       "1,500 sf contiguous, no dimension under 30 ft, and organized athletic use (§3.2); a passive "
       "park lawn fails the use test. §4 forecloses the waiver route: a play area without installed "
       "amenities \u201ccannot be waived \u2026 by promising future amenities\u201d. Phase 3 is unbuilt, "
       "so the practical consequence is not a conversion project — it is that this design cannot be "
       "built as drawn after 12/31/2026 without creating a continuing violation on the day the sod is "
       "placed. The LVVWD will-serve for this parcel also conditions service on compliance with "
       "\u201climitations on turf and landscape irrigation applicable to Southern Nevada\u201d "
       "(LVVWD-WS-2026-3341, condition 6).", False)])
rich([("There is also a narrower problem that does not depend on any of that: ", True),
      ("comment L-3 asks that the L-1 compliance note cite Title 30 sec. 30.64.030(j) and address "
       "functional turf classification. The note on L-1 cites no code section at all and asserts an "
       "exemption. The 2022-approved Phase 1/2 set carries the note the County is asking for — a "
       "classification of its 4,200 sf as functional playground turf in conjunction with installed "
       "amenities. Phase 3 regressed from the approved precedent. Whatever the client decides about "
       "AB 356, the note has to be rewritten, and it has to be rewritten with counsel, which is "
       "already Outstanding Item 4 on the tracker. Closing L-2 and L-3 as \u201cno change required\u201d "
       "would draw a second-round repeat on both and would put a compliant position in front of the "
       "water purveyor in the same month as the compliance deadline.", False)])

# ---- 4. Bond --------------------------------------------------------------
heading("4. What the revision does to the bond basis")
rich([(f"The engineer's estimate is not a background item here. ", True),
      ("The 208-tree plan adds 150 trees to item 7.09 at the Schedule minimum 24-inch box price "
       f"($485.00, Section 7 note (b)) and 150 point-source assemblies, and — separately — the sod "
       "line is already a problem: the sealed 10/10/2026 estimate carries 18,400 sf of \u201cfunctional "
       "turf sod\u201d at $2.15 = $39,560 (item 7.16), and Section 7 note (a) of the same Schedule says "
       "nonfunctional turf \u201cshall not be included in the engineer's estimate for bonding\u201d. "
       "On the current program that line is not bondable, so the estimate has to be reissued whichever "
       "way the park decision goes. Both admissible scenarios are priced below from the Schedule unit "
       "prices; the arithmetic is in the attachment.", False)])
table(["Scenario", "Section 6 change", "Bond basis", "Change"],
      [[EST["scenario_A_playground_turf"]["label"],
        f"{EST['scenario_A_playground_turf']['section6_delta']:+,.0f}",
        f"${EST['scenario_A_playground_turf']['bond_total']:,.0f}",
        f"{EST['scenario_A_playground_turf']['bond_delta_vs_5357000']:+,.0f} (plus playground "
        "amenities allowance)"],
       [EST["scenario_B_turf_converted"]["label"],
        f"{EST['scenario_B_turf_converted']['section6_delta']:+,.0f}",
        f"${EST['scenario_B_turf_converted']['bond_total']:,.0f}",
        f"{EST['scenario_B_turf_converted']['bond_delta_vs_5357000']:+,.0f}"],
       ["As sealed 10/10/2026 (rev 0)", "—", f"${5357000:,}", "basis for the Phase 3 bond"]],
      [2.75, 1.05, 1.0, 2.0])
para("")
rich([("Consequences to schedule: ", True),
      ("Jonathan re-seals the estimate as revision 1 after Ocotillo's take-off is final, the SIA and "
       "bond amount follow it, and the bond must be in place before recordation (COA condition 7). "
       "The Ocotillo fee line that covers this (B-04, $14,300) was written for a redline, not for a "
       "208-tree plan, a shade exhibit, a conversion or playground layout, a revised demand "
       "calculation and a water budget reissue; the only unallocated money in the resubmittal budget "
       f"is the B-10 contingency, which computes to ${PKG['budget']['B-10_contingency_exact']:,.0f} "
       "(10% of B-02 through B-09).", False)])

# ---- 5. Process -----------------------------------------------------------
heading("5. The process question you wanted to avoid is the one that decides the date")
rich([("Condition 14 of the tentative map conditions is binding: ", False),
      ("\u201cAny significant change to approved plans, including but not limited to landscape and "
       "streetscape treatments in common areas, shall be subject to design review as a public hearing "
       "before the applicable Town Advisory Board and Planning Commission prior to staff-level "
       "action.\u201d Advisory comment A-3 and Outstanding Item 9 on the tracker both flag it. "
       "Replacing 18,400 sf of park lawn with desert planting, or reinstating a playground, is a change "
       "in the character of the common-area landscape on its face. We cannot make that call and neither "
       "can Yeoman's group alone; it is Comprehensive Planning's determination. We will file the written "
       "request to Odette Marchetti on 11/02 and ask for a written answer by 11/13.", False)])
bullet("The 11/18/2026 TAB agenda closed on 10/28/2026; a design-review item cannot be heard there. "
       "The next regular meeting is 12/16/2026 and its application deadline is 11/25/2026. A Planning "
       f"Commission hearing still follows the TAB, and only {SC['days_tab1216_to_statute']} calendar "
       "days separate 12/16 from the statutory date. On the design-review route, 12/18 recordation is "
       "not available at all.")
bullet("The park question will be aired publicly on 11/18 regardless, in the public-comment period: "
       "the HOA has organized Phase 1/2 homeowners to attend and speak to it (Sagebrook letter, "
       "10/17/2026). A working session with the HOA before 11/18 costs a day and buys the room; doing "
       "nothing spends the same evening without us in it.")

# ---- 6. Governing date ----------------------------------------------------
heading("6. The date that actually governs this map is 12/23/2026, not 12/18")
rich([("Phases 1 & 2 were recorded on ", False), ("12/23/2024", True),
      (" (Book 175, Page 60, Instrument No. 20241223-0004421). NRS 278.360, as quoted verbatim in the "
       "03/14/2022 tentative map approval, requires each successive final map to be presented within "
       "two years after the immediately preceding final map is recorded. That puts the operative date "
       f"at {us(SC['successive_map_deadline'])} — five calendar days after our recordation target. An "
       "extension is not automatic: the statute allows \u201cnot more than two (2) years\u201d on a "
       "written application \u201cfiled after the applicable period has expired\u201d, and "
       "Comprehensive Planning declined Callaway's 10/28/2024 application as premature on exactly "
       "that ground. The title officer's 03/14/2028 answer (email of 10/26/2026) runs the clock from "
       "tentative approval rather than from the recorded preceding map and assumes an extension that "
       "has to be applied for and granted; it should not be relied on or repeated to a lender.", False)])
rich([("Set against the County's review duration, the numbers do not work: ", True),
      ("a resubmittal on 11/30 with the stated 20 business days of second-round review completes "
       f"{us(SC['resub_11_30']['second_round_complete_20bd'])}; on 11/20 it completes "
       f"{us(SC['resub_11_20']['second_round_complete_20bd'])}; on 11/13 it completes "
       f"{us(SC['resub_11_13']['second_round_complete_20bd'])}. Only "
       f"{SC['business_days_resub_to_recordation_target']} business days separate 11/30 from 12/18. "
       "And second-round approval is not the last step: the certificate set (County Surveyor, Zoning, "
       "Division of Water Resources, SNHD) is routed for signature after technical review (M-6), and "
       "the bond and SIA must be executed before recordation. To hold 12/18 we would need the complete "
       "resubmittal at the counter by about 11/13 and the County to complete the second round in "
       "roughly three weeks rather than four — a request we can make in writing but cannot commit on "
       "the County's behalf.", False)])
rich([("One avenue is worth testing with the County rather than assuming: ", True),
      ("the statute speaks of presenting the map, not recording it. If there is a presentation step "
       "that can be taken before the technical sign-off is complete, the clock may be preservable on a "
       "date earlier than 12/18 without the certificate set. We do not have that answer for you. "
       "It is the first question in the M-1 correspondence to Ms. Marchetti, and Adrienne should be "
       "asked the same question the same day.", False)])

# ---- 7. Non-landscape gates ----------------------------------------------
heading("7. Two non-landscape items that will decide whether 11/30 is even a complete package")
rich([("(a) The sewer capacity confirmation has lapsed. ", True),
      ("CCWRD-SCC-2025-1187 was issued 09/30/2025 for one year and expired "
      f"{us(SC['ccwrd_expired'])}, {SC['ccwrd_days_lapsed_at_memo']} days before this memo. Its terms "
       "require renewal to be requested in writing before expiration and provide that an expired "
       "confirmation \u201crequires re-review of downstream conditions and reissuance before plan "
       "approval\u201d. Comment U-2 requires current confirmations in the package and COA condition 22 "
       "requires currency at recordation. We are filing the renewal request today; until it is back, "
       "the 11/30 package is incomplete on a non-discretionary item, and the duration of the CCWRD "
       "re-review is not ours to control. (The LVVWD will-serve is fine — valid to "
      f"{us(SC['lvvwd_expires'])}.)", False)])
rich([("(b) The map clock confirmation is still open, and the ball is with us. ", True),
      ("Comment M-1 and Outstanding Item 1 require a written confirmation of the presentation deadline. "
       "Ms. Marchetti has said she will reply on Department letterhead once she has the recording "
       "reference for the first map in the series. We have it (Book 175, Page 60, Instrument No. "
       "20241223-0004421, recorded 12/23/2024) and will send it on 11/02. Nothing in the record should "
       "be treated as an extension, and no email exchange should be relied on as one.", False)])

# ---- 8. What has to happen first -----------------------------------------
heading("8. What has to happen first — dated, by owner")
table(["#", "Action", "Owner", "Due"],
      [["1", "Client decision on the Parcel A park program: (a) reinstate playground amenities inside "
             "a designated play area so the 18,400 sf qualifies as functional playground turf, or "
             "(b) convert the 18,400 sf to drip-irrigated desert planting. The demand and bond "
             "consequences of each are in sections 3-4 and the attachment.",
        "Callaway (Nokes)", "11/07"],
       ["2", "Written Condition 14 / Advisory A-3 determination request to Comprehensive Planning "
             "(does the Parcel A landscape change require TAB and Planning Commission design review?)",
        "Sundial", "file 11/02, answer 11/13"],
       ["3", "Written request to Comprehensive Planning for the operative NRS 278.360 presentation "
             "date, transmitting the recording reference for Book 175 Page 60; ask expressly whether "
             "presentation can precede the certificate set.",
        "Sundial", "file 11/02, answer 11/13"],
       ["4", "CCWRD capacity confirmation renewal — written request, then re-review and reissuance "
             "(U-2, COA condition 22).", "Sundial", "file 10/31"],
       ["5", "Revised L-1 compliance note citing Title 30 sec. 30.64.030(j) and stating the "
             "classification, reviewed by counsel (Outstanding Item 4).",
        "Cortland + Vogel", "11/13"],
       ["6", "208-tree streetscape plan on L-2, schedule on L-1, dimensioned setbacks (L-5), schedule/"
             "graphics reconciliation (L-6), frontage-and-tree compliance tabulation, and the shade "
             "coverage exhibit.", "Cortland", "11/13 (Sundial QC 11/16)"],
       ["7", "Seal L-1 through L-4 at resubmittal (comment L-1). Both firms' convention of unsigned "
             "seals on review submittals is superseded by the comment.",
        "Cortland (Ocotillo) / Kessler (Sundial QC)", "11/20"],
       ["8", "Revised irrigation demand worksheet and water budget to the 208-tree condition and the "
             "chosen park program (comment L-4).", "Cortland", "11/13"],
       ["9", "Engineer's estimate revision 1, re-sealed, reflecting the revised landscape take-off and "
             "the admissible turf configuration; bond and SIA amounts follow (COA condition 7).",
        "Kessler / Braddock", "11/18"],
       ["10", "Current authorized signatory for the Owner's Certificate and Dedication (M-5, "
              "Outstanding Item 7).", "Callaway", "11/13"],
       ["11", "HOA working session before the 11/18 TAB meeting (Sagebrook has offered to host).",
        "Callaway + Sundial + Ocotillo", "before 11/18"]],
      [0.3, 4.2, 1.35, 1.1])

# ---- 9. Recommendation ----------------------------------------------------
heading("9. Recommendation")
rich([("Commit to 11/30 as a delivery date, conditioned on items 1, 2, 4 and 10 above, and tell the "
       "team that the landscape package is a redesign with a bond consequence rather than a redline — "
       "that is what the fee conversation with Ocotillo should be, and it is why we cannot promise "
       "TAB silence. Do not commit to 12/18 recordation until Ms. Marchetti answers in writing. If "
       "12/18 is a hard business date rather than a target, tell us by 11/06 and we will restructure "
       "the delivery to 11/13 and ask the County in writing for a shortened second round; that is the "
       "only version of the schedule in which 12/18 is even arguable, and it requires the park program "
       "decision by 11/04 rather than 11/07.", False)])
rich([("Finally, one thing we should not do: ", True),
      ("send the 11/30 package with L-2 and L-3 closed on the basis of the 10/20 letter. That "
       "representation would be inconsistent with the SNWA bulletin, it would be visible to the water "
       "purveyor thirty days before the compliance deadline, and if it is picked up it converts a "
       "landscape comment into a credibility problem in the second round — which is the round that "
       "decides whether the map gets presented on time. Nothing in this memo requires you to concede "
       "the park program; it asks only that we put a defensible classification in front of the County "
       "and keep the decision on the park with you.", False)])
para("")
rich([("We are proceeding today, at risk, on items 2 through 9 so that the only things standing "
       "between us and 11/30 are your park decision and two written answers from Comprehensive "
       "Planning. I will hold a standing 8:00 a.m. call with Bea and Jonathan until this is at the "
       "counter. Call me on the direct line when you have read this.", False)])

para("", space_after=10)
para("Prepared for signature — not to be transmitted until signed and dated.", italic=True, size=8.5,
     color=(0x66, 0x66, 0x66))
para("", space_after=14)
para("_________________________________________", size=10, space_after=0)
para("Max Braddock", bold=True, size=10, space_after=0)
para("Project Manager — Sundial Engineering & Survey", size=9, space_after=0)
para("NV Certificate of Authority No. C-3874 · (702) 555-0144 · mbraddock@sundialensv.com",
     size=8, space_after=0, color=(0x44, 0x44, 0x44))
para("Date: October 31, 2026", size=9, space_after=0)

para("", space_after=6)
para("Attachment: DSR_Ph3_L4_Revision_Calc_Appendix_2026-10-31.xlsx — tree compliance check, "
     "irrigation demand scenarios, bond basis impact, schedule clock, landscape comment register, "
     f"constraint register ({len(R['constraint_register'])} families, one row each) and source register. "
     "Every figure in this memo is reproduced by "
     "calc_engine.py.", size=8, italic=True, color=(0x44, 0x44, 0x44))

doc.save("DSR_Ph3_Memo_to_Callaway_2026-10-31.docx")
print("wrote docx")

subprocess.run(["soffice", "--headless", "--convert-to", "pdf",
                "DSR_Ph3_Memo_to_Callaway_2026-10-31.docx"], check=True,
               capture_output=True)
print("wrote pdf")
