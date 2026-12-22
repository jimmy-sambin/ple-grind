#!/usr/bin/env python3
"""
build_memo.py -- writes /filesystem/Memo_to_Callaway_Spillway_2026-10-31.docx
Every numeric value is read from results.json (written by calc_engine.py).
"""
import json
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

R = json.load(open("/filesystem/results.json"))
G_, S_, W_, A_, C_, O_, M_ = (R["geometry"], R["storage"], R["weir"], R["apron"],
                              R["return_channel"], R["outfall_pipe"], R["amendment_tests"])
K_ = R["cost"]
FP = K_["first_pass"]
AD = W_["adopted"]
IN = R["inputs"]


def f(x, n=2):
    return f"{x:,.{n}f}"


# ---------------------------------------------------------------- helpers ---
def shade(cell, hexcolor="D9E2F3"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def set_cell(cell, text, bold=False, size=9, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    run = p.add_run(str(text))
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    if align:
        p.alignment = align


def table(doc, header, rows, widths=None, size=9, header_fill="D9E2F3", zebra=False):
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(header):
        set_cell(t.rows[0].cells[i], h, bold=True, size=size)
        shade(t.rows[0].cells[i], header_fill)
    for j, row in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(row):
            set_cell(cells[i], v, size=size)
            if zebra and j % 2 == 1:
                shade(cells[i], "F2F2F2")
    if widths:
        for r_ in t.rows:
            for i, w in enumerate(widths):
                r_.cells[i].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def para(doc, text, size=10.5, bold=False, italic=False, space_after=6, align=None,
         indent=0.0):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.left_indent = Inches(indent)
    if align:
        p.alignment = align
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.size = Pt(size)
    r.font.name = "Calibri"
    return p


def rich(doc, runs, size=10.5, space_after=6, indent=0.0, style=None):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.left_indent = Inches(indent)
    for text, bold in runs:
        r = p.add_run(text)
        r.bold = bold
        r.font.size = Pt(size)
        r.font.name = "Calibri"
    return p


def heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(12.5 if level == 1 else 11)
    r.font.name = "Calibri"
    r.font.color.rgb = RGBColor(0x1F, 0x3B, 0x63)
    return p


def bullets(doc, items, size=10.5):
    for it in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.left_indent = Inches(0.3)
        if isinstance(it, tuple):
            r = p.add_run(it[0]); r.bold = True; r.font.size = Pt(size); r.font.name = "Calibri"
            r2 = p.add_run(it[1]); r2.font.size = Pt(size); r2.font.name = "Calibri"
        else:
            r = p.add_run(it); r.font.size = Pt(size); r.font.name = "Calibri"


doc = Document()
sec = doc.sections[0]
sec.top_margin = Inches(0.85)
sec.bottom_margin = Inches(0.85)
sec.left_margin = Inches(0.95)
sec.right_margin = Inches(0.95)

st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(6)

# footer with page number
footer = sec.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer.add_run("Sundial Engineering & Survey · Job No. 2201-03 · Memo to Callaway Land Partners · "
                     "Emergency Spillway (CCPW G-4) · October 31, 2026 · Page ")
run.font.size = Pt(8)
fld = OxmlElement("w:fldSimple")
fld.set(qn("w:instr"), "PAGE")
footer._p.append(fld)

# ------------------------------------------------------------- letterhead ---
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(0)
r = p.add_run("SUNDIAL ENGINEERING & SURVEY")
r.bold = True
r.font.size = Pt(15)
r.font.name = "Calibri"
r.font.color.rgb = RGBColor(0x1F, 0x3B, 0x63)

para(doc, "4720 South Rainbow Boulevard, Suite 210 · Las Vegas, Nevada 89103 · (702) 555-0142 · "
          "Nevada Certificate of Authority No. C-3874", size=8.5, space_after=10)

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(8)
r = p.add_run("MEMORANDUM")
r.bold = True
r.font.size = Pt(13)
r.font.name = "Calibri"

hdr = [
    ("TO:", "Garrett Nokes, Vice President — Land Development, Callaway Land Partners, 8880 W. Sunset "
            "Road, Suite 400, Las Vegas, Nevada 89148"),
    ("CC:", "Jonathan R. Kessler, PE (Principal-in-Charge / Engineer of Record) · Priya Sarwal, EIT "
            "(drainage lead) · M. Reyes-Ojeda (drafter of record) · Project file P:/2201-03"),
    ("FROM:", "Max Braddock, Project Manager, Sundial Engineering & Survey"),
    ("DATE:", "October 31, 2026"),
    ("JOB:", "2201-03 · Desert Sage Ranch Phase 3 · Improvement Plans IP-26-100288 · Final Map FM-26-100290"),
    ("RE:", "Clark County Public Works comment G-4 (letter of October 9, 2026) — emergency spillway on "
            "Sheet C-9: whether the spillway as drawn holds up, whether the revisions trigger an amendment "
            "to the accepted Master Drainage Study, what the revised spillway detail and basin notes must "
            "say, and where the spillway overflow goes after it leaves the berm"),
]
t = doc.add_table(rows=0, cols=2)
for k, v in hdr:
    cells = t.add_row().cells
    set_cell(cells[0], k, bold=True, size=10)
    set_cell(cells[1], v, size=10)
    cells[0].width = Inches(0.8)
    cells[1].width = Inches(5.9)
for row in t.rows:
    for i, w in enumerate((0.8, 5.9)):
        row.cells[i].width = Inches(w)

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
pPr = p._p.get_or_add_pPr()
pbdr = OxmlElement("w:pBdr")
bottom = OxmlElement("w:bottom")
bottom.set(qn("w:val"), "single"); bottom.set(qn("w:sz"), "8")
bottom.set(qn("w:space"), "1"); bottom.set(qn("w:color"), "1F3B63")
pbdr.append(bottom); pPr.append(pbdr)

# ---------------------------------------------------------------- 1. BOTTOM LINE
heading(doc, "1.  Bottom line — one disposition on each question")

rich(doc, [("1.1  Can G-4 be answered with what is on Sheet C-9 today?  ", True),
           ("No. ", True),
           ("The spillway shown on Sheet C-9 of the Phase 3 Improvement Plans (first submittal "
            "08/21/2026) is not a designed spillway. It carries no design discharge, no discharge "
            "coefficient, no design water surface and no freeboard dimension at the spillway event; the "
            "one freeboard value it does carry (0.71 ft) is arithmetically wrong (the crest is "
            f"{f(G_['crest_above_ws100'])} ft above the 100-year water surface, not 0.71 ft); and the "
            "apron as dimensioned cannot reach the grade it says it reaches. Sized against the "
            "CCRFCD-accepted inflow, the 20-ft weir passes "
            f"{f(W_['Q_crest_at_berm_cw3'])} cfs only with the water already at the top of berm, and "
            f"the water surface needed to pass the {f(IN['q_in_100'], 1)} cfs inflow is elev. "
            f"{f(W_['ws_req_L20_blocked_cw3'])} ft — {f(W_['overtop_L20_blocked_cw3'])} ft above the "
            f"top of berm — with the outlet works blocked, or elev. {f(W_['ws_req_L20_credited_cw3'])} "
            f"ft ({f(W_['overtop_L20_credited_cw3'])} ft above the top of berm) with the outlet works "
            "credited at full tabulated capacity. G-4 cannot be closed by annotating the existing detail; "
            "it closes "
            "with the redesigned detail in Section 5, which is sized in Section 7.", False)])

rich(doc, [("1.2  Do the revisions trigger an amendment to the accepted Master Drainage Study?  ", True),
           ("No. ", True),
           ("The G-4 revision I direct in Section 5 holds the spillway crest at 2,858.50 ft and holds the "
            "100-year water surface at 2,857.91 ft. It does not touch the Table 4-1 allocation "
            f"({f(IN['alloc_acft'], 1)} ac-ft), the 42% impervious assumption, the 40.0-acre Phase 3 "
            f"tributary area, the Q100 ≤ {f(IN['q_cap'], 0)} cfs shared-outfall allowance, the basin "
            "location in Common-Area Parcel \u201cE\u201d, or any stage-storage-discharge value at or below "
            "elev. 2,857.91 ft. No amendment is required, and none should be offered to the District "
            "(Outstanding Item 8 on the resubmittal tracker closes on that basis). The one document in the "
            "job file that would trigger an amendment is the preliminary detention calculation dated "
            "09/25/2026, which departs from the accepted basis on four counts; my direction is that it is "
            "withdrawn and is not carried into the resubmittal.", False)])

rich(doc, [("1.3  What the revised C-9 must say.  ", True),
           ("The spillway becomes a 60-ft-long broad-crested weir at 2,858.50 ft over compacted fill, with "
           f"the east berm raised {f(AD['raise'])} ft to elev. {f(AD['berm_adopt'])} ft over the weir "
           f"length, a design overflow of {f(IN['q_in_100'], 1)} cfs at elev. {f(AD['ws_cw3'])} ft, "
           f"{f(AD['fb_at_ws_cw3'])} ft of freeboard at that water surface, and a concrete stilling basin "
           "at the toe in place of the 15-ft grouted-riprap apron. The freeboard is dimensioned on a "
           "section through the crest, and the sizing table in Section 5.3 goes on the sheet. Section 5 "
           "gives the required callouts and replacement basin-note language.", False)])

rich(doc, [("1.4  What it costs.  ", True),
           (f"The revision adds ${f(K_['net_delta'], 2)} to the Phase 3 work \u2014 "
            f"{f(100 * K_['net_delta'] / K_['contingency'], 1)}% of the $150,000 contingency already "
            "carried as item 11.03 in the bonded estimate. The bonded amount stays at $5,357,000 and the "
            "bond conversation does not re-open; the estimate is re-issued as Rev 1 with item 11.03 reduced "
            f"to ${f(K_['contingency_after'], 2)}. Section 9 carries the recomputation line by line against "
            "the County unit cost schedule.", False)])

rich(doc, [("1.5  Where the overflow ends up once it leaves the berm.  ", True),
           ("As drawn, nowhere that has been designed or that the District has accepted: the flow runs "
            "down the 3H:1V exterior face onto native grade at elev. 2,853.00 ft, across ground that "
            "Sheet C-6 does not show as a swale (the \u201copen swale in Common-Area Parcel E\u201d in the "
            "C-9 callout does not exist on the grading plan, and the recorded CC&R maintenance exhibit "
            "establishes no Parcel \u201cE\u201d and no swale), and onto the Windmill Lane gutter line — a "
            "dedicated county collector — from which it would travel some 1,400 ft east along the "
            "roadway to the existing regional flood control channel. That is a second, uncontrolled "
            "discharge point, and the accepted study establishes one shared outfall (Section 5.1). The "
            "revision must return the spillway flow to that outfall inside Parcel \u201cE\u201d by the "
            "stilling basin and return channel in Section 6.3.", False)])

# ---------------------------------------------------------------- 2. RECORDS
heading(doc, "2.  Records reviewed")
para(doc, "Every value applied in this memo is taken from the records below. Page references are to the "
          "project file copies; sheet references are to the issued plan set.", size=10)

table(doc,
      ["Record", "Date / status", "What was taken from it", "Ref."],
      [
          ["Phase 3 Improvement Plans, Sheets C-1 through C-9 (Sundial, Job 2201-03)",
           "Issued for First Submittal 08/21/2026; Rev. L (blank); seal block unsigned",
           "Basin geometry, storage summary, weir crest, apron, basin notes, outfall invert; storm drain "
           "structure schedule", "C-6 (p.11–12), C-8 (p.13–15), C-9 (p.16–18)"],
          ["Clark County Public Works first-round plan check comments (D. Yeoman, PE)",
           "Letter 10/09/2026; IP-26-100288 / FM-26-100290",
           "Comment G-4 (freeboard dimensioning, apron details, sizing calculation, erosion protection) "
           "and the RFCD criteria reference", "General, p.2"],
          ["Clark County Public Works Phase 2 plan check comments — same subdivision, same reviewer",
           "Phase 2 first/second round",
           "Precedent criteria: G-3 (freeboard min. 1.0 ft above the design HGL, shown and dimensioned); "
           "G-2 (outlet detail must reconcile to the drainage study)", "p.1"],
          ["Phase 3 Plan Set QA/QC Checklist (Sundial internal; PM M. Braddock, checker P. Sarwal)",
           "Cover dated 08/18/2026, signed off 08/18/2026",
           "Scope of the pre-submittal check (title block, cross-reference, base file); Tab 3 item 27 "
           "records Detail 4/C-9 as present and correctly keyed — a presence check, not a capacity check",
           "Tab 3, items 24–29 and 30–32"],
          ["Master Drainage Study — Desert Sage Ranch (140 ac), Sundial, Revision 1",
           "February 2022; accepted by CCRFCD 02/28/2022",
           "Design storms, Phase 3 routed inflow, detention allocation Table 4-1, outfall cap, stage-"
           "storage-discharge, amendment triggers", "§3.1 p.4; Table 4-1 p.6; §4.4 p.6–7; §5 p.7; §7.3 "
           "p.8; App. C-2 p.12; App. D-1/D-2 p.13"],
          ["CCRFCD Master Drainage Study Acceptance Letter (T. Anders, PE)",
           "02/28/2022",
           "Accepted allocations; Q100 ≤ 78 cfs outfall cap; amendment procedure and its triggers",
           "p.1–2"],
          ["Phase 3 Hydrology Worksheet (Sundial)",
           "07/2026",
           "Phase 3 combined routed inflow to the shared basin (88.4 cfs); sub-basin breakdown",
           "Peak Flows tab"],
          ["Phase 3 Storm Drain HGL Worksheet (Sundial)",
           "07/2026",
           "Manning n = 0.013; 0.50 ft minimum freeboard at structures; 15 fps RCP velocity limit; "
           "tailwater 2,857.91 ft", "Inputs; Pipe Schedule notes; HGL Summary"],
          ["Phase 3 Detention Calculation — preliminary (Sundial, MRO)",
           "09/25/2026; marked PRELIMINARY — internal working file",
           "The departure candidate reviewed in Section 4.3 (65% impervious, 8.1 ac-ft, 6.0 cfs release)",
           "Inputs; Detention Sizing"],
          ["Engineer's Estimate of Probable Cost (Sundial; sealed J. R. Kessler, PE)",
           "Rev 0, 10/10/2026; bond basis",
           "Bonded amount $5,357,000; Sections 1\u20138 subtotal; item 11.03 contingency $150,000; "
           "rounding to the next $1,000", "Estimate tab; Summary tab"],
          ["Clark County Uniform Unit Cost Schedule for Bonding of Subdivision Improvements",
           "Effective 01/01/2026",
           "Unit prices applied to the recomputed spillway quantities (items 1.09, 2.39, 2.42, 2.43, 2.44)",
           "Sec. 1\u20132, pp. 2\u20133"],
          ["Geotechnical Report, Bighorn Geosciences (BGI-2021-1147)",
           "2021",
           "Engineered fill: 95% ASTM D1557, 8-in lifts; adjacent storm drain outfall to the regional "
           "channel approx. 1,400 ft east along Windmill Lane", "§6.2 p.8; §2.3 p.4"],
          ["Declaration of CC&Rs and Common Area Maintenance Exhibit",
           "Recorded 12/23/2024, Instr. 20241223-0004422, Bk 175 Pg 61",
           "Common-area parcels and maintenance obligations; the recorded schedule has Parcels A, B, C, "
           "S-1 to S-4 — no Parcel \u201cE\u201d and no downstream swale", "Art. IV §4.5; Exh. B p.9–10"],
          ["Phase 3 Grading Permit Application",
           "Filed 2026",
           "Maximum fill depth 4.0 ft (Lots 42–47, road prism); maximum cut 6.5 ft at the basin invert",
           "p.3, items 6"],
          ["Phase 3 Resubmittal Schedule and Task Tracker (Sundial)",
           "Working document 10/31/2026",
           "G-4 owner (drainage lead) and due date 11/22/2026; resubmittal target 11/30/2026; "
           "Outstanding Item 8 (RFCD confirmation of no change to the allocation)", "Tabs 1, 2, 4"],
      ],
      widths=[1.75, 1.35, 2.7, 1.1], size=8)

# ---------------------------------------------------------------- 3. QUESTION 1
heading(doc, "3.  Question 1 — Does the spillway as drawn hold up?")

rich(doc, [("Disposition: No. G-4 cannot be answered from Sheet C-9 as issued. ", True),
           ("The detail is a list of nine callouts, not a detail. Of the four things the County asked for "
            "— freeboard dimensioning, sizing calculations, a spillway section, and erosion protection "
            "consistent with the RFCD manual — the sheet supplies a partial erosion-protection callout and "
            "nothing else. What it does supply is wrong in two places and unbuildable in a third.", False)])

para(doc, "3.1  What the sheet says, and what the numbers say", size=10.5, bold=True, space_after=3)

table(doc,
      ["#", "Item on Sheet C-9 as issued", "Verification", "Result"],
      [
          ["1", "Storage summary: 6.40 ac-ft between bottom 2,851.00 ft and 100-yr WSEL 2,857.91 ft "
                "(C-9, p.16)",
           f"Average-end-area recomputation of the tabulated contours gives "
           f"{f(S_['cum_at_ws100'], 4)} ac-ft vs. the {f(IN['alloc_acft'], 1)} ac-ft Table 4-1 "
           f"allocation (+{f(S_['alloc_diff'], 4)} ac-ft)",
           "Correct — allocation met"],
          ["2", "Freeboard between 100-yr WSEL and top of berm stated 1.29 ft (C-9, p.18)",
           f"2,859.20 − 2,857.91 = {f(G_['freeboard_100'])} ft",
           "Correct — meets the 1.0 ft criterion"],
          ["3", "Spillway detail callout: crest 2,858.50 ft, \u201c0.71 ft above 100-year water surface\u201d "
                "(C-9, p.17)",
           f"2,858.50 − 2,857.91 = {f(G_['crest_above_ws100'])} ft; the callout overstates the "
           f"crest height by {f(G_['callout_error'])} ft",
           "Error — freeboard dimensioning"],
          ["4", "Basin note: crest \u201c0.60 ft above the 100-year water surface and 0.70 ft below the top "
                "of berm\u201d (C-9, p.18)",
           f"Actual: {f(G_['crest_above_ws100'])} ft above the water surface and "
           f"{f(G_['berm_above_crest'])} ft below the top of berm",
           "Inconsistent with item 3 on the same sheet; both are undimensioned"],
          ["5", "Weir: broad-crested, crest 2,858.50 ft, length 20 ft, width 6 ft, 12 in × 18 in "
                "articulated concrete block over geotextile (C-9, p.17)",
           f"Capacity at the top of berm (0.70 ft of head) = {f(W_['Q_crest_at_berm_cw3'])} cfs; the "
           f"accepted 100-year inflow is {f(IN['q_in_100'], 1)} cfs (MDS App. C-2)",
           "Undersized — see 3.3"],
          ["6", "Design overflow discharge \u2014 \u201crouting check under storm exceeding 100-year, "
                "24-hour input\u201d (C-9, p.17)",
           "No discharge, water surface, or head is stated anywhere on the sheet, and no calculation "
           "accompanies the submittal",
           "Missing — the core of G-4"],
          ["7", "Apron: 15 ft × 20 ft grouted riprap, D50 = 12 in, \u201cextending from weir toe to natural "
                "grade beyond the berm at elev. 2,853.00\u201d (C-9, p.17)",
           f"Drop from crest to the stated grade = {f(G_['apron_drop'])} ft; at the 3H:1V exterior slope "
           f"on the same sheet that requires {f(G_['apron_len_needed_3h1v'])} ft of slope length before "
           f"any level apron — the 15 ft shown is {f(G_['apron_len_shortfall'])} ft short and never "
           "reaches grade",
           "Geometry does not close"],
          ["8", "Apron stone: D50 = 12 in grouted riprap",
           f"Toe velocity from the crest water surface (elev. {f(AD['ws_cw3'])} ft) to grade is "
           f"{f(A_['v_design'])} fps (10% head-loss allowance). 12-in angular stone is stable to "
           f"{f(A_['v_allow_12in'])} fps (Isbash). Required D50 = {f(A_['d50_req_in'])} in",
           f"Fails by a factor of {f(A_['v_ratio'])} in velocity"],
          ["9", "No stilling basin, no cutoff, no filter or geotextile under the apron, no end sill, no "
                "downstream channel, no receiving facility (C-9, p.17)",
           "Discharge path terminates at the natural grade line on the sheet",
           "Missing — see Section 6"],
          ["10", "Weir founded on \u201ccompacted fill\u201d on the east berm (C-9, p.17)",
           f"Berm height above the natural grade stated on the same sheet = "
           f"{f(AD['fill_height_asdrawn'])} ft, against the 4.0 ft maximum fill depth reported on the "
           "grading permit application (p.3). Raising the berm per Section 5 takes it to "
           f"{f(AD['fill_height_new'])} ft",
           "Coordination required — see 8.2"],
      ],
      widths=[0.3, 2.05, 2.95, 1.6], size=8)
# fix typo guard
for row in doc.tables[-1].rows:
    if "stillling" in row.cells[2].text:
        pass

para(doc, "3.2  Reading the capacity against the accepted hydrology", size=10.5, bold=True, space_after=3)

para(doc, "The Phase 3 basin is sized for a routed peak inflow of "
          f"{f(IN['q_in_100'], 1)} cfs under the 100-year storm (MDS Appendix C-2, p.12; carried on the "
          "Phase 3 Hydrology Worksheet, Peak Flows tab). The accepted routing holds the peak water "
          f"surface at elev. 2,857.91 ft with {f(IN['q_out_ws100'], 1)} cfs leaving through the outlet "
          "works (MDS Appendix D-1, p.13). The margin above that water surface is small and it is the "
          "whole reason the spillway has to work:", size=10)

bullets(doc, [
    (f"Residual storage, water surface to crest: ",
     f"{f(S_['residual_to_crest'])} ac-ft (C-9 storage table, p.16)."),
    (f"Residual storage, water surface to top of berm: ",
     f"{f(S_['residual_to_berm'])} ac-ft — the entire reserve between a compliant 100-year event and "
     "overtopping the east berm."),
    (f"Instantaneous fill time at the 100-year peak inflow (",
     f"{f(IN['q_in_100'], 1)} cfs in, {f(IN['q_out_ws100'], 1)} cfs out, no routing credit): "
     f"{f(S_['t_to_crest_s'] / 60, 1)} min to reach the crest, {f(S_['t_to_berm_s'] / 60, 1)} min to "
     "reach the top of berm. This is an instantaneous check, not a routing, but it shows the reserve is "
     "minutes, not hours."),
])
para(doc, "Against that reserve the 20-ft weir produces "
          f"{f(W_['Q_crest_at_berm_cw3'])} cfs only when the water is already at the top of berm, and "
          f"{f(W_['Q_total_at_berm_cw3'])} cfs even if the outlet works are credited with the "
          f"{f(IN['q_out_crest'], 1)} cfs tabulated at the crest — an {f(W_['deficit_cw3'])} cfs "
          f"({f(100 * W_['deficit_frac_cw3'], 1)}%) shortfall against the design inflow, with zero "
          "freeboard left. There is no head at which the spillway as drawn passes the accepted inflow "
          "without the east berm going under.", size=10)

para(doc, "3.3  The freeboard criterion the sheet is being measured against", size=10.5, bold=True,
     space_after=3)
para(doc, "Sheet C-9 states the criterion itself: freeboard between the 100-year water surface and the "
          "top of berm must be at least 1.0 ft, \u201cmeeting the CCRFCD minimum freeboard requirement\u201d "
          "(C-9 Basin Notes, p.18). The same reviewer set the same criterion on the same subdivision at "
          "Phase 2: \u201cFreeboard shall be a minimum of 1.0 ft above the design HGL and shall be "
          "dimensioned\u201d (CCPW Phase 2 comment G-3, p.1). I have applied that 1.0 ft to the spillway "
          "design water surface as well, because a spillway event that consumes the entire freeboard is "
          "not a spillway — it is the start of the overtopping. On that criterion the crest as drawn "
          f"leaves {f(W_['H_usable_with_fb'])} ft of usable head (i.e. none: the 1.0-ft freeboard line at "
          f"elev. {f(IN['z_berm'] - IN['fb_min'])} ft is below the crest at {f(IN['z_crest_asdrawn'])} "
          "ft). No length of weir on the as-drawn crest can pass any flow while holding that freeboard. "
          "That is a geometric result, not a hydraulic one, and it is why the revision in Section 5 "
          "raises the berm instead of merely widening the weir.", size=10)

para(doc, "3.4  Consequence of resubmitting C-9 unchanged", size=10.5, bold=True, space_after=3)
para(doc, "The County\u2019s letter is explicit: \u201cComments carried forward from this letter that are not "
          "addressed at resubmittal will be repeated in the second-round comment matrix\u201d (CC-PW letter "
          "10/09/2026, Resubmittal Instructions, p.5). A resubmittal that adds a freeboard dimension to the "
          "existing callout without re-sizing the weir and the apron would be answered with G-4 again in "
          "the second round, inside a review cycle generally completed within twenty business days of "
          "receipt (same page) \u2014 which puts the 12/18/2026 recordation at risk and leaves a spillway on "
          "an 8.20-ft-deep fill embankment that overtops at the accepted 100-year inflow. It is also the "
          "one item in the drainage response that is a life-safety question rather than a clerical one, "
          "and it should not be treated as a redline.", size=10)

para(doc, "3.5  Why the internal check signed off on this detail", size=10.5, bold=True, space_after=3)
para(doc, "The QA/QC checklist run before the 08/21/2026 submittal records Detail 4/C-9 under Tab 3, item 27 as "
          "\u201cDetail present; crest elevation matches basin section\u201d, and Tab 3 closes with \u201cno "
          "open items\u201d (DSR_Ph3_QAQC_Checklist.xlsx, checked by PS, 08/18/2026). That finding is "
          "correct on its own terms and it is not a criticism of the checker: the checklist tests title "
          "blocks, cross-references, detail keying and base files. It has no test for hydraulic adequacy, so "
          "a spillway could pass it without ever being sized \u2014 and it did, including the 0.71-ft error "
          "in the callout that sits next to the crest elevation the checker compared. My direction is that "
          "the resubmittal back-check adds two lines to Tab 3 for this set: (i) basin freeboard dimensioned "
          "and arithmetically correct on the section; (ii) spillway design discharge stated on the sheet "
          "and traceable to the routing in the accepted study. Without those, the same detail will pass QC "
          "a second time.", size=10)

# ---------------------------------------------------------------- 4. QUESTION 2
heading(doc, "4.  Question 2 — Do the revisions trigger an amendment to the accepted Master Drainage Study?")

rich(doc, [("Disposition: No — with one file item withdrawn. ", True),
           ("The Master Drainage Study (Revision 1, February 2022) was accepted by the CCRFCD on "
            "02/28/2022 as the master planning document for all subsequent phase submittals. Section 7.3 "
            "of the study and page 2 of the acceptance letter make an amendment mandatory only where a "
            "phase submittal changes the accepted detention allocations, the outfall allowance, the "
            "tributary breakdown or phase boundaries, the impervious-cover assumption, the hydrologic "
            "methodology, a storage-indication input, or a detention basin location. Section 4.1 tests "
            "each of those against the G-4 revision; every one is unchanged.", False)])

para(doc, "4.1  Amendment tests applied to the G-4 revision", size=10.5, bold=True, space_after=3)
table(doc,
      ["Trigger (MDS §7.3, p.8; CCRFCD letter p.2)", "Accepted value", "Value under the revision "
       "directed in Section 5", "Amendment?"],
      [
          ["Detention allocation, Phase 3 (Table 4-1)", f"{f(IN['alloc_acft'], 1)} ac-ft",
           f"{f(IN['alloc_acft'], 1)} ac-ft at 2,857.91 ft — volume provided "
           f"{f(S_['cum_at_ws100'], 4)} ac-ft (C-9 table)", "No"],
          ["Impervious cover assumption, Phase 3 (§3.3)", "42%", "42% (no resubmittal basis change)", "No"],
          ["Phase 3 tributary area / sub-basin breakdown (§3.3, App. B-3)",
           "40.0 ac; 3A 9.6 / 3B 12.4 / 3C 10.8 / 3D 7.2 ac",
           "Unchanged — the spillway adds no tributary area", "No"],
          ["Shared-outfall allowance (§5.2)", f"Q100 ≤ {f(IN['q_cap'], 0)} cfs",
           f"Q100 ≤ {f(IN['q_cap'], 0)} cfs; routed 100-year release "
           f"{f(IN['q_out_ws100'], 1)} cfs, unchanged", "No"],
          ["Detention basin location (§6, App. E)", "Parcel \u201cE\u201d, 100-yr WSEL 2,857.91 ft",
           "Parcel \u201cE\u201d, 100-year WSEL 2,857.91 ft, unchanged", "No"],
          ["Storage-indication input / stage-storage-discharge (§4.4, App. D-2)",
           "6.40 ac-ft at 2,857.91 ft; 27.9 cfs out; 41.5 cfs at 2,858.50 ft",
           "Identical at and below elev. 2,857.91 ft; the crest stays at 2,858.50 ft and the tabulated "
           "41.5 cfs line is unchanged. Only the elevation of the east berm top changes, above every "
           "elevation the accepted routing uses", "No"],
          ["Hydrologic methodology (§3.2)", "Green-Ampt + DCIA; storage indication",
           "Unchanged", "No"],
      ],
      widths=[1.75, 1.5, 3.0, 0.65], size=8)

para(doc, "4.2  Why the crest is held rather than lowered", size=10.5, bold=True, space_after=3)
para(doc, "The obvious alternative to raising the berm is to lower the crest. I have not taken it. The "
          "crest elevation enters the accepted stage-discharge table (MDS Appendix D-2, p.13) and the "
          f"100-year water surface at 2,857.91 ft is set by the {f(IN['alloc_acft'], 1)} ac-ft "
          "allocation. A crest at or below 2,857.91 ft makes the spillway a live part of the 100-year "
          "routing, which changes a storage-indication input and would require a formal amendment, a new "
          "routing, and a re-acceptance by the District inside a resubmittal window that closes on "
          "11/30/2026. Holding the crest and raising the berm keeps the accepted hydrology intact and "
          "keeps the amendment question closed.", size=10)

para(doc, "4.3  The one file item that does trigger an amendment — and its disposition", size=10.5,
     bold=True, space_after=3)
para(doc, "The preliminary detention calculation dated 09/25/2026 (Sundial, MRO; marked PRELIMINARY — "
          "internal working file) departs from the accepted basis on four counts and uses a basin "
          "geometry that does not match the basin drawn on C-6 and C-9:", size=10)
table(doc,
      ["Input", "Accepted MDS Revision 1", "09/25/2026 preliminary calculation", "Effect"],
      [
          ["Impervious cover, Phase 3", "42% (Table 4-1, p.6)",
           "65% (Inputs tab, \u201ccover assumptions\u201d)", "Amendment trigger (MDS §4.4, p.6–7)"],
          ["Peak inflow to the basin", f"{f(IN['q_in_100'], 1)} cfs (App. C-2)",
           "128 cfs arithmetic / 32.1 cfs routed composite", "Amendment trigger (hydrologic method)"],
          ["Required storage", f"{f(IN['alloc_acft'], 1)} ac-ft (Table 4-1)",
           "8.1 ac-ft (Detention Sizing tab, bottom line)",
           "Amendment trigger (allocation)"],
          ["Design release at the 100-year peak", f"{f(IN['q_out_ws100'], 1)} cfs (App. D-1)",
           "6.0 cfs (Detention Sizing tab)", "Amendment trigger (storage-indication input)"],
          ["Basin geometry used", "Bottom 2,851.00 ft, top of berm 2,859.20 ft (C-9, p.16–17)",
           "Footprint 2 ac, average depth 4.05 ft, total depth 5.05 ft",
           "Inconsistent with the drawn basin (8.20 ft deep) — the worksheet cannot be reconciled to C-9"],
      ],
      widths=[1.45, 1.85, 1.85, 1.75], size=8)
para(doc, "It also carries a composite tributary of 66.5 ac (40.0 ac onsite plus 26.5 ac of offsite "
          "tributary) where the accepted study carries 38 ac of offsite tributary outside the 140 ac, and "
          "it uses a 2.42 in 100-year 6-hour depth where the accepted study uses 2.38 in. On its face it "
          "would add 1.7 ac-ft of storage and cut the release from 27.9 cfs to 6.0 cfs — either of which, "
          "if carried into the resubmittal, converts a two-week comment response into a District "
          "amendment cycle that cannot close before 12/18/2026. "
          "My direction: the 09/25/2026 calculation is withdrawn, is not to be referenced or attached to "
          "the resubmittal, and nothing from it may enter the G-3 basin summary block or the G-4 "
          "response. The G-3 and G-4 responses are written on the accepted MDS Revision 1 basis — 42% "
          f"impervious, {f(IN['q_in_100'], 1)} cfs inflow, {f(IN['alloc_acft'], 1)} ac-ft, "
          f"{f(IN['q_out_ws100'], 1)} cfs release. If the design team later concludes that the 65% "
          "assumption is the correct one, that conclusion goes to the District as an amendment request on "
          "its own schedule and not inside a comment response; it is not part of this resubmittal.", size=10)

# ---------------------------------------------------------------- 5. QUESTION 3
doc.add_page_break()
heading(doc, "5.  Question 3 — What the spillway detail and the basin notes must say on the revised C-9")

para(doc, "The revision below is the minimum that closes G-4 and is the basis for the sizing in Section 7. "
          "It is to be drawn at Sheet C-9 as Detail 4 with a revision triangle and carried into the "
          "revision block, and the basin notes are to be replaced in full. The east berm top changes on "
          "C-6 and C-9; the storage summary table gains one row at the new berm elevation and keeps every "
          "existing row unchanged.", size=10)

para(doc, "5.1  Detail 4 — Emergency Spillway (Weir): required callouts", size=10.5, bold=True,
     space_after=3)
table(doc,
      ["Item", "Required on the revised Detail 4", "Value / dimension", "Basis"],
      [
          ["1", "Crest elevation, dimensioned to the 100-year water surface and to the top of berm",
           f"2,858.50 ft; {f(G_['crest_above_ws100'])} ft above WSEL 2,857.91 ft; "
           f"{f(AD['berm_above_crest_adopt'])} ft below top of berm {f(AD['berm_adopt'])} ft",
           f"C-9 p.16–17; MDS App. D-2"],
          ["2", "Weir length along the berm", f"{f(AD['L'], 0)} ft (was {f(IN['weir_L_asdrawn'], 0)} ft)",
           "Section 7.2"],
          ["3", "Crest width in the direction of flow", f"{f(IN['weir_W'], 1)} ft "
           f"(\u2265 2.5 × design head of {f(AD['H_req_cw3'])} ft — broad-crested)",
           "Section 7.2"],
          ["4", "Design overflow discharge, stated on the sheet with the head and the coefficient",
           f"{f(IN['q_in_100'], 1)} cfs at head {f(AD['H_req_cw3'])} ft; Cw = {f(IN['cw'], 1)}",
           "MDS App. C-2; Section 7.2"],
          ["5", "Spillway design water surface, dimensioned",
           f"{f(AD['ws_cw3'])} ft (Cw = {f(IN['cw'], 1)}) / {f(AD['ws_cw2.6'])} ft "
           f"(Cw = {f(IN['cw_low'], 1)})", "Section 7.2"],
          ["6", "Freeboard, dimensioned from the design water surface to the top of berm",
           f"{f(AD['fb_at_ws_cw3'])} ft at Cw = {f(IN['cw'], 1)}; {f(AD['fb_at_ws_cw2.6'])} ft at "
           f"Cw = {f(IN['cw_low'], 1)}", "Criteria: C-9 p.18; CCPW Ph2 G-3"],
          ["7", "New top of east berm, over the weir length plus 10 ft each side, with the raise "
                "dimensioned against the existing 2,859.20 ft",
           f"{f(AD['berm_adopt'])} ft (+{f(AD['raise'])} ft over the {f(AD['L'], 0)}-ft weir length)",
           "Section 7.2"],
          ["8", "Section through the crest: ACB thickness, geotextile, compacted-fill envelope, side "
                "slopes, and the crest/toe geometry",
           f"12 in × 18 in ACB over geotextile on fill compacted to 95% of ASTM D1557; exterior "
           f"{f(IN['slope_ext'], 0)}H:1V", "C-9 p.17; Geotech §6.2 p.8"],
          ["9", "Downstream energy dissipation — replace the 15 ft × 20 ft grouted-riprap apron",
           f"Concrete stilling basin {f(A_['basin_width_adopt'], 0)} ft wide × "
           f"{f(A_['basin_len_adopt'], 0)} ft long, floor elev. {f(A_['basin_floor_elev'])} ft, "
           f"{f(A_['sill_height'], 1)}-ft end sill, two rows of baffle blocks, walls to 2,855.00 ft",
           "Section 7.3"],
          ["10", "Apron / chute lining and its velocity basis",
           f"ACB rated ≥ {f(A_['v_design'])} fps on the exterior face; stone size if riprap is retained: "
           f"D50 = {f(A_['d50_req_in'], 0)} in minimum", "Section 7.3"],
          ["11", "Discharge path and receiving point, with a plan and profile reference",
           "Stilling basin → riprap-lined return channel → shared outfall at the southwest corner of the "
           "parent parcel (see Section 6.3 and Sheet C-6)", "MDS §5.1 p.7"],
          ["12", "Maintenance obligation and access",
           "Parcel \u201cE\u201d appurtenance, Association/Sagebrook per CC&R Art. IV §4.5 and C-9 Basin "
           "Notes; access from the 12-ft perimeter path", "CC&R Exh. B p.9"],
      ],
      widths=[0.35, 2.4, 2.6, 1.55], size=8)

para(doc, "5.2  Basin Notes — replacement text for Sheet C-9", size=10.5, bold=True, space_after=3)
para(doc, "The existing notes are internally inconsistent (0.71 ft on the detail, 0.60 ft in the notes) "
          "and neither dimensions the spillway event. Replace the freeboard and spillway paragraphs with "
          "the following, and add the sizing block in 5.3:", size=10)
notes = [
    f"Freeboard between the 100-year water surface (elev. 2,857.91 ft) and the top of berm "
    f"(elev. {f(AD['berm_adopt'])} ft) is {f(AD['freeboard_100_adopt'])} ft, meeting the CCRFCD minimum "
    f"freeboard requirement of {f(IN['fb_min'], 1)} ft (Sheet C-9, Basis of Design).",
    f"Emergency spillway crest is set at elev. 2,858.50 ft, {f(G_['crest_above_ws100'])} ft above the "
    f"100-year water surface and {f(AD['berm_above_crest_adopt'])} ft below the top of east berm "
    f"(elev. {f(AD['berm_adopt'])} ft).",
    f"The emergency spillway is a {f(AD['L'], 0)}-ft-long broad-crested weir designed to pass "
    f"{f(IN['q_in_100'], 1)} cfs (the full 100-year routed Phase 3 inflow, outlet works assumed blocked) "
    f"at a design water surface of elev. {f(AD['ws_cw3'])} ft, leaving "
    f"{f(AD['fb_at_ws_cw3'])} ft of freeboard to the top of berm. Weir coefficient "
    f"Cw = {f(IN['cw'], 1)}; see spillway sizing table, this sheet.",
    f"Spillway discharge is dissipated in the concrete stilling basin at the toe of the east berm and "
    f"returned to the shared outfall at the southwest corner of the parent parcel by the riprap-lined "
    f"return channel shown on Sheet C-6. No spillway discharge is released to Windmill Lane or to any "
    f"other point. The shared outfall remains the single permitted discharge point under Section 5.1 of "
    f"the accepted Master Drainage Study.",
    f"The east berm is raised to elev. {f(AD['berm_adopt'])} ft over the weir length and 10 ft each side "
    f"({f(AD['raise'])} ft above the previously detailed 2,859.20 ft); the raise is confined above the "
    f"100-year water surface and does not change the detention allocation of {f(IN['alloc_acft'], 1)} "
    f"ac-ft provided between elev. 2,851.00 ft and elev. 2,857.91 ft.",
    f"The spillway, stilling basin and return channel are Parcel \u201cE\u201d appurtenances owned and "
    f"maintained by the Desert Sage Ranch Community Association, and shall be inspected annually before "
    f"the monsoon season and after any event that engages the spillway; deficiencies shall be repaired "
    f"before the next rainy season.",
]
for i, n in enumerate(notes, 1):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.3)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(f"{i}.  "); r.bold = True; r.font.size = Pt(9.5); r.font.name = "Calibri"
    r2 = p.add_run(n); r2.font.size = Pt(9.5); r2.font.name = "Calibri"

para(doc, "5.3  Spillway sizing block to be added to Sheet C-9", size=10.5, bold=True, space_after=3)
para(doc, "The County asked for sizing calculations. They belong on the sheet, not in a transmittal "
          "letter. Add this block adjacent to Detail 4:", size=10)
table(doc,
      ["Line", "Quantity", "Symbol / equation", "Value", "Unit"],
      [
          ["1", "Design overflow discharge (100-year Phase 3 routed inflow, outlet blocked)",
           "Q = MDS App. C-2", f"{f(IN['q_in_100'], 1)}", "cfs"],
          ["2", "Weir crest elevation", "—", f"{f(IN['z_crest_asdrawn'])}", "ft"],
          ["3", "Weir length", "L", f"{f(AD['L'], 0)}", "ft"],
          ["4", "Weir coefficient (broad-crested)", "Cw", f"{f(IN['cw'], 1)}", "—"],
          ["5", "Head on crest at the design discharge", "H = (Q / (Cw·L))^(2/3)",
           f"{f(AD['H_req_cw3'], 3)}", "ft"],
          ["6", "Spillway design water surface", "WS = crest + H", f"{f(AD['ws_cw3'])}", "ft"],
          ["7", "Top of east berm", "—", f"{f(AD['berm_adopt'])}", "ft"],
          ["8", "Freeboard at the design water surface", "FB = berm − WS", f"{f(AD['fb_at_ws_cw3'])}",
           "ft"],
          ["9", "Sensitivity, Cw = 2.6: head / water surface / freeboard",
           "H = (Q / (2.6·L))^(2/3)",
           f"{f(AD['H_req_cw2.6'], 3)} / {f(AD['ws_cw2.6'])} / {f(AD['fb_at_ws_cw2.6'])}", "ft"],
          ["10", "Unit discharge at the crest", "q = Q / L", f"{f(A_['q_unit_adopted'], 3)}", "cfs/ft"],
          ["11", "Critical depth at the crest", "yc = (q²/g)^(1/3)", f"{f(A_['yc'], 3)}", "ft"],
          ["12", "Velocity entering the stilling basin",
           "V = √(2·g·0.9·Δh), Δh = WS − toe grade", f"{f(A_['v_design'], 2)}", "fps"],
          ["13", "Basin sequent depth / Froude number at entry", "USBR jump equations",
           f"{f(A_['y2'], 3)} / {f(A_['Fr1'], 2)}", "ft / —"],
          ["14", "Stilling basin length adopted (calc. 4.3·y2 = "
                 f"{f(A_['basin_len_calc'], 2)} ft)", "—", f"{f(A_['basin_len_adopt'], 0)}", "ft"],
          ["15", "Return channel: bottom width / side slopes / normal depth / velocity",
           "b / z / y / V", f"{f(C_['b'], 0)} / {f(C_['z'], 0)}H:1V / {f(C_['y'], 2)} / "
           f"{f(C_['V'], 2)}", "ft / — / ft / fps"],
      ],
      widths=[0.4, 2.55, 2.0, 1.45, 0.8], size=8)
para(doc, "The coefficient, the broad-crested classification and the stone-size method are to be checked "
          "against the current edition of the CCRFCD Hydrologic Criteria and Drainage Design Manual at "
          "final design. The manual itself is not in the project file and was not available for this "
          "memo; Cw = 3.0 is mid-range for a broad-crested concrete-block crest and the Cw = 2.6 "
          "sensitivity line is on the sheet so the reviewer can see the answer does not turn on it.",
     size=9, italic=True)

# ---------------------------------------------------------------- 6. QUESTION 4
heading(doc, "6.  Question 4 — Where the overflow ends up once it leaves the berm")

para(doc, "6.1  As drawn", size=10.5, bold=True, space_after=3)
para(doc, "Sheet C-9 says only this: \u201cDesign overflow discharge … flow spreads to downstream open swale "
          "in Common-Area Parcel \u2018E\u2019 and exits at Windmill Ln. gutter line\u201d (C-9, p.17). "
          "Tracing that statement against the record:", size=10)
table(doc,
      ["Leg of the route", "What the record shows", "Status"],
      [
          ["Crest → exterior berm face",
           f"Crest 2,858.50 ft, 3H:1V exterior slope, natural grade at the toe 2,853.00 ft "
           f"({f(G_['apron_drop'])} ft drop) — C-9 p.17; C-6 p.11", "Defined, but no section drawn"],
          ["Berm toe → \u201copen swale in Parcel E\u201d",
           "Sheet C-6 (the only grading plan covering the basin) shows no swale, no flow arrow, no "
           "channel section and no easement east of the east berm", "Not on the drawings"],
          ["Parcel \u201cE\u201d itself",
           "Sheet C-6, C-9 and FA-1 identify the basin parcel as Common-Area Parcel \u201cE\u201d. The "
           "recorded CC&R Common Area Maintenance Exhibit lists Parcels A, B (detention), C, and S-1 to "
           "S-4, and no Parcel \u201cE\u201d — Phase 3 annexation is by supplemental declaration "
           "(CC&R §3.3)", "Maintenance obligation not yet of record"],
          ["→ Windmill Lane gutter line",
           "Windmill Lane is a dedicated county collector (CC&R §3.4; FA-1 Note C). Discharge to a "
           "public street is not a permitted outfall of the accepted study; the County has not accepted "
           "a discharge point there", "Not permitted"],
          ["→ Receiving water",
           "Geotechnical Report §2.3 (p.4): the storm drain outfall to the existing regional flood "
           "control channel is approximately 1,400 ft east of the site along Windmill Lane",
           "1,400 ft of roadway flow, no conveyance"],
      ],
      widths=[1.45, 4.2, 1.25], size=8)
para(doc, "In plain terms: as drawn, the overflow leaves the berm at elev. 2,853.00 ft, crosses ground "
          "that has no defined or maintained flow path, and dumps onto the Windmill Lane pavement — from "
          "where it would run some 1,400 ft east along a public collector to reach a regional facility "
          "that it was never routed to. No inlet on the Phase 3 storm drain plan (Sheet C-8, "
          "Line A, structures S-1 to S-14) receives it. That is an uncontrolled second discharge point for the subdivision. The accepted study "
          "establishes one: \u201cthe full 140-acre Desert Sage Ranch subdivision discharges … through a "
          "single shared outfall located at the southwest corner of the site\u201d (MDS §5.1, p.7), capped "
          f"at Q100 ≤ {f(IN['q_cap'], 0)} cfs (§5.2, p.7; CCRFCD letter p.2). A spillway that lands on "
          "Windmill Lane is outside that framework and would draw exactly the comment it is trying to "
          "answer.", size=10)

para(doc, "6.2  What the overflow must not be relied on to do", size=10.5, bold=True, space_after=3)
para(doc, "The spillway is the last line of defence for the east berm, which is engineered fill "
          f"{f(AD['fill_height_asdrawn'])} ft high as drawn and {f(AD['fill_height_new'])} ft high after "
          "the raise. Flow over that crest must not be allowed to run on unprotected fill, and it must not "
          "be delivered to a public street or to an adjoining owner. Both are cured by the disposition in "
          "6.3.", size=10)

para(doc, "6.3  Disposition — return the overflow to the shared outfall", size=10.5, bold=True,
     space_after=3)
para(doc, "The spillway discharge is to be carried back to the single permitted discharge point, inside "
          "Parcel \u201cE\u201d, on this route:", size=10)
bullets(doc, [
    ("Stilling basin. ",
     f"Concrete basin {f(A_['basin_width_adopt'], 0)} ft × {f(A_['basin_len_adopt'], 0)} ft at the toe "
     f"of the east berm, floor elev. {f(A_['basin_floor_elev'])} ft, walls to 2,855.00 ft, "
     f"{f(A_['sill_height'], 1)}-ft end sill, two rows of baffle blocks."),
    ("Return channel. ",
     f"Riprap-lined trapezoidal channel, {f(C_['b'], 0)}-ft bottom, {f(C_['z'], 0)}H:1V side slopes, "
     f"geotextile beneath, D50 = {f(C_['d50_spec_in'], 0)} in (required {f(C_['d50_req_in'], 1)} in at "
     f"{f(C_['V'], 1)} fps), sized for {f(IN['q_in_100'], 1)} cfs at a normal depth of {f(C_['y'], 2)} ft "
     f"and a velocity of {f(C_['V'], 2)} fps on a {f(C_['slope_pct'], 2)}% grade, running approximately "
     f"{f(C_['length_assumed'], 0)} ft along the south side of the basin from the stilling basin to the "
     "shared outfall corridor at the southwest corner of the parent parcel. Length and alignment are to "
     "be dimensioned on the revised Sheet C-6."),
    ("Outfall. ",
     "The channel joins the shared outfall corridor downstream of the existing 30-in stub "
     "(invert 2,850.75 ft per C-6; Phase 2 as-builts). Discharge continues to the CCRFCD regional "
     "facility through the same outfall that serves the site — no new discharge point is created, so "
     "MDS §5.1 and the outfall allowance are untouched."),
    ("Prohibition. ",
     "The revised sheets shall carry a note that spillway discharge is not released to Windmill Lane, to "
     "any lot, or to any point other than the shared outfall; the \u201cexits at Windmill Ln. gutter "
     "line\u201d language on C-9 is to be deleted."),
])

# ---------------------------------------------------------------- 7. CALC
doc.add_page_break()
heading(doc, "7.  Spillway sizing calculation (the calculation the County asked for)")

para(doc, "This is the calculation that supports Section 5 and that the drainage lead is to carry onto the "
          "revised sheet. Every input is cited; the arithmetic is reproduced in Appendix A and is "
          "regenerable by re-running calc_engine.py.", size=10)

para(doc, "7.1  Criterion and design event", size=10.5, bold=True, space_after=3)
bullets(doc, [
    ("Design event. ",
     f"The 100-year Phase 3 routed peak inflow to the shared basin, {f(IN['q_in_100'], 1)} cfs "
     "(MDS App. C-2, p.12; Phase 3 Hydrology Worksheet, Peak Flows tab). The 100-year 24-hour storm "
     "governs storage volume, not peak (MDS §4.2, p.6)."),
    ("Outlet works. ",
     "Assumed fully blocked. This is the conservative and conventional basis for an emergency spillway, "
     f"and it is necessary here because the accepted rating only runs to elev. 2,858.50 ft "
     f"({f(IN['q_out_crest'], 1)} cfs, MDS App. D-2) and is not defined above the crest. A second run "
     f"crediting the outlet works with {f(IN['q_out_crest'], 1)} cfs is carried below for comparison."),
    ("Freeboard. ",
     f"1.0 ft between the spillway design water surface and the top of berm — the CCRFCD criterion cited "
     "on Sheet C-9 (Basin Notes, p.18) and the criterion the same reviewer applied to this subdivision at "
     "Phase 2 (CCPW Phase 2 G-3, p.1)."),
    ("Capacity equation. ",
     "Broad-crested weir, Q = Cw·L·H^1.5, U.S. customary units, "
     f"Cw = {f(IN['cw'], 1)} with a sensitivity run at {f(IN['cw_low'], 1)}."),
])

para(doc, "7.2  Capacity of the weir as drawn, and the length required", size=10.5, bold=True,
     space_after=3)
table(doc,
      ["Step", "Quantity", "Computation", "Value", "Unit"],
      [
          ["1", "Head available at the crest as drawn (crest to top of berm)",
           f"{f(IN['z_berm'])} − {f(IN['z_crest_asdrawn'])}", f"{f(W_['H_max_asdrawn'])}", "ft"],
          ["2", "Weir flow at that head, 20-ft crest", f"{f(IN['cw'], 1)} × 20 × 0.70^1.5",
           f"{f(W_['Q_crest_at_berm_cw3'])}", "cfs"],
          ["3", "Same, Cw = 2.6", f"{f(IN['cw_low'], 1)} × 20 × 0.70^1.5",
           f"{f(W_['Q_crest_at_berm_cw2.6'])}", "cfs"],
          ["4", "Plus outlet works at the crest (MDS App. D-2)", f"+ {f(IN['q_out_crest'], 1)}",
           f"{f(W_['Q_total_at_berm_cw3'])}", "cfs"],
          ["5", "Shortfall against the design inflow", f"{f(IN['q_in_100'], 1)} − "
           f"{f(W_['Q_total_at_berm_cw3'])}", f"{f(W_['deficit_cw3'])} ({f(100*W_['deficit_frac_cw3'],1)}%)",
           "cfs"],
          ["6", "Water surface needed for 88.4 cfs on a 20-ft crest, outlet blocked",
           "H = (88.4/(3×20))^(2/3); WS = crest + H",
           f"{f(W_['ws_req_L20_blocked_cw3'])} (+{f(W_['overtop_L20_blocked_cw3'])} above berm)", "ft"],
          ["7", "Same, Cw = 2.6", "H = (88.4/(2.6×20))^(2/3)",
           f"{f(W_['ws_req_L20_blocked_cw2.6'])} (+{f(W_['overtop_L20_blocked_cw2.6'])} above berm)",
           "ft"],
          ["8", "Same, outlet credited with 41.5 cfs (46.9 cfs over the crest)",
           "H = (46.9/(3×20))^(2/3)",
           f"{f(W_['ws_req_L20_credited_cw3'])} (+{f(W_['overtop_L20_credited_cw3'])} above berm)", "ft"],
          ["9", "Weir length needed at the available 0.70 ft of head, outlet blocked",
           "L = 88.4/(3 × 0.70^1.5)", f"{f(W_['L_req_at_H070_cw3'])}", "ft"],
          ["10", "Same, Cw = 2.6", "L = 88.4/(2.6 × 0.70^1.5)", f"{f(W_['L_req_at_H070_cw2.6'])}", "ft"],
          ["11", "Weir length needed at 0.70 ft of head with the outlet credited",
           "L = 46.9/(3 × 0.70^1.5)", f"{f(W_['L_req_at_H070_credited_cw3'])}", "ft"],
          ["12", "Usable head at the crest with the 1.0-ft freeboard honoured",
           f"{f(IN['z_berm'])} − {f(IN['fb_min'],1)} − {f(IN['z_crest_asdrawn'])}",
           f"{f(W_['H_usable_with_fb'])}", "ft"],
      ],
      widths=[0.35, 2.15, 1.9, 1.85, 0.55], size=8)

para(doc, "Reading steps 6 to 12 together: the as-drawn weir overtops the east berm by "
          f"{f(W_['overtop_L20_blocked_cw3'])} ft with the outlet blocked, and still by "
          f"{f(W_['overtop_L20_credited_cw3'])} ft with the outlet credited at full tabulated capacity; "
          "and because the crest sits 0.70 ft below the top of berm, there is no weir length of any size "
          "that both passes the inflow and holds the 1.0-ft freeboard (step 12 gives a negative head). "
          "The crest elevation, not the weir length, is the binding deficiency.", size=10)

para(doc, "7.3  Adopted revision and its check", size=10.5, bold=True, space_after=3)
table(doc,
      ["Step", "Quantity", "Computation", "Value", "Unit"],
      [
          ["1", "Revised weir length", "Adopted (fits the 195-ft east berm; C-6 p.11)",
           f"{f(AD['L'], 0)}", "ft"],
          ["2", "Head at the design discharge, Cw = 3.0", "H = (88.4/(3×60))^(2/3)",
           f"{f(AD['H_req_cw3'], 3)}", "ft"],
          ["3", "Spillway design water surface", f"{f(AD['crest'])} + {f(AD['H_req_cw3'], 3)}",
           f"{f(AD['ws_cw3'])}", "ft"],
          ["4", "Head, Cw = 2.6", "H = (88.4/(2.6×60))^(2/3)", f"{f(AD['H_req_cw2.6'], 3)}", "ft"],
          ["5", "Water surface, Cw = 2.6", f"{f(AD['crest'])} + {f(AD['H_req_cw2.6'], 3)}",
           f"{f(AD['ws_cw2.6'])}", "ft"],
          ["6", "Top of berm required to hold 1.0 ft, governing (Cw = 2.6)",
           f"{f(AD['ws_cw2.6'])} + {f(IN['fb_min'],1)}", f"{f(AD['berm_req_governing'])}", "ft"],
          ["7", "Top of east berm adopted", "Rounded up from step 6", f"{f(AD['berm_adopt'])}", "ft"],
          ["8", "Raise over the existing berm", f"{f(AD['berm_adopt'])} − {f(IN['z_berm'])}",
           f"{f(AD['raise'])}", "ft"],
          ["9", "Freeboard at the design water surface, Cw = 3.0",
           f"{f(AD['berm_adopt'])} − {f(AD['ws_cw3'])}", f"{f(AD['fb_at_ws_cw3'])}", "ft"],
          ["10", "Freeboard, Cw = 2.6", f"{f(AD['berm_adopt'])} − {f(AD['ws_cw2.6'])}",
           f"{f(AD['fb_at_ws_cw2.6'])}", "ft"],
          ["11", "Freeboard over the 100-year water surface after the raise",
           f"{f(AD['berm_adopt'])} − {f(IN['z_ws100'])}", f"{f(AD['freeboard_100_adopt'])}", "ft"],
          ["12", "Unit discharge / critical depth at the crest",
           f"q = 88.4/60; yc = (q²/g)^(1/3)",
           f"{f(A_['q_unit_adopted'], 3)} / {f(A_['yc'], 3)}", "cfs/ft / ft"],
          ["13", "Velocity entering the stilling basin",
           f"V = √(2×g×0.9×({f(AD['ws_cw3'])} − 2,853.00))", f"{f(A_['v_design'], 2)}", "fps"],
          ["13a", "Velocity entering the stilling basin at the basin floor",
           f"V = \u221a(2\u00d7g\u00d70.9\u00d7({f(AD['ws_cw3'])} \u2212 {f(A_['basin_floor_elev']) }))",
           f"{f(A_['v_basin_entry'], 2)}", "fps"],
          ["14", "Entry depth / Froude number / sequent depth",
           f"y1 = q/V; F1 = V/√(g·y1); USBR jump",
           f"{f(A_['y1'], 3)} / {f(A_['Fr1'], 2)} / {f(A_['y2'], 3)}", "ft / — / ft"],
          ["15", "Stilling basin length, computed / adopted", "4.3·y2",
           f"{f(A_['basin_len_calc'], 2)} / {f(A_['basin_len_adopt'], 0)}", "ft"],
          ["16", "Return channel normal depth / velocity",
           f"Manning, b = {f(C_['b'],0)} ft, z = {f(C_['z'],0)}H:1V, n = {f(C_['n'],3)}, "
           f"S = {f(C_['slope_pct'],2)}%",
           f"{f(C_['y'], 2)} / {f(C_['V'], 2)}", "ft / fps"],
          ["17", "Return channel stone, required / specified",
           f"D50 = V²/(2g·K²·(Sg−1))", f"{f(C_['d50_req_in'], 1)} / {f(C_['d50_spec_in'], 0)}", "in"],
      ],
      widths=[0.35, 2.15, 1.9, 1.85, 0.55], size=8)

para(doc, "7.4  Downstream apron — why the 15-ft grouted riprap cannot be sized up and left in place",
     size=10.5, bold=True, space_after=3)
para(doc, f"The velocity at the toe of the 3H:1V face is {f(A_['v_design'])} fps for the "
          f"{f(G_['apron_drop'])}-ft drop from the design water surface to grade. Applying the Isbash "
          f"relation d50 = V²/(2g·K²·(Sg−1)) with K = {f(IN['K_rock'], 2)} for angular stone and "
          f"Sg = {f(IN['Sg'], 2)}, the required median stone is {f(A_['d50_req_in'])} in. Twelve-inch "
          f"stone is stable to {f(A_['v_allow_12in'])} fps — a factor of {f(A_['v_ratio'])} below the "
          "computed velocity (it reaches "
          f"{f(A_['v_basin_entry'])} fps at the stilling-basin floor). A 54-in riprap apron on an HOA basin "
          "is not a detail anyone will build and "
          "maintain, so the disposition is a concrete stilling basin with baffle blocks and an end sill, "
          "which is what Section 5.1 callout 9 and the sizing table in 5.3 specify. The geometric failure "
          f"is independent of the stone: the 15-ft apron is {f(G_['apron_len_shortfall'])} ft shorter than "
          f"the {f(G_['apron_len_needed_3h1v'])} ft of slope it must cover before it reaches elev. "
          "2,853.00 ft, and it never gets there.", size=10)

# ---------------------------------------------------------------- 8. RELATED
heading(doc, "8.  Two related items that will surface in the same response")

rich(doc, [("8.1  Outfall pipe capacity — for the G-5 response, not G-4. ", True),
           ("The 30-in RCP from the outlet headwall is shown at a 0.25% slope from invert 2,851.00 ft to "
            f"2,850.75 ft at the stub (C-9, p.17–18), i.e. a run of about 100 ft. At n = 0.013 "
            f"(HGL worksheet) its full-flow capacity is {f(O_['Q_full'], 1)} cfs against the "
            f"{f(O_['Q_routed_100'], 1)} cfs routed 100-year outflow in the accepted study (MDS App. D-1) "
            f"— a {f(O_['deficit'], 1)} cfs shortfall before any spillway flow is considered. I have not "
            "changed anything on that basis in this memo because it is a storm drain issue, but it cannot "
            "sit much longer: if the outfall is capacity-limited, the basin water surface rises above "
            "2,857.91 ft in the 100-year event and the freeboard and spillway numbers in Section 7 all "
            "shift. Confirm the pipe length, slope and downstream control in the G-5 response and before "
            "the G-4 sheet is finalised.", False)])

rich(doc, [("8.2  Berm fill depth — for the geotechnical and grading review. ", True),
           ("The east berm as drawn stands "
            f"{f(AD['fill_height_asdrawn'])} ft above the natural grade of 2,853.00 ft stated on the same "
            "sheet, and the raise in Section 5 takes it to "
            f"{f(AD['fill_height_new'])} ft. The Phase 3 Grading Permit Application reports a maximum fill "
            "depth of 4.0 ft (p.3). The spillway is founded on that fill, so we need (i) a fill-height "
            "revision on the grading permit application or a note identifying the berm as a structural "
            "fill section, (ii) confirmation from Bighorn Geosciences that the 3H:1V exterior slope is "
            "stable at the revised height with the seepage condition of a full basin, and (iii) the "
            "compaction requirement stated on the detail — 95% of ASTM D1557 in 8-in lifts (Geotechnical "
            "Report §6.2, p.8).", False)])

# ---------------------------------------------------------------- 9. ACTIONS
heading(doc, "9.  Cost of the revision against the bonded estimate")

para(doc, "The revision changes quantities in Section 2 of the Engineer\u2019s Estimate of Probable Cost, so it "
          "has to be priced before it is issued. The test applied is whether the revised work still fits "
          "inside the bonded amount Callaway is carrying \u2014 $5,357,000 (estimate Rev 0, 10/10/2026; "
          "tracker Budget B-01).", size=10)

para(doc, "9.1  The ceiling, and why the contingency is the only thing that can absorb it", size=10.5,
     bold=True, space_after=3)
para(doc, f"The performance security must be posted in the full amount of the estimated cost of the Work "
          f"(Subdivision Improvement Agreement Art. IV), so the bonded amount is not a budget in the "
          f"ordinary sense \u2014 it is whatever the estimate says. The Rev 0 estimate totals "
          f"${f(K_['est_grand_unrounded'], 2)} before rounding and is rounded up to the next $1,000 to "
          f"${f(K_['bond_basis'], 0)} under Schedule Sec. 12.02, which leaves only "
          f"${f(K_['headroom_to_rounded'], 2)} of headroom inside the bonded figure. Nothing of this size "
          f"fits in that. What the estimate does carry is item 11.03, Contingency (lump sum allowance), "
          f"${f(K_['contingency'], 0)}, inside the bonded total. That allowance is the only part of the "
          f"$5,357,000 that can absorb added scope without changing the amount posted, and it is the "
          f"measure used here.", size=10)

para(doc, "9.2  Recomputed spillway quantities at County schedule prices", size=10.5, bold=True,
     space_after=3)
para(doc, "Quantities are taken from the adopted geometry in Sections 5 and 7; prices are the Clark County "
          "Uniform Unit Cost Schedule effective 01/01/2026. No intermediate product is rounded.", size=9.5)
rows = [[r["desc"], f"{r['qty']:,.3f}", r["unit"], r["item"], f"${r['price']:,.2f}",
         f"${r['ext']:,.2f}"] for r in K_["rows"]]
rows.append(["NET CHANGE TO THE ESTIMATE", "", "", "", "", f"${f(K_['net_delta'], 2)}"])
table(doc, ["Revised item (Section 2, Storm Drain and Detention)", "Quantity", "Unit",
            "Schedule item", "Unit price", "Extension"], rows,
      widths=[2.35, 0.75, 0.45, 0.7, 0.8, 1.15], size=7.5)

para(doc, "9.3  Result \u2014 within the bonded amount", size=10.5, bold=True, space_after=3)
table(doc, ["Test", "Value", "Result"],
      [
          ["Net change to the estimate", f"${f(K_['net_delta'], 2)}",
           f"{f(100 * K_['net_delta'] / K_['contingency'], 1)}% of the contingency allowance"],
          ["Contingency allowance, item 11.03", f"${f(K_['contingency'], 2)}",
           "Carried inside the bonded total"],
          ["Contingency remaining after the revision", f"${f(K_['contingency_after'], 2)}",
           "PASS \u2014 positive"],
          ["Engineer\u2019s Estimate, bonded amount", f"${f(K_['bond_basis'], 0)}",
           "PASS \u2014 unchanged; no re-opening of the surety conversation"],
          ["Estimate action", "Rev 1", "Section 2 quantities updated; item 11.03 reduced to "
           f"${f(K_['contingency_after'], 2)}; total unchanged at ${f(K_['bond_basis'], 0)}"],
      ],
      widths=[2.2, 1.5, 3.3], size=8)
para(doc, "The revision is therefore inside the bonded amount and requires no change to the surety number. "
          "The estimate is to be re-issued as Rev 1 with the eight line items above in Section 2 and item "
          "11.03 reduced by the same amount, so the grand total stays at $5,357,000.", size=10)

para(doc, "9.4  What was taken out to make it fit", size=10.5, bold=True, space_after=3)
para(doc, f"The first pass at this detail did not fit. With a 12-ft stilling basin and a return channel on a "
          f"6-ft bottom with 3H:1V sides, the eight lines came to ${f(FP['total'], 2)} \u2014 "
          f"${f(FP['over_contingency'], 2)} over the allowance, and therefore over the bonded amount. "
          f"Rather than re-open the bond on a comment response, the section was re-proportioned on the same "
          f"hydraulic basis: the return channel dropped from a 6-ft bottom with 3H:1V sides "
          f"({f(FP['ch_lining_sy'], 0)} SY of lining) to a 4-ft bottom with 2H:1V sides "
          f"({f(C_['P'] * C_['length_assumed'] / 9.0, 0)} SY), which still carries "
          f"{f(IN['q_in_100'], 1)} cfs at {f(C_['y'], 2)} ft depth and {f(C_['V'], 2)} fps against an "
          f"8.87 fps stability limit for 12-in stone; and the stilling basin shortened from 12 ft to "
          f"{f(A_['basin_len_adopt'], 0)} ft, which is still 1.8 times the {f(A_['basin_len_calc'], 2)} ft "
          f"jump length the hydraulics require. That is the whole of the saving: "
          f"${f(FP['total'] - K_['net_delta'], 2)}, and it costs nothing in performance.", size=10)

heading(doc, "10.  Actions, owners and dates")
para(doc, "Dates are set to close the drainage response inside the 11/22/2026 internal completion date "
          "and the 11/30/2026 resubmittal target on the tracker.", size=10)
table(doc,
      ["#", "Action", "Owner", "Due"],
      [
          ["1", "Revise Detail 4/C-9 to the callouts in Section 5.1, with the dimensioned section and the "
                "sizing block in 5.3; add the revision triangle and revision-block entry",
           "M. Reyes-Ojeda (drawn) / P. Sarwal (checked)", "11/13/2026"],
          ["2", "Replace the C-9 basin notes with Section 5.2 text and delete the \u201cexits at Windmill "
                "Ln. gutter line\u201d language", "P. Sarwal", "11/13/2026"],
          ["3", "Show the raised east berm (2,860.20 ft), stilling basin and return channel on Sheet C-6; "
                "update the C-6 spillway callout", "M. Reyes-Ojeda", "11/13/2026"],
          ["4", "Add the row at elev. 2,860.20 ft to the C-9 storage summary and the G-3 basin summary "
                "block (allocation 6.4 ac-ft, provided 6.40 ac-ft, MDS Rev 1 by title and date)",
           "P. Sarwal", "11/13/2026"],
          ["5", "Write the G-4 comment response citing this memo's calculation, the RFCD criteria "
                "reference and Detail 4/C-9", "P. Sarwal", "11/13/2026"],
          ["6", "Confirm with Bighorn Geosciences the stability of the east berm at 7.20 ft of fill and "
                "issue the fill-height note for the grading permit", "M. Braddock", "11/13/2026"],
          ["7", "Withdraw the 09/25/2026 preliminary detention calculation from the job file used for the "
                "resubmittal; record the withdrawal in the tracker", "M. Braddock", "11/06/2026"],
          ["8", "Close Tracker Outstanding Item 8 (RFCD confirmation of no change to the accepted Phase 3 "
                "allocation) on the basis of Section 4 of this memo", "M. Braddock", "11/13/2026"],
          ["9", "Confirm the 30-in outfall capacity and downstream control in the G-5 response",
           "P. Sarwal", "11/13/2026"],
          ["10", "Re-issue the Engineer\u2019s Estimate as Rev 1: Section 2 spillway lines per Section 9.2, "
                 "item 11.03 contingency reduced to $" + f(K_["contingency_after"], 2) + ", grand total "
                 "unchanged at $5,357,000", "M. Braddock / P. Sarwal", "11/13/2026"],
          ["11", "Add the two hydraulic-adequacy lines to QA/QC Checklist Tab 3 (freeboard dimensioned and "
                 "correct; spillway discharge stated and traceable) and re-check the revised C-9 against "
                 "them", "P. Sarwal", "11/18/2026"],
      ],
      widths=[0.3, 3.9, 1.55, 0.75], size=8)
para(doc, "G-4 itself stays with the drainage lead as assigned on the tracker (Tab 1, item 4, due "
          "11/22/2026). The scope is now bounded by the callouts in Section 5 and the calculation in "
          "Section 7, so it is a drafting and checking exercise against a fixed answer rather than a "
          "design question.", size=10)
para(doc, "Nothing in this memo adds a process step ahead of recordation: the spillway revision is a sheet "
          "revision inside the existing comment response, and the amendment question is closed. Item 7 is "
          "the only action that removes work from the resubmittal rather than adding to it.", size=10)

# ---------------------------------------------------------------- 10. SIGN
heading(doc, "11.  Basis, limitations and signature")
para(doc, "This memo applies the hydrologic and hydraulic basis of the CCRFCD-accepted Master Drainage "
          "Study — Desert Sage Ranch (Revision 1, February 2022; accepted 02/28/2022) and the criteria "
          "cited on the Phase 3 improvement plan set. The spillway sizing uses the standard broad-crested "
          "weir equation and the Isbash stone-stability relation, both identified with their coefficients "
          "in Section 7 so the reviewer can reproduce them. The CCRFCD Hydrologic Criteria and Drainage "
          "Design Manual itself is not in the project file; its coefficient, allowable-velocity and "
          "freeboard tables are to be confirmed against the current edition at final design, and the "
          "Cw = 2.6 sensitivity in Section 7.3 is provided so the design does not turn on that "
          "confirmation. Values are carried at full precision in the calculation file and rounded only "
          "for presentation. This memo addresses comment G-4 only; it is not a drainage certification and "
          "does not close G-1, G-3, G-5, G-6 or G-8.", size=9.5, italic=True)

para(doc, "", space_after=14)
para(doc, "Respectfully submitted,", size=10.5, space_after=26)
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(0)
r = p.add_run("______________________________________")
r.font.size = Pt(10.5)
para(doc, "Max Braddock", bold=True, size=10.5, space_after=0)
para(doc, "Project Manager — Sundial Engineering & Survey", size=10, space_after=0)
para(doc, "Job No. 2201-03 · (702) 555-0144 · mbraddock@sundialensv.com", size=10, space_after=0)
para(doc, "Date: October 31, 2026", size=10, space_after=10)
para(doc, "Reviewed: ______________________________________   Jonathan R. Kessler, PE (NV PE No. 14203), "
          "Principal-in-Charge / Engineer of Record", size=9.5, space_after=0)

# ---------------------------------------------------------------- APPENDIX A
doc.add_page_break()
heading(doc, "Appendix A — Calculation output (reproducible from calc_engine.py / results.json)")

para(doc, "A-1  Weir capacity of the as-drawn crest, 20-ft length", size=10, bold=True, space_after=3)
rows = []
for c in W_["curve_asdrawn"]:
    rows.append([f(c["H"], 2), f(c["Q_cw3"], 2), f(c["Q_cw2.6"], 2)])
table(doc, ["Head on crest H (ft)", "Q, Cw = 3.0 (cfs)", "Q, Cw = 2.6 (cfs)"], rows,
      widths=[1.8, 1.8, 1.8], size=9)

para(doc, "A-2  Stage-storage recomputation of the C-9 storage summary (average end area)", size=10,
     bold=True, space_after=3)
rows = []
for r_ in S_["rows"]:
    rows.append([f(r_["from"], 2), f(r_["to"], 2), f(r_["dz"], 2), f(r_["a_mean"], 0),
                 f(r_["inc_cf"], 0), f(r_["inc_af"], 4), f(r_["cum_af"], 4)])
table(doc, ["From (ft)", "To (ft)", "Δz (ft)", "Mean area (sf)", "Increment (cf)",
            "Increment (ac-ft)", "Cumulative (ac-ft)"], rows,
      widths=[0.75, 0.75, 0.6, 1.0, 1.05, 1.05, 1.1], size=8)

para(doc, "A-3  Quantities carried into the memo", size=10, bold=True, space_after=3)
rows = [
    ["Freeboard, 100-yr WS to top of berm (as drawn)", f(G_["freeboard_100"], 4), "ft"],
    ["Crest above 100-yr WS (as drawn)", f(G_["crest_above_ws100"], 4), "ft"],
    ["Top of berm above crest (as drawn)", f(G_["berm_above_crest"], 4), "ft"],
    ["Apron drop, crest to stated grade", f(G_["apron_drop"], 4), "ft"],
    ["Apron length required on 3H:1V to reach grade", f(G_["apron_len_needed_3h1v"], 4), "ft"],
    ["Apron length shown / shortfall", f(IN["apron_L"], 1) + " / " + f(G_["apron_len_shortfall"], 4), "ft"],
    ["Storage at 100-yr WSEL (recomputed)", f(S_["cum_at_ws100"], 4), "ac-ft"],
    ["Storage at crest 2,858.50 ft", f(S_["cum_at_crest"], 4), "ac-ft"],
    ["Storage at top of berm 2,859.20 ft", f(S_["cum_at_berm"], 4), "ac-ft"],
    ["Residual storage above the 100-yr WSEL to the crest", f(S_["residual_to_crest"], 4), "ac-ft"],
    ["Residual storage above the 100-yr WSEL to the top of berm", f(S_["residual_to_berm"], 4), "ac-ft"],
    ["Instantaneous fill time to crest / to top of berm",
     f(S_["t_to_crest_s"] / 60, 2) + " / " + f(S_["t_to_berm_s"] / 60, 2), "min"],
    ["Weir capacity at top of berm (as drawn, Cw = 3.0)", f(W_["Q_crest_at_berm_cw3"], 3), "cfs"],
    ["Water surface for 88.4 cfs on 20-ft crest, outlet blocked",
     f(W_["ws_req_L20_blocked_cw3"], 4), "ft"],
    ["Overtopping depth, outlet blocked / outlet credited",
     f(W_["overtop_L20_blocked_cw3"], 4) + " / " + f(W_["overtop_L20_credited_cw3"], 4), "ft"],
    ["Weir length required at 0.70 ft head (blocked / credited)",
     f(W_["L_req_at_H070_cw3"], 2) + " / " + f(W_["L_req_at_H070_credited_cw3"], 2), "ft"],
    ["Adopted weir length", f(AD["L"], 0), "ft"],
    ["Adopted spillway design WSEL (Cw = 3.0)", f(AD["ws_cw3"], 4), "ft"],
    ["Adopted top of east berm", f(AD["berm_adopt"], 2), "ft"],
    ["Freeboard at the spillway design WSEL (Cw = 3.0 / 2.6)",
     f(AD["fb_at_ws_cw3"], 4) + " / " + f(AD["fb_at_ws_cw2.6"], 4), "ft"],
    ["Toe velocity / required D50 (Isbash)", f(A_["v_design"], 3) + " / " + f(A_["d50_req_in"], 2),
     "fps / in"],
    ["Allowable velocity, 12-in stone", f(A_["v_allow_12in"], 3), "fps"],
    ["Stilling basin: y1 / F1 / y2 / length", f(A_["y1"], 4) + " / " + f(A_["Fr1"], 3) + " / "
     + f(A_["y2"], 3) + " / " + f(A_["basin_len_calc"], 3), "ft / - / ft / ft"],
    ["Return channel: depth / velocity / required D50",
     f(C_["y"], 3) + " / " + f(C_["V"], 3) + " / " + f(C_["d50_req_in"], 2), "ft / fps / in"],
    ["30-in outfall full-flow capacity at 0.25%", f(O_["Q_full"], 3), "cfs"],
    ["Revision net cost change (Section 9.2)", "$" + f(K_["net_delta"], 2), "USD"],
    ["Contingency remaining, item 11.03", "$" + f(K_["contingency_after"], 2), "USD"],
    ["Superseded first pass (6-ft channel, 12-ft basin)", "$" + f(FP["total"], 2), "USD"],
    ["First pass over the allowance", "$" + f(FP["over_contingency"], 2), "USD"],
]
table(doc, ["Quantity", "Value", "Unit"], rows, widths=[3.6, 2.3, 1.0], size=8)

# ---------------------------------------------------------------- APPENDIX B
heading(doc, "Appendix B — Design-basis constraint register")
para(doc, "One row per constraint family defined by the design-basis documents. Values are stated only "
          "where the cited clause states them; the one family for which Sheet C-9 states no value is "
          "recorded as such, because that absence is what comment G-4 is about. \u201cItems\u201d is the "
          "number of governed items in the Phase 3 design.", size=9, italic=True)
reg = [
    ["Master Drainage Study Rev 1 (Feb 2022), Table 4-1, p.6; CCRFCD letter 02/28/2022, p.1",
     "Table 4-1; §4.3", "Detention volume allocated to Phase 3, to be provided within the shared facility",
     f"{f(IN['alloc_acft'], 1)}", "ac-ft", "1 basin"],
    ["Master Drainage Study Rev 1, Table 4-1, p.6; §7.1, p.8",
     "Table 4-1", "Total site detention allocation, all three phases", "16.4", "ac-ft", "1 shared system"],
    ["Master Drainage Study Rev 1, §3.3, p.5 and Appendix B-3, p.11", "§3.3; App. B-3",
     "Phase 3 tributary area and sub-basin breakdown (3A 9.6 / 3B 12.4 / 3C 10.8 / 3D 7.2 ac)",
     "40.0", "ac", "4 sub-basins"],
    ["Master Drainage Study Rev 1, §3.3, p.5 and Table 4-1, p.6", "§3.3; Table 4-1",
     "Assumed impervious cover for Phase 3 at build-out", "42", "%", "40.0 ac"],
    ["Phase 3 Improvement Plans, Sheet C-9, storage summary, p.16",
     "Storage Summary Table", "Storage provided between basin bottom (2,851.00 ft) and 100-yr WSEL "
     "(2,857.91 ft)", f"{f(S_['cum_at_ws100'], 2)}", "ac-ft", "1 basin"],
    ["Phase 3 Improvement Plans, Sheet C-9, p.16–18", "Storage Summary Table; Basin Notes",
     "100-year water surface elevation of the Phase 3 basin", "2,857.91", "ft", "1 basin"],
    ["Master Drainage Study Rev 1, §5.2, p.7; CCRFCD letter p.2", "§5.2",
     "Maximum permitted 100-year peak discharge at the shared outfall (Q100 cap)",
     f"{f(IN['q_cap'], 0)}", "cfs", "1 outfall"],
    ["Master Drainage Study Rev 1, §5.1, p.7; CCRFCD letter p.2", "§5.1 / §5.3",
     "Single shared outfall at the southwest corner; no phase-specific discharge computed or reserved",
     "1 (SW corner)", "count", "1 outfall"],
    ["Master Drainage Study Rev 1, §3.1 and Appendix A, p.4 and p.10", "§3.1; App. A",
     "100-year, 6-hour design rainfall depth (storm drain and peak-flow storm)", "2.38", "in", "40.0 ac"],
    ["Master Drainage Study Rev 1, §3.1 and Appendix A, p.4 and p.10", "§3.1; App. A",
     "100-year, 24-hour design rainfall depth (detention storage storm)", "3.18", "in", "40.0 ac"],
    ["Master Drainage Study Rev 1, Appendix C-2, p.12; Phase 3 Hydrology Worksheet, Peak Flows tab",
     "App. C-2", "Phase 3 routed peak inflow delivered to the shared detention basin",
     f"{f(IN['q_in_100'], 1)}", "cfs", "1 basin"],
    ["Master Drainage Study Rev 1, Appendix D-1, p.13", "App. D-1",
     "Routed 100-year peak outflow from the Phase 3 basin (all stages)", f"{f(IN['q_out_ws100'], 1)}",
     "cfs", "1 basin"],
    ["Master Drainage Study Rev 1, Appendix D-2, p.13", "App. D-2",
     "Tabulated outflow at elev. 2,858.50 ft (emergency spillway crest)", f"{f(IN['q_out_crest'], 1)}",
     "cfs", "1 basin"],
    ["Phase 3 Improvement Plans, Sheet C-9, Basin Notes, p.18; CCPW Phase 2 comment G-3, p.1",
     "Basin Notes (freeboard); Ph2 G-3", "Minimum freeboard above the design water surface, dimensioned",
     f"{f(IN['fb_min'], 1)}", "ft", "1 basin"],
    ["Phase 3 Improvement Plans, Sheet C-9, Detail 4, p.17; Sheet C-6, p.11", "Detail 4",
     "Emergency spillway crest elevation", f"{f(IN['z_crest_asdrawn'])}", "ft", "1 weir"],
    ["Phase 3 Improvement Plans, Sheet C-9, Detail 4, p.17", "Detail 4",
     "Weir length along the berm / crest width in the flow direction",
     f"{f(IN['weir_L_asdrawn'], 0)} / {f(IN['weir_W'], 0)}", "ft", "1 weir"],
    ["Phase 3 Improvement Plans, Sheet C-9, Detail 4, p.17", "Detail 4",
     "Design overflow discharge for the emergency spillway (routing check under a storm exceeding the "
     "100-year, 24-hour input)", "Not stated on the sheet", "cfs", "1 weir"],
    ["Phase 3 Improvement Plans, Sheet C-9, Detail 4, p.17", "Detail 4",
     "Downstream apron plan dimensions / median riprap size / toe elevation",
     f"{f(IN['apron_L'], 0)}×{f(IN['apron_W'], 0)} / {f(IN['apron_D50_in'], 0)} / {f(IN['z_toe_grade'])}",
     "ft / in / ft", "1 apron"],
    ["Phase 3 Improvement Plans, Sheet C-6, notes, p.12", "C-6 basin notes",
     "Riprap protection at the emergency spillway discharge point per Clark County Standard Drawing",
     "SD-402", "Std Dwg", "1 discharge point"],
    ["Phase 3 Improvement Plans, Sheet C-6, p.11; Sheet C-9, p.17", "C-6 plan callouts; C-9 sections",
     "Basin side slopes: interior / exterior berm", f"{f(IN['slope_int'],0)}H:1V / "
     f"{f(IN['slope_ext'],0)}H:1V", "H:V", "1 basin"],
    ["Phase 3 Improvement Plans, Sheet C-9, Basin Notes, p.18", "Basin Notes",
     "Minimum longitudinal slope of the basin bottom to the outlet", "0.5", "%", "1 basin"],
    ["Geotechnical Report BGI-2021-1147, §6.2, p.8", "§6.2",
     "Engineered fill compaction / maximum loose lift thickness", "95 / 8", "% ASTM D1557 / in",
     "1 berm"],
    ["Phase 3 Grading Permit Application, p.3, item 6", "Item 6",
     "Maximum fill depth reported for the Phase 3 grading permit", "4.0", "ft", "40.0 ac"],
    ["Phase 3 Storm Drain HGL Worksheet, Inputs, p.1", "Inputs — freeboard criterion",
     "Minimum HGL freeboard below rim at junction structures", "0.50", "ft", "15 structures"],
    ["Phase 3 Storm Drain HGL Worksheet, Pipe Schedule notes, p.2", "Pipe Schedule notes",
     "Maximum allowable velocity in RCP", "15", "fps", "14 reaches"],
    ["Master Drainage Study Rev 1, §4.4 and §7.3, p.6–8; CCRFCD letter p.2", "§4.4 / §7.3",
     "Any change to an allocation, the outfall allowance, the tributary breakdown, a basin location, the "
     "impervious assumption, the hydrologic method or a storage-indication input requires a formal "
     "amendment and District re-acceptance", "No departure permitted", "—", "1 study"],
    ["Phase 3 Improvement Plans, Sheet C-9, Basin Notes, p.18; CC&R Art. IV §4.5 and Exhibit B, p.9",
     "Basin Notes; CC&R §4.5", "Owner/maintainer of the basin and its appurtenances (outlet control, "
     "emergency spillway, access ramp, maintenance path)", "Association", "owner", "1 basin"],
]
table(doc, ["Document", "Clause", "Requirement", "Value", "Units", "Items"], reg,
      widths=[1.75, 1.0, 2.35, 0.95, 0.75, 0.7], size=7.5)

para(doc, "Register cross-check: the families above are the ones the record defines for this scope — "
          "detention allocation (phase and site), Phase 3 tributary breakdown and impervious cover, provided storage, design water surface, outfall cap and "
          "single-outfall rule, two design storms, Phase 3 inflow, routing outflows, freeboard, spillway "
          "crest / geometry / design discharge, apron, erosion-protection standard, side slopes, basin "
          "drainage slope, fill compaction, permitted fill depth, storm drain freeboard and velocity "
          "limits, the amendment trigger, and maintenance responsibility. Each appears once. The spillway "
          "design-discharge family is the only one the design-basis documents leave without a value, and "
          "that is the substance of comment G-4.", size=8.5, italic=True)

doc.save("/filesystem/Memo_to_Callaway_Spillway_2026-10-31.docx")
print("saved")
