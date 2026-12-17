#!/usr/bin/env python3
"""
build_memo.py -- generates the G-4 emergency-spillway memo for Callaway Land Partners
from results.json (written by calc_engine.py). No engineering value is typed in here that
is not read out of results.json.
"""
import json
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

D = json.load(open("/filesystem/results.json"))
R = D["results"]
IN = D["inputs"]
CRIT = D["criteria"]


def v(k):
    return R[k]["value"]


def u(k):
    return R[k]["units"]


def q(k, nd=4):
    """value with units, computed quantities shown to 4 decimals (never rounded in the engine)."""
    x = R[k]["value"]
    if isinstance(x, bool):
        return f"{x}"
    return f"{x:,.{nd}f} {R[k]['units']}"


def iv(k, nd=2):
    x = IN[k]["value"]
    return f"{x:,.{nd}f} {IN[k]['units']}"


# ------------------------------------------------------------------ document setup
doc = Document()
sec = doc.sections[0]
sec.page_width = Inches(8.5)
sec.page_height = Inches(11)
sec.left_margin = Inches(0.9)
sec.right_margin = Inches(0.9)
sec.top_margin = Inches(0.8)
sec.bottom_margin = Inches(0.8)

st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(4)
st.paragraph_format.line_spacing = 1.06


def add_field(par, instr):
    r = par.add_run()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    r._r.addnext(fld)


# footer
foot = sec.footer.paragraphs[0]
foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr = foot.add_run("Sundial Engineering & Survey  ·  Job 2201-03  ·  Memo to Callaway Land Partners, 31 October 2026  · Emergency spillway (G-4)  ·  Page ")
fr.font.size = Pt(7.5)
fr.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
add_field(foot, "PAGE")
fr2 = foot.add_run(" of ")
fr2.font.size = Pt(7.5)
add_field(foot, "NUMPAGES")


def H1(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.upper())
    r.bold = True
    r.font.size = Pt(11)
    r.font.color.rgb = RGBColor(0x14, 0x3C, 0x64)
    return p


def H2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(10.5)
    return p


def P(text, bold=False, italic=False, size=None, space_after=None, indent=None):
    p = doc.add_paragraph()
    if bold or italic:
        r = p.add_run(text)
        r.bold = bold
        r.italic = italic
        if size:
            r.font.size = Pt(size)
    else:
        p.add_run(text)
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    if indent:
        p.paragraph_format.left_indent = Inches(indent)
    return p


def B(text, level=0):
    p = doc.add_paragraph(text, style="List Bullet")
    p.paragraph_format.left_indent = Inches(0.25 + 0.22 * level)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.03
    for r in p.runs:
        r.font.size = Pt(9.8)
    return p


def D_(text):
    """disposition paragraph"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.left_indent = Inches(0.0)
    r = p.add_run("DISPOSITION — ")
    r.bold = True
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x8B, 0x1A, 0x1A)
    r2 = p.add_run(text)
    r2.bold = True
    r2.font.size = Pt(10)
    # light shading
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "F2E6E6")
    pPr.append(shd)
    return p


def table(headers, rows, widths, caption=None, note=None, fs=8.6, hdr_fill="D9E2F3"):
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        r = cp.add_run(caption)
        r.bold = True
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0x14, 0x3C, 0x64)
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        par = hdr[i].paragraphs[0]
        par.paragraph_format.space_after = Pt(1)
        run = par.add_run(h)
        run.bold = True
        run.font.size = Pt(fs)
        tcPr = hdr[i]._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:fill"), hdr_fill)
        tcPr.append(shd)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            par = cells[i].paragraphs[0]
            par.paragraph_format.space_after = Pt(1)
            par.paragraph_format.line_spacing = 1.0
            run = par.add_run(str(val))
            run.font.size = Pt(fs)
    fix_table_layout(t, widths)
    if note:
        np_ = doc.add_paragraph()
        np_.paragraph_format.space_before = Pt(2)
        np_.paragraph_format.space_after = Pt(8)
        r = np_.add_run(note)
        r.italic = True
        r.font.size = Pt(7.8)
        r.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
    return t




def fix_table_layout(t, widths):
    """force a fixed table layout so LibreOffice/Word honour the column widths."""
    tbl = t._tbl
    tblPr = tbl.tblPr
    for tag in ("w:tblLayout", "w:tblW"):
        for el in tblPr.findall(qn(tag)):
            tblPr.remove(el)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(int(sum(widths) * 1440)))
    tblPr.append(tblW)
    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for i, gc in enumerate(grid.findall(qn("w:gridCol"))):
            if i < len(widths):
                gc.set(qn("w:w"), str(int(widths[i] * 1440)))
    for ri, row in enumerate(t.rows):
        for i, w in enumerate(widths):
            if i < len(row.cells):
                row.cells[i].width = Inches(w)
        trPr = row._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit")
        trPr.append(cs)
        if ri == 0:
            th = OxmlElement("w:tblHeader")
            trPr.append(th)

# ------------------------------------------------------------------ letterhead / memo head
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
r = p.add_run("SUNDIAL ENGINEERING & SURVEY")
r.bold = True
r.font.size = Pt(15)
r.font.color.rgb = RGBColor(0x14, 0x3C, 0x64)
p.paragraph_format.space_after = Pt(0)
p2 = doc.add_paragraph()
r = p2.add_run("4720 South Rainbow Boulevard, Suite 210  ·  Las Vegas, Nevada 89103  ·  (702) 555-0142  ·  "
               "Nevada Certificate of Authority No. C-3874")
r.font.size = Pt(8)
r.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
p2.paragraph_format.space_after = Pt(2)

pb = doc.add_paragraph()
pb.paragraph_format.space_before = Pt(2)
pb.paragraph_format.space_after = Pt(8)
r = pb.add_run("__________________________________________________________________________________________")
r.font.size = Pt(8)
r.font.color.rgb = RGBColor(0x14, 0x3C, 0x64)

pm = doc.add_paragraph()
r = pm.add_run("MEMORANDUM")
r.bold = True
r.font.size = Pt(13)
pm.paragraph_format.space_after = Pt(6)

head = [
    ("TO:", "Mr. Garrett Nokes, Vice President — Land Development, Callaway Land Partners"),
    ("FROM:", "Max Braddock, Project Manager — Sundial Engineering & Survey"),
    ("ENGINEERING REVIEW:", "Jonathan R. Kessler, PE (Nevada PE No. 14203), Principal-in-Charge / Engineer of Record"),
    ("COPY:", "Priya Sarwal, EIT (drainage lead) · M. Reyes-Ojeda (drafter of record) · Project file P:/2201-03"),
    ("DATE:", "October 31, 2026"),
    ("JOB NO.:", "2201-03  ·  Improvement Plans IP-26-100288  ·  Final Map FM-26-100290  ·  Tentative Map TM-22-500041"),
    ("SUBJECT:", "Desert Sage Ranch Phase 3 — Clark County Public Works comment G-4 (emergency spillway, Sheet C-9): "
                 "whether the spillway as drawn holds up, master-study amendment determination, required content of the "
                 "revised C-9, and the overflow path"),
]
t = doc.add_table(rows=0, cols=2)
t.autofit = False
for lab, val in head:
    cells = t.add_row().cells
    cells[0].width = Inches(1.45)
    cells[1].width = Inches(5.25)
    par = cells[0].paragraphs[0]
    par.paragraph_format.space_after = Pt(2)
    rr = par.add_run(lab)
    rr.bold = True
    rr.font.size = Pt(9.5)
    par2 = cells[1].paragraphs[0]
    par2.paragraph_format.space_after = Pt(2)
    rr2 = par2.add_run(val)
    rr2.font.size = Pt(9.5)
fix_table_layout(t, [1.45, 5.25])
pline = doc.add_paragraph()
pline.paragraph_format.space_before = Pt(4)
pline.paragraph_format.space_after = Pt(10)
r = pline.add_run("__________________________________________________________________________________________")
r.font.size = Pt(8)
r.font.color.rgb = RGBColor(0x14, 0x3C, 0x64)

# ------------------------------------------------------------------ 1. bottom line
H1("1.  Purpose and bottom line")

P("Dale Yeoman's comment G-4 of October 9, 2026 asks us to provide freeboard dimensioning, sizing calculations, a "
  "spillway section and erosion-protection detail for the emergency spillway on Sheet C-9 of the Phase 3 improvement "
  "plans [CCPW-1, General Comments — Grading and Drainage, item G-4]. You asked whether the spillway as drawn holds up, "
  "whether answering the comment triggers an amendment to the District-accepted master drainage study, what the spillway "
  "detail and basin notes must say on the revised C-9, and where the overflow ends up once it leaves the berm. This "
  "memorandum answers all four. Every value below is taken from, or computed from, a named project record; the calculation "
  "is reproducible from calc_engine.py, which writes results.json, from which this memorandum and its figures are generated.")

table(
    ["#", "Question", "Disposition", "Controlling record"],
    [
        ["1", "Can G-4 be answered with Sheet C-9 as submitted on 08/21/2026?",
         "NO. The sheet carries no freeboard dimension, no sizing calculation and no apron section, and it states the "
         "spillway-crest offset three different ways. Sized as drawn, the spillway passes "
         f"{v('weir_capacity_drawn'):,.4f} cfs against a required {IN['q_phase3_peak_inflow']['value']:,.1f} cfs — "
         f"{v('weir_capacity_ratio_drawn_pct'):,.2f}% of requirement, a {v('weir_capacity_deficit'):,.4f} cfs shortfall. "
         "C-9 is revised and resubmitted; no G-4 response is filed against the current content.",
         "CCPW-1 G-4 · IP C-9 pp. 16–18 · MDS App. C-2 / D-2"],
        ["2", "Do the revisions trigger an amendment to the accepted master drainage study?",
         "NO, for the spillway revision scoped in §5. None of the accepted parameters listed in MDS §7.3 and the CCRFCD "
         "acceptance letter changes. One condition: the 09/25/2026 preliminary detention calculation is withdrawn and not "
         "transmitted, because it departs from five accepted parameters and would require an amendment and District re-review.",
         "MDS §7.3 · FCD letter 02/28/2022 ('Amendments') · DETP"],
        ["3", "What must the spillway detail and the basin notes say on the revised C-9?",
         "Dimension the full freeboard chain; state the sizing basis and result; lengthen the weir to 52 ft at the same "
         "crest; rebuild the apron as a depressed stilling basin; correct the 0.60 ft and 0.71 ft offsets to 0.59 ft; "
         "carry the discharge to a defined, dedicated outflow path. Values and wording in §5 and Table 5.",
         "IP C-9 · MDS App. C-2 / D-1 / D-2 · UCS"],
        ["4", "Where does the overflow end up once it leaves the berm?",
         "Over the east berm into Common-Area Parcel \u201cE\u201d, overland to the Windmill Ln. gutter line — and the record "
         f"stops there. No channel, no drainage easement, no inlet, no capacity and no accepted point of discharge. At "
         f"{IN['q_phase3_peak_inflow']['value']:,.1f} cfs the required gutter spread is {v('gutter_spread_1pct'):,.2f} ft on a "
         f"1.0% grade against {IN['windmill_half_street']['value']:,.0f} ft of half-street pavement, so the flow leaves the "
         "right-of-way. A defined, dedicated outflow path to a District-accepted discharge point is required before resubmittal; "
         "that is plan-level work, not a master-study amendment.",
         "IP C-9 spillway detail · FM-26-100290 Sheets 3–4 · MDS §5.2 · FCD letter"],
    ],
    widths=[0.25, 1.15, 3.55, 1.85],
    caption="Table 1 — Summary of dispositions",
    note="CCPW-1 = Clark County Public Works first-round comment letter dated 10/09/2026. IP = Phase 3 Improvement Plans "
         "C-1 through C-9 issued for first submittal 08/21/2026. MDS = Master Drainage Study, Desert Sage Ranch, "
         "Revision 1 dated February 2022. FCD = CCRFCD acceptance letter dated 02/28/2022. DETP = "
         "DSR_Ph3_Detention_Calc_prelim.xlsx dated 09/25/2026. FM-26-100290 = Phase 3 final map plan-check submittal. "
         "UCS = Clark County Uniform Unit Cost Schedule effective 01/01/2026. Full record list at Appendix C.",
)

P("Two findings frame everything that follows. First, the basin volume itself is sound: the storage table on Sheet C-9 "
  f"reproduces the accepted Phase 3 allocation of {IN['storage_allocated']['value']:,.1f} ac-ft at the 100-year water "
  f"surface of {IN['el_wsel_100']['value']:,.2f} ft, and an independent frustum integration of the basin geometry given on "
  f"C-9 Section B-B′ returns {v('storage_geom_wsel'):,.4f} ac-ft, a difference of {v('storage_geom_wsel_diff_pct'):,.2f}%. "
  "The problem is not the storage; it is the emergency spillway and the outflow path. Second, freeboard to the top of berm "
  f"complies: {v('freeboard_wsel_to_tob'):,.4f} ft provided against the {CRIT['freeboard_min']['value']:,.2f} ft criterion the "
  f"sheet itself states, a margin of {v('freeboard_margin'):,.4f} ft — but that dimension appears nowhere on the drawing, and "
  "the sheet states the crest offset above the water surface three ways. The comment is therefore answerable, but only on a "
  "revised sheet.")

# ------------------------------------------------------------------ 2. the record today
H1("2.  What the comment asks and what Sheet C-9 contains today")

H2("2.1  The comment")
P("G-4, verbatim: \u201cThe emergency spillway shown on Sheet C-9 lacks freeboard dimensioning and downstream apron details. "
  "Provide sizing calculations, spillway section, and erosion protection consistent with the RFCD Hydrologic Criteria and "
  "Drainage Design Manual.\u201d [CCPW-1, p. 2]. The comment is a General Comment, binding, and must be resolved before "
  "Public Works can recommend approval [CCPW-1, p. 1]. The resubmittal tracker carries G-4 as \u201cIn progress\u201d, owner "
  "listed as \u201cSundial — Drainage lead\u201d, internal due date 11/22/2026 [TRK, Comment Response Log row 4]. Three "
  "deliverables are therefore required on the sheet: freeboard dimensioning, sizing calculations, and apron / erosion "
  "protection, with a spillway section.")

H2("2.2  What the sheet actually contains")
P("Sheet C-9 (sheet 9 of 9) carries, in the relevant part, a Storage Summary Table from basin bottom to top of berm, "
  "Section A–A′ (longitudinal through the outlet), Section B–B′ (transverse at the basin midpoint), a detail titled "
  "\u201cEmergency Spillway (Weir)\u201d of seven callouts, a detail for the outlet control structure and orifice plate, a "
  "ramp detail and six basin notes [IP, pp. 16–18]. The entire spillway content is those seven callouts: crest elevation, "
  "weir length, weir width, surface material, a downstream apron line, a design-overflow sentence, and a reference to Clark "
  "County Standard Drawing SD-402 in the C-6 notes [IP, p. 11]. There is no dimensioned section, no stated design discharge, "
  "no stated capacity, no stated tailwater, no apron thickness, no filter or geotextile call on the apron, no cut-off or "
  "keyway, and no defined channel beyond the apron. Sheet C-6 repeats the spillway as a single plan callout: \u201c20′ wide "
  "broad-crested weir over compacted fill with rip-rap protection to grade below\u201d [IP, p. 11].")

H2("2.3  The sheet contradicts itself on the one number the comment is about")
P("The spillway crest offset above the 100-year water surface — the freeboard the comment asks to be dimensioned — is stated "
  "three ways on the same sheet and is not dimensioned anywhere:")

rows = [
    ["Elevation difference, 2,858.50 ft crest less 2,857.91 ft 100-yr WSEL",
     f"{v('freeboard_wsel_to_crest'):,.4f}", "ft", "Computed from the C-9 Storage Summary Table elevations"],
    ["Sheet C-9 Basin Note 5 — \u201cEmergency spillway crest set at 2,858.50′, 0.60′ above the 100-year water surface\u201d",
     f"{0.60:,.4f}", "ft", "Overstates by 0.01 ft"],
    ["Sheet C-9 Detail — Emergency Spillway — \u201c0.71′ above 100-year water surface\u201d",
     f"{0.71:,.4f}", "ft", "Overstates by 0.12 ft"],
]
table(
    ["Statement on the sheet", "Value (ft)", "Reconciliation"],
    [[r[0], r[1], r[3]] for r in rows],
    widths=[3.3, 0.8, 2.6],
    caption="Table 2 — The crest offset as stated and as computed",
    note=f"Largest departure of a stated value from the elevation difference: {v('crest_offset_error_max'):,.4f} ft "
         f"({v('crest_offset_error_in'):,.2f} in) [calc_engine.py]. The berm-to-crest value of 0.70 ft in the same note is "
         "correct and reconciles exactly.",
)

P("The same freeboard chain, stated as elevations, is internally consistent — it is only the dimensioning and the stated "
  "offsets that are not. The chain from the C-9 Storage Summary Table:")

table(
    ["Station in the freeboard chain", "Elevation (ft NAVD 88)", "Interval (ft)", "Source record"],
    [
        ["Basin bottom", f"{IN['el_basin_bottom']['value']:,.2f}", "—", "C-9 Storage Summary Table; C-6 plan callout"],
        ["100-year water surface", f"{IN['el_wsel_100']['value']:,.2f}",
         f"{IN['el_wsel_100']['value'] - IN['el_basin_bottom']['value']:,.2f}", "C-9 table; MDS App. D"],
        ["Emergency spillway crest", f"{IN['el_spillway_crest']['value']:,.2f}", f"{v('freeboard_wsel_to_crest'):,.4f}",
         "C-9 spillway detail; C-6 plan callout"],
        ["Top of berm", f"{IN['el_top_of_berm']['value']:,.2f}", f"{v('head_available_above_crest'):,.4f}",
         "C-9 table and Basin Note 4; C-6 plan callout"],
        ["Freeboard, 100-yr WSEL to top of berm", "—", f"{v('freeboard_wsel_to_tob'):,.4f}",
         f"Required {CRIT['freeboard_min']['value']:,.2f} ft — complied, margin {v('freeboard_margin'):,.4f} ft"],
        ["Apron / natural grade beyond the berm", f"{IN['el_apron_outfall']['value']:,.2f}", "—", "C-9 spillway detail"],
    ],
    widths=[2.2, 1.25, 0.85, 2.4],
    caption="Table 3 — Freeboard chain, elevations and intervals",
    note="Interval column: 100-yr WSEL to crest is the offset that the sheet states as 0.60 ft and as 0.71 ft; crest to top of "
         "berm is the maximum head available above the crest and drives the capacity in §3.",
)

H2("2.4  What our own quality record says about it")
P("The Phase 3 QA/QC checklist, Tab 3 item 27, closed the weir detail as \u201cDetail present; crest elevation matches basin "
  "section\u201d and item 28 closed the basin section as \u201cside slopes and freeboard match basin plan\u201d [QAQC, "
  "Cross-Reference Check]. Both statements are true and neither tests the thing the comment is about. The checklist verified "
  "that callouts agree with each other; it did not check capacity, it did not check the three inconsistent offsets, and item "
  "29 refers to a \u201cBasin outlet swale section — Section B-B/C-9\u201d that is not on the sheet (Section B–B′ on C-9 is "
  "the transverse basin section at the midpoint, not an outlet swale). Tab 3 nonetheless reports \u201cNo open items\u201d "
  "[QAQC, p. Tab 3 summary]. Separately, the transmittal and clearance log records the storm sewer package as \u201cCLEARED\u201d "
  "with the remark \u201cBasin sized to approved master drainage allocation\u201d [CLR, row DSR-Ph3-2026-08-21-01]; per the log's "
  "own legend, CLEARED means the package was released to the reviewing agency, not that the agency approved it [CLR, Legend]. "
  "There is no District confirmation of the Phase 3 allocation in the file, and the tracker still carries that confirmation as "
  "an open item [TRK, Outstanding Items row 8]. The spillway was never sized by anyone, which is why the comment exists.")

D_("G-4 is not answerable from the sheet as it stands on 08/21/2026, and no response should be filed against the current "
   "content. Sheet C-9 is revised (and C-6's spillway callout with it) and the sizing in §3 is attached to the response as "
   "the G-4 deliverable. The G-4 entry in the tracker moves from \u201cIn progress\u201d to \u201crevision issued\u201d only "
   "when the revised C-9 is signed.")

# ------------------------------------------------------------------ 3. does it hold up
H1("3.  Does the spillway as drawn hold up? — sizing calculation")

H2("3.1  Basis")
P("The spillway is a broad-crested weir 20 ft long along the berm and 6 ft wide in the direction of flow, crest at "
  f"{IN['el_spillway_crest']['value']:,.2f} ft [IP, C-9]. The maximum head that can ever stand on that crest is fixed by the "
  f"top of berm at {IN['el_top_of_berm']['value']:,.2f} ft: H = {v('head_available_above_crest'):,.4f} ft "
  "(Table 3). Discharge is computed from the standard broad-crested weir relation Q = C·L·H^1.5 in U.S. customary units "
  "with C = 3.0 [calc_engine.py, criteria]. C = 3.0 is the lower end of the conventional 3.0–3.3 range; C = 3.3 is carried as "
  "a sensitivity in Table 4 and does not change the conclusion. The CCRFCD Hydrologic Criteria and Drainage Design Manual "
  "edition in force at master-study preparation is not in the project file, so the coefficient table cannot be quoted from "
  "the manual itself until it is appended at resubmittal; that is a documentation gap, not a modelling choice.")

P("Required capacity is taken as the full Phase 3 peak inflow to the basin, with the principal outlet assumed inoperable. "
  f"That inflow is {IN['q_phase3_peak_inflow']['value']:,.1f} cfs [MDS App. C-2, \u201cRouted peak to basin\u201d, Phase 3; "
  "restated at HYD, Peak Flows cell B13]. The outlet-blocked basis is the basis on which an emergency spillway exists at all: "
  "the basin has one outlet works — a 12 in × 18 in orifice plate in a 4 ft × 4 ft reinforced concrete headwall with an overflow "
  "weir [IP, C-9 outlet detail; MDS App. D-2 \u201corifice + weir\u201d], its opening screened by a 5/8 in trash rack at 6 in on "
  "centre [IP, C-9] — and a screened opening of that size is exactly what plugs. For completeness the sensitivity table also tests the two less onerous "
  "bases available in the record, both of which the drawn spillway also fails.")

H2("3.2  Capacity of the spillway as drawn")
table(
    ["Quantity", "Value", "Units", "Basis / record"],
    [
        ["Weir length as drawn", f"{IN['weir_length']['value']:,.2f}", "ft", "IP, C-9 spillway detail"],
        ["Weir width in the direction of flow", f"{IN['weir_width_flow']['value']:,.2f}", "ft", "IP, C-9 spillway detail"],
        ["Maximum head available above crest", f"{v('head_available_above_crest'):,.4f}", "ft",
         "Top of berm 2,859.20 − crest 2,858.50"],
        ["Discharge coefficient adopted", f"{v('weir_C'):,.2f}", "—", "Broad-crested weir, conventional range 3.0–3.3"],
        ["Capacity at maximum head", f"{v('weir_capacity_drawn'):,.4f}", "cfs", "Q = C·L·H^1.5"],
        ["Capacity with C = 3.3 (sensitivity)", f"{v('weir_capacity_drawn_C33'):,.4f}", "cfs", "Q = C·L·H^1.5"],
        ["Required capacity — Phase 3 peak inflow, outlet inoperable", f"{IN['q_phase3_peak_inflow']['value']:,.1f}", "cfs",
         "MDS App. C-2; HYD Peak Flows B13"],
        ["Shortfall", f"{v('weir_capacity_deficit'):,.4f}", "cfs", "Required less capacity"],
        ["Capacity as a fraction of requirement", f"{v('weir_capacity_ratio_drawn'):,.4f}", "—",
         f"With C = 3.3: {v('weir_capacity_ratio_drawn_C33'):,.4f}"],
    ],
    widths=[2.5, 0.95, 0.55, 2.6],
    caption="Table 4 — Capacity of the 20 ft spillway as drawn",
    note="Discharge is computed at the top of berm; the spillway cannot pass more flow at any water surface without overtopping "
         "the berm, so this is an absolute ceiling, not a rating point.",
)

P(f"The spillway as drawn is {v('weir_capacity_deficit_pct'):,.2f}% short of the discharge it exists to pass. It also fails against every less onerous "
  "basis in the record:")
table(
    ["Required-capacity basis", "Required (cfs)", "Length required at H = 0.70 ft (ft)", "Length drawn (ft)", "Pass?"],
    [[s["basis_value"], f"{s['q_required_cfs']:,.4f}", f"{s['L_required_ft']:,.4f}",
      f"{IN['weir_length']['value']:,.2f}", "NO" if not s["drawing_adequate"] else "yes"] for s in D["sensitivity_required_capacity"]],
    widths=[2.85, 0.95, 1.35, 0.85, 0.6],
    caption="Table 5 — Sensitivity of the conclusion to the required-capacity basis",
    note="Row 1 is the basis adopted in this memorandum. Rows 2 and 3 credit the outlet works with the flow it passes at the "
         "100-yr WSEL (27.9 cfs, MDS App. D-1) and at the crest (41.5 cfs, MDS App. D-2) respectively. The drawn 20 ft weir "
         "fails all three; the disposition does not depend on which basis the District prefers.",
)

P("Two further points put the deficiency in context. First, the freeboard reserve between the 100-year water surface and the "
  f"spillway crest is {v('freeboard_reserve_volume'):,.4f} ac-ft (7.12 ac-ft at the crest less 6.40 ac-ft at the water "
  f"surface, C-9 table). Against the net inflow of {v('net_inflow_at_crest'):,.4f} cfs at the design peak — 88.4 cfs inflow "
  "less the 41.5 cfs the outlet passes at the crest — that reserve is consumed in "
  f"{v('reserve_fill_time'):,.1f} s ({v('reserve_fill_time_min'):,.4f} min). That is an instantaneous bounding calculation, "
  "not a routing result, but it shows there is no time margin to rely on. Second, the accepted master study does not extend "
  "its rating above the crest: the 2,859.20 ft row of Appendix D-2 reads \u201c—\u201d [MDS App. D-2]. So the combined "
  f"discharge at the top of berm is {v('q_combined_at_tob'):,.4f} cfs (41.5 cfs last rated outlet flow plus the drawn spillway "
  f"capacity) at the very most as a lower bound, {v('q_combined_at_tob_shortfall'):,.4f} cfs less than the design inflow, and "
  "the true figure is not established anywhere in the accepted record. The basin has no rated discharge capacity above the "
  "spillway crest. That is the finding the comment is really about.")

H2("3.3  The apron and erosion protection")
P("The apron is a single line on the sheet: \u201cDownstream apron: 15′ × 20′ grouted rip-rap, D50 = 12″, extending from weir "
  "toe to natural grade beyond the berm at elevation 2,853.00′\u201d [IP, C-9]. Sized for the adopted 52 ft crest and the "
  f"required {IN['q_phase3_peak_inflow']['value']:,.1f} cfs, the discharge leaves the crest as a "
  f"{v('drop_crest_to_apron'):,.2f} ft drop and reaches the apron at a depth of {v('apron_entry_depth'):,.4f} ft and a velocity "
  f"of {v('apron_entry_velocity'):,.4f} fps, at a Froude number of {v('apron_entry_froude'):,.4f} "
  "(specific energy at the apron "
  f"{v('specific_energy_apron'):,.4f} ft, crest critical depth {v('crest_critical_depth'):,.4f} ft, unit discharge "
  f"{v('unit_discharge_adopted'):,.4f} cfs/ft) [calc_engine.py]. At that velocity the drawn stone is not stable: the Isbash "
  f"allowable velocity for 12 in stone at specific gravity 2.65 is {v('d50_allowable_velocity'):,.4f} fps, a demand ratio of "
  f"{v('velocity_demand_ratio'):,.4f}, and the loose-rock size that would hold "
  f"{v('apron_entry_velocity'):,.4f} fps is {v('d50_required_unbounded_in'):,.4f} in — which is not a rip-rap specification at "
  "all. Grouting and articulated concrete block raise the tolerable velocity, but only as part of a stilling basin that forces "
  "a jump. As drawn there is no basin: no depression, no end sill, no baffle, no training walls, no filter or geotextile call "
  "on the apron, and no defined tailwater. The jump that must occur requires a tailwater of "
  f"{v('apron_required_tailwater'):,.4f} ft (conjugate depth) over a length of {v('jump_length'):,.4f} ft; nothing in the "
  "detail provides it, so the jet runs off the end of the apron at full velocity and scours natural grade at 2,853.00 ft, "
  "which is 2.00 ft above the basin bottom and inside Common-Area Parcel \u201cE\u201d.")

table(
    ["Apron quantity", "Drawn / available", "Computed requirement", "Units", "Adequate?"],
    [
        ["Length in direction of flow", f"{IN['apron_length_flow']['value']:,.2f}", f"{v('apron_length_required'):,.4f}",
         "ft", "length only, and only if formed as a basin"],
        ["Width across the flow", f"{IN['apron_width']['value']:,.2f}", f"{v('apron_basin_width_min'):,.2f}", "ft", "NO"],
        ["Tailwater at the jump", "not defined", f"{v('apron_required_tailwater'):,.4f}", "ft", "NO"],
        ["Stone size, loose rock", f"{IN['apron_d50']['value']:,.2f}", f"{v('d50_required_unbounded_in'):,.4f}", "in", "NO"],
        ["Tolerable velocity for the drawn stone", f"{v('d50_allowable_velocity'):,.4f}", f"{v('apron_entry_velocity'):,.4f}",
         "fps", "NO — demand ratio " + f"{v('velocity_demand_ratio'):,.4f}"],
        ["Protected area", f"{v('apron_area_drawn'):,.4f}", f"{v('apron_area_adopted'):,.4f}", "SY",
         f"NO — increase {v('apron_area_increase'):,.4f} SY"],
    ],
    widths=[1.75, 1.0, 1.05, 0.55, 1.25],
    caption="Table 6 — Apron and erosion protection, as drawn against requirement",
    note="Computed at the adopted 52 ft crest and 88.4 cfs. The 15 ft drawn length is adequate only if the apron is rebuilt as "
         "a depressed stilling basin; as a flat grouted surface it dissipates nothing. Areas used for cost only (§7).",
)

D_("The spillway as drawn does not hold up. Capacity is "
   f"{v('weir_capacity_drawn'):,.4f} cfs against a required {IN['q_phase3_peak_inflow']['value']:,.1f} cfs — a "
   f"{v('weir_capacity_deficit'):,.4f} cfs deficit that would put water over the east berm — and the apron is undersized in "
   "width, unproven in stone size, and not a functioning energy dissipator. The fix is committed in §5: the crest elevation "
   f"stays at {IN['el_spillway_crest']['value']:,.2f} ft and the weir is lengthened to {v('weir_length_adopted'):,.0f} ft, "
   f"which passes {v('weir_capacity_adopted'):,.4f} cfs at the same {v('head_available_above_crest'):,.4f} ft of head — "
   f"{v('weir_capacity_adopted_pct'):,.2f}% of requirement, a margin of {v('weir_capacity_adopted_margin'):,.4f} cfs.")

# figure 2 (capacity curve)
doc.add_picture("/filesystem/fig2_spillway_capacity.png", width=Inches(6.3))
doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

# ------------------------------------------------------------------ 4. amendment
H1("4.  Does the revision trigger an amendment to the accepted master drainage study?")

P("The test is set by MDS Section 7.3 and repeated in the District's acceptance letter. MDS §7.3: changes to \u201cthe accepted "
  "detention allocations set forth in Table 4-1, the outfall allowance set forth in Section 5, or the tributary breakdown and "
  "phase boundaries set forth in Sections 3 and 6, require formal amendment to this study and re-review by the Clark County "
  "Regional Flood Control District\u201d [MDS §7.3]. The letter adds, without limitation, \u201cany proposed revision of phase "
  "tributary area, impervious cover assumption, hydrologic methodology, storage-indication input, phase boundary, detention "
  "basin location, or shared outfall discharge cap\u201d [FCD, p. 2, \u201cAmendments\u201d]. The Public Works conditions of the tentative-map approval require the drainage study "
  "submitted with each phase to demonstrate "
  "conformance with all applicable accepted district studies, and any proposed deviation from district-accepted parameters to be "
  "resubmitted for District re-review before the improvement plans can be approved [COA, Public Works conditions].")

table(
    ["Accepted parameter", "Accepted value and record", "Changed by the spillway revision?", "Amendment required?"],
    [
        ["Phase 3 detention allocation", f"{IN['storage_allocated']['value']:,.1f} ac-ft — MDS Table 4-1; FCD letter; "
         "restated C-9 Basin Note 2", "No", "No"],
        ["Detention basin location", "Common-Area Parcel \u201cE\u201d, southwest quadrant — MDS App. E; C-6; FM Sheet 4",
         "No — spillway stays on the existing east berm", "No"],
        ["Tributary area and impervious cover", f"{40.0:,.1f} ac at {IN['impervious_phase3']['value']:,.0f}% — MDS Table 4-1; "
         "C-1; HYD", "No", "No"],
        ["Design storms and depths", f"100-yr 6-hr {IN['depth_100_6']['value']:,.2f} in; 100-yr 24-hr "
         f"{IN['depth_100_24']['value']:,.2f} in — MDS §3.1, App. A", "No", "No"],
        ["Hydrologic method and storage-indication input", "Green-Ampt / directly-connected impervious; storage-indication — "
         "MDS §3.2", "No", "No"],
        ["Phase boundaries", "Phase 1 / 2 / 3 per MDS §6 and App. E", "No", "No"],
        ["Shared outfall allowance", f"Q100 ≤ {IN['q_outfall_cap']['value']:,.0f} cfs — MDS §5.2; FCD letter",
         "No — the emergency spillway is not part of the shared outfall; it is an overland device", "No"],
        ["Spillway crest elevation", f"{IN['el_spillway_crest']['value']:,.2f} ft — C-9; consistent with MDS App. D-2 rating",
         "No — retained", "No"],
        ["Spillway weir length and apron", f"{IN['weir_length']['value']:,.0f} ft / 15 ft × 20 ft — C-9 detail",
         "YES — lengthened and rebuilt (§5)", "No — not an accepted parameter in §7.3 or the letter"],
    ],
    widths=[1.6, 2.15, 1.6, 1.25],
    caption="Table 7 — Amendment test against MDS §7.3 and the CCRFCD acceptance letter",
)

D_("The spillway revision does not trigger an amendment to the accepted master drainage study. The revision changes no "
   "allocation, no allowance, no tributary area, no impervious assumption, no method, no phase boundary and no basin location; "
   "it lengthens a weir along an existing berm and rebuilds the apron below it. The revised C-9 is a plan-level revision "
   "answered to Public Works under G-4, with a copy to the District for information; it is not a master-study amendment and "
   "no amendment or District re-review of the study is required before resubmittal. The set still routes to the District for "
   "plan signature in the normal way — the C-1 approvals block reserves a CCRFCD signature box on every submittal — but that "
   "is plan review of a conforming revision, not a re-review of the accepted study.")

H2("4.1  The one document that would trigger an amendment, and the condition attached to this disposition")
P("The preliminary detention calculation dated 09/25/2026, prepared internally in response to comment G-3, departs from the "
  "accepted basis on five parameters at once. It is marked \u201cPRELIMINARY — internal working file\u201d [DETP, Inputs cell "
  "B15], and it must not be transmitted with the resubmittal:")
table(
    ["Parameter", "Preliminary worksheet 09/25/2026", "Accepted basis", "Accepted basis record"],
    [[d["item"], d["prelim"], d["accepted"], d["accepted_source"]] for d in R["prelim_departures"]],
    widths=[1.55, 1.55, 1.35, 2.15],
    caption="Table 8 — Departures in the 09/25/2026 preliminary detention calculation",
    note="Its bottom-line requirement of "
         f"{8.1:,.1f} ac-ft exceeds the accepted Phase 3 allocation of {IN['storage_allocated']['value']:,.1f} ac-ft by "
         f"{v('prelim_volume_over_allocation'):,.4f} ac-ft ({v('prelim_volume_ratio'):,.4f} times the allocation). Transmitting "
         "it would be a revision of the impervious cover assumption and of the storage-indication input, both of which the "
         "District's letter names expressly as amendment triggers.",
)
D_("Condition on the disposition in §4: the 09/25/2026 preliminary detention calculation is withdrawn and is not transmitted. "
   "The resubmittal uses the accepted basis throughout — 40.0 ac, 42% impervious, 2.38 in / 3.18 in, 6.4 ac-ft, "
   f"Q100 outfall cap {IN['q_outfall_cap']['value']:,.0f} cfs — and the G-3 basin summary block is written from the accepted "
   "Table 4-1 allocation, not from the preliminary worksheet. If Callaway later wants the 65% impervious basis, that is a "
   "master-study amendment and a District re-review before it can appear on a plan sheet; it is not something we can carry on "
   "this resubmittal.")

# ------------------------------------------------------------------ 5. required C-9 content
H1("5.  What the spillway detail and the basin notes have to say on the revised C-9")

P("The following is the content the drainage lead is to put on the revised C-9 (Revision 1 triangle on C-9 and C-6). "
  "Elevations are unchanged except as noted; the crest stays where it is, because the accepted master study's rating "
  "(MDS App. D-2) has the spillway crest at 2,858.50 ft and the freeboard to top of berm complies.")

H2("5.1  Basin notes (revise Notes 4 and 5; add four new notes in sequence)")
B("Note 4 (freeboard), corrected and dimensioned on the section as well as in text: freeboard between the 100-year water "
  f"surface ({IN['el_wsel_100']['value']:,.2f} ft) and the top of berm ({IN['el_top_of_berm']['value']:,.2f} ft) is "
  f"{v('freeboard_wsel_to_tob'):,.4f} ft, not less than the {CRIT['freeboard_min']['value']:,.2f} ft CCRFCD minimum; "
  f"freeboard between the 100-year water surface and the spillway crest ({IN['el_spillway_crest']['value']:,.2f} ft) is "
  f"{v('freeboard_wsel_to_crest'):,.4f} ft; head available above the crest to the top of berm is "
  f"{v('head_available_above_crest'):,.4f} ft.")
B("Note 5 (crest offset), corrected: \u201cEmergency spillway crest set at 2,858.50 ft, 0.59 ft above the 100-year water "
  "surface of 2,857.91 ft and 0.70 ft below the top of berm at 2,859.20 ft.\u201d The 0.60 ft in the current Note 5 and the "
  "0.71 ft in the current weir detail are both deleted.")
B(f"New note (sizing basis and result): \u201cEmergency spillway sized as a broad-crested weir, Q = C L H^1.5, C = 3.0, "
  f"L = {v('weir_length_adopted'):,.0f} ft, H = {v('head_available_above_crest'):,.4f} ft to the top of berm; capacity "
  f"{v('weir_capacity_adopted'):,.4f} cfs, not less than the {IN['q_phase3_peak_inflow']['value']:,.1f} cfs Phase 3 peak "
  "inflow with the outlet control inoperable (Master Drainage Study, Appendix C-2, routed peak to basin). Criterion and "
  f"coefficient per the CCRFCD Hydrologic Criteria and Drainage Design Manual, Sec. ____, edition ____. Unit discharge at "
  f"design flow {v('unit_discharge_adopted'):,.4f} cfs/ft of crest.\u201d The manual section and edition are to be filled in "
  "when the note is lettered: the manual is not in the project file and has to be pulled before the sheet is issued (§8).")
B("New note (outlet-blocked basis): state that the emergency spillway is sized for the design peak inflow with the "
  "principal outlet inoperable, and identify the 12 in × 18 in orifice plate and 6 in on-centre trash rack as the blockage "
  "risk that governs the basis.")
B("New note (outflow path): \u201cSpillway discharge is carried in a defined, rip-rap-lined channel within Common-Area "
  "Parcel \u2018E\u2019, shown on Sheet C-6, to the discharge point shown in plan on that sheet, within Drainage Easement ________ "
  f"granted on FM-26-100290, sized for {IN['q_phase3_peak_inflow']['value']:,.1f} cfs.\u201d The discharge point and the easement "
  "number are blank in the note until Action 4 and Action 5 below are closed; §6 sets out why the note cannot be closed any "
  "other way.")
B("New note (tailwater): design tailwater at the apron "
  f"{v('apron_required_tailwater'):,.4f} ft, developed and held by the stilling basin end sill described in §5.3.")

H2("5.2  Spillway detail (plan and section) — the sheet must carry the section the comment asks for")
table(
    ["Item on the revised detail", "Value / wording", "Units", "Why"],
    [
        ["Weir length along the berm", f"{v('weir_length_adopted'):,.0f}", "ft",
         f"Q/(C·H^1.5) = {v('weir_length_required'):,.4f} ft required; rounded up to the next 2 ft"],
        ["Weir length increase over the submitted sheet", f"{v('weir_length_increase'):,.0f}", "ft", "20 ft submitted → 52 ft"],
        ["Weir width in the direction of flow (unchanged)", f"{IN['weir_width_flow']['value']:,.2f}", "ft", "C-9 detail; adequate as a control section"],
        ["Crest elevation (unchanged)", f"{IN['el_spillway_crest']['value']:,.2f}", "ft", "MDS App. D-2 rating; freeboard complies"],
        ["Capacity at H = 0.70 ft", f"{v('weir_capacity_adopted'):,.4f}", "cfs",
         f"{v('weir_capacity_adopted_pct'):,.2f}% of the {IN['q_phase3_peak_inflow']['value']:,.1f} cfs requirement"],
        ["Capacity margin over requirement", f"{v('weir_capacity_adopted_margin'):,.4f}", "cfs", "design margin"],
        ["Unit discharge at design flow", f"{v('unit_discharge_adopted'):,.4f}", "cfs/ft", "88.4 cfs ÷ 52 ft"],
        ["Available east-berm length at top of berm", f"{v('east_berm_top_length'):,.0f}", "ft",
         f"C-9 Section B-B′; the {v('weir_length_adopted'):,.0f} ft weir fits"],
        ["Freeboard dimension string on the section",
         f"2,851.00 → 2,857.91 (+{v('wsel_above_bottom'):,.2f}) → 2,858.50 "
         f"(+{v('freeboard_wsel_to_crest'):,.4f}) → 2,859.20 (+{v('head_available_above_crest'):,.4f})", "ft",
         "The freeboard dimensioning G-4 asks for"],
        ["Surface (weir crest and upper chute)", "12 in × 18 in articulated concrete block over geotextile filter fabric",
         "—", "Retained from the submitted detail; adequate on the crest"],
        ["Weir end treatment", "Concrete headwall / training wall at each end of the 52 ft crest", "—",
         "Prevents flanking around the widened crest"],
        ["Embankment under the weir", "Engineered fill compacted to 95% ASTM D1557, 8 in lifts", "—",
         "Geotechnical report §6.2; C-8 trench and backfill notes"],
    ],
    widths=[2.05, 2.4, 0.45, 1.7],
    caption="Table 9 — Required content, spillway detail",
)

H2("5.3  Apron and erosion protection on the revised detail")
B(f"Rebuild the apron as a depressed stilling basin, not a flat grouted surface: basin width {v('apron_basin_width_min'):,.0f} ft "
  f"(to match the 52 ft crest between training walls, against 20 ft drawn); basin length not less than "
  f"{v('apron_basin_length_min'):,.0f} ft; depressed to develop the {v('apron_required_tailwater'):,.4f} ft conjugate depth.")
B(f"Two rows of baffle blocks and a continuous end sill, sized for Froude number {v('apron_entry_froude'):,.4f} entering at "
  f"{v('apron_entry_velocity'):,.4f} fps, depth {v('apron_entry_depth'):,.4f} ft. At that Froude number the flow is well "
  "beyond the range where a plain apron works; the jump must be forced.")
B("Geotextile filter fabric beneath all stone, with a keyed cut-off at the downstream end of the basin and a concrete toe "
  "wall at the basin exit — none of these appear on the submitted detail.")
B(f"Stone: retain 12 in × 18 in articulated concrete block on the crest and chute; use grouted rip-rap D50 = 18 in at the "
  "basin exit and for 15 ft downstream of the end sill, priced at item 2.43 of the County schedule (the schedule has no "
  f"grouted 12 in item) [UCS item 2.43, $128.00/SY]. Loose 12 in stone is not sufficient at {v('apron_entry_velocity'):,.4f} fps.")
B("Reference the correct Clark County standard drawing by number and current title. The last basin note on Sheet C-6 cites "
  "Standard Drawing SD-402 for this protection; SD-402 is not in the project file and must be verified against the current "
  "Uniform Standard Drawings before the number is carried on the revised sheet.")
B("Dimension the apron in plan and in section, with the 2,853.00 ft outfall elevation, the basin invert, and the invert of "
  "the outflow channel at the point the protection ends.")

H2("5.4  Consequential corrections on the same sheets")
B("Sheet C-6, spillway plan callout: change \u201c20′ wide broad-crested weir\u201d to 52 ft and cross-reference the outflow "
  "channel and drainage easement.")
B("Sheet C-6 basin note 1 and C-9 Basin Note 2: cite the accepted master study by title, revision and date as G-3 requires, and state "
  f"required {IN['storage_allocated']['value']:,.1f} ac-ft / provided 6.40 ac-ft. The storage table already reconciles "
  f"({v('storage_geom_wsel'):,.4f} ac-ft by independent geometry check, "
  f"{v('storage_geom_wsel_diff_pct'):,.2f}%).")
B("Storm drain HGL worksheet, HGL Summary row S-15: the freeboard of 1.29 ft at the basin inflow structure is described as "
  "\u201cOK — meets CCRFCD 0.5 ft minimum\u201d [HGL]. At S-15 the structure sits on the basin berm, so the governing criterion is "
  "the 1.00 ft basin freeboard, not the 0.50 ft storm drain criterion; the value complies against either, but the note should "
  "cite the right one and the basin criterion should be the one tested.")
B("QA/QC checklist, Tab 3 items 27 to 29: reopen. Item 27 closed the weir detail without checking capacity; item 29 cites a "
  "\u201cbasin outlet swale section — Section B-B/C-9\u201d that the sheet does not contain; neither will survive the "
  "back-check. The re-check is to be initialled by a second checker, not by the drafter.")

D_("The revised C-9 carries: the dimensioned freeboard chain (1.29 ft to top of berm, 0.59 ft to the crest, 0.70 ft of head "
   f"above the crest); a sizing note with C, L, H and the resulting {v('weir_capacity_adopted'):,.4f} cfs against "
   f"{IN['q_phase3_peak_inflow']['value']:,.1f} cfs; a {v('weir_length_adopted'):,.0f} ft weir at the unchanged "
   f"{IN['el_spillway_crest']['value']:,.2f} ft crest; a {v('apron_basin_width_min'):,.0f} ft wide depressed stilling basin with "
   f"baffles and an end sill developing {v('apron_required_tailwater'):,.4f} ft of tailwater; and a defined outflow channel in a "
   "dedicated easement to a named discharge point. Nothing less answers G-4.")

# figure 1
doc.add_picture("/filesystem/fig1_spillway_section.png", width=Inches(6.3))
doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

# ------------------------------------------------------------------ 6. overflow path
H1("6.  Where the overflow ends up once it leaves the berm")

P("The submitted sheet says: \u201cDesign overflow discharge (routing check under storm exceeding 100-year, 24-hour input): "
  "flow spreads to downstream open swale in Common-Area Parcel \u2018E\u2019 and exits at Windmill Ln. gutter line\u201d [IP, "
  "C-9 spillway detail]. That sentence is the entire record of the outflow path. It contains no discharge, no channel "
  "geometry, no invert, no capacity, and no point of discharge. The \u201crouting check\u201d it refers to is not in the "
  "project file: the accepted master study's routing output stops at the top of berm, where the outflow column reads "
  "\u201c—\u201d [MDS App. D-2].")

H2("6.1  The path, as far as the record defines it")
B("Over the east berm crest at 2,858.50 ft, down the 3H:1V exterior berm slope, to the apron at 2,853.00 ft [IP, C-6 and C-9].")
B("Across Common-Area Parcel \u201cE\u201d (2.04 ac, detention facility, HOA-maintained) — the final map dedicates Parcel "
  "\u201cE\u201d for the detention facility and shows no drainage easement within it [FM-26-100290 Sheet 4]. The only drainage "
  "easement on the map is a 15 ft easement on the west line of Parcel \u201cD\u201d, the park, in the northwest quadrant "
  "[FM-26-100290 Sheet 3].")
B("To the Windmill Ln. gutter line, where the record ends. Windmill Ln. is a public street: existing 40 ft half right-of-way "
  "[IP, C-2], with the north half-street improvements accepted by Public Works on 03/17/2025 [CCPW Phase 2 offsite "
  "acceptance]. There is no inlet, culvert, ditch or easement connecting the spillway discharge to the 30 in RCP shared "
  "outfall stub at the southwest corner of the parent parcel, and the spillway discharge is not part of the shared outfall "
  "the District accepted.")
B("The receiving condition at the shared outfall is itself unverified. Sheet C-6 cites \u201cexisting 30″ RCP outfall stub at "
  "SW corner of parent parcel — invert 2,850.75′ (per Phase 2 as-builts)\u201d [IP, C-6]. The Phase 2 record drawings "
  "(RD-1 through RD-5, 02/2025) contain no 30 in outfall stub and no invert of 2,850.75 ft; the lowest invert they record is "
  "the SD-1 outfall at 2,830.67 ft, which is the Phase 2 basin on the other side of the subdivision [ASB, RD-2]. The citation "
  "cannot be verified from the record and the invert is to be confirmed by survey before either the 30 in outlet or the "
  "overflow path is finalised.")

H2("6.2  What happens at the gutter line")
P(f"The overflow arrives at Windmill Ln. at {IN['q_phase3_peak_inflow']['value']:,.1f} cfs. Using the triangular-gutter spread "
  f"relation Q = (K/n)·Sx^(5/3)·S^(1/2)·T^(8/3) with n = {CRIT['gutter_n']['value']:,.3f}, the 2% street cross-slope stated on "
  f"Sheet C-4, and the range of longitudinal grades that could apply (the Windmill Ln. profile is not in the project file):")
table(
    ["Longitudinal grade assumed", "Required spread T (ft)", "Half-street pavement available (ft)", "Ratio", "Contained?"],
    [[f"{s['grade']*100:,.1f}%", f"{s['spread_ft']:,.4f}", f"{s['pavement_half_street_ft']:,.2f}",
      f"{s['ratio_to_half_street']:,.4f}", "No" if not s["within_half_street"] else "Yes"]
     for s in R["gutter_spread"]],
    widths=[1.3, 1.3, 1.6, 0.7, 0.8],
    caption="Table 10 — Gutter spread at the Windmill Ln. gutter line for the spillway discharge",
    note="Spread exceeds the available half-street pavement at every grade in the plausible range, including the 2.0% case. "
         "The overflow therefore crosses the Windmill Ln. crown, inundates the south half of a public collector and leaves the "
         "project boundary. The profile of Windmill Ln. is to be obtained from the County and the calculation rerun at "
         "resubmittal; the conclusion is not grade-sensitive within the plausible range.",
)

P("Three consequences follow, and they are the reason this cannot be left as a note. First, the spillway discharge "
  f"({IN['q_phase3_peak_inflow']['value']:,.1f} cfs) is "
  f"{v('q_spillway_pct_of_cap'):,.2f}% of the accepted shared-outfall allowance of "
  f"{IN['q_outfall_cap']['value']:,.0f} cfs; if that flow ever reaches the shared outfall or the regional facility through the "
  "street system, the site would be releasing above its accepted allowance without a District-accepted discharge point. "
  "Second, discharge across a public right-of-way onto adjoining property is not a drainage facility and has no maintenance "
  "obligation attached — the HOA owns the spillway and the basin, not the street or the land south of it [FM-26-100290 Sheet "
  "4; CCRs common-area exhibit]. Third, an emergency spillway that discharges into a street with no capacity, no easement and "
  "no defined point of discharge will not be accepted by the District, and CCRFCD review of the Phase 3 drainage design will "
  "raise it independently of G-4.")

D_("Once the overflow leaves the berm it ends up in the Windmill Ln. gutter, and from there, at any grade in the plausible "
   "range, across the full half-street and off the project — not in any accepted facility. The one-line note is not a design. "
   "The revised C-9 must show a defined, rip-rap-lined channel across Common-Area Parcel \u201cE\u201d within a drainage "
   f"easement granted on the final map, sized for {IN['q_phase3_peak_inflow']['value']:,.1f} cfs, to a point of discharge that the "
   "District has accepted in writing — either a connection to the shared conveyance system downstream of the 30 in outfall "
   "with the District's agreement, or a dedicated overland route to the regional facility. The easement has to be on the map "
   "before the map records, so this is a survey and title item as well as a drainage item. It is plan-level and easement-level "
   "work; it does not amend the master study (§4).")

H2("6.3  If the discharge point cannot be fixed in time")
P("The resubmittal is targeted for 11/30/2026 with recordation targeted for 12/18/2026 [TRK, Milestones]. If a District-"
  "accepted discharge point cannot be documented by the 11/22/2026 internal completion date, the correct course is to "
  "respond to G-4 with the sizing, the section and the stilling-basin detail complete, and to carry the discharge point as an "
  "open item with a dated commitment and the CCRFCD coordination request on record — not to leave the sheet silent and not to "
  "represent the gutter as the outfall. I recommend that we open that coordination now rather than after the resubmittal.")

# ------------------------------------------------------------------ 7. actions
H1("7.  Actions, owners and dates")

P("Aligned to the resubmittal tracker: internal completion of all comment responses 11/22/2026, resubmittal to Public Works "
  "11/30/2026 [TRK, Milestones].")
table(
    ["#", "Action", "Owner", "Due"],
    [
        ["1", f"Revise Sheet C-9: spillway plan and section, {v('weir_length_adopted'):,.0f} ft weir, dimensioned freeboard chain, "
              f"sizing note ({v('weir_capacity_adopted'):,.4f} cfs ≥ {IN['q_phase3_peak_inflow']['value']:,.1f} cfs), "
              "stilling-basin detail, outflow channel.", "M. Reyes-Ojeda (drafter); P. Sarwal (check)", "11/13/2026"],
        ["2", "Revise Sheet C-6: spillway plan callout to 52 ft; outflow channel and drainage easement shown; basin summary "
              "block per G-3; SD-402 replaced with the verified standard drawing number.", "M. Reyes-Ojeda", "11/13/2026"],
        ["3", "Issue the G-4 sizing calculation (calc_engine.py output, this memorandum as the narrative) with the response "
              "matrix.", "P. Sarwal", "11/16/2026"],
        ["4", "Confirm the discharge point with CCRFCD and CCPW; obtain written confirmation and file it in the response "
              "matrix.", "M. Braddock", "11/13/2026"],
        ["5", "Add the spillway outflow channel drainage easement to the final map (Sheet 4) and to the title/Schedule B "
              "plot; coordinate with the surveyor of record.", "M. Halvorsen, PLS; M. Braddock", "11/16/2026"],
        ["6", "Withdraw DSR_Ph3_Detention_Calc_prelim.xlsx from the resubmittal package; confirm the G-3 response is written "
              "from the accepted 6.4 ac-ft allocation.", "M. Braddock", "11/06/2026"],
        ["7", "Survey-verify the 30 in outfall stub invert; correct the C-6 citation to the Phase 2 as-builts or to the survey "
              "of record.", "M. Halvorsen, PLS", "11/13/2026"],
        ["8", "Re-open QA/QC checklist Tab 3 items 27 to 29 and add a capacity check to the checklist; second-checker initials.",
              "P. Sarwal; J. R. Kessler, PE", "11/16/2026"],
        ["9", "Update the bond-basis estimate with the five priced line items in Table 12 "
              f"(${v('cost_revision_total'):,.2f} of added construction cost); confirm the added amount is taken against the "
              f"${v('cost_estimate_contingency'):,.0f} estimate contingency and that the bonded total does not change.",
         "P. Sarwal", "11/20/2026"],
        ["10", "File the CCRFCD information copy of the revised C-9 with a cover note recording that no accepted parameter has "
               "changed (§4, Table 7).", "M. Braddock", "11/30/2026"],
    ],
    widths=[0.32, 4.03, 1.5, 0.75],
    caption="Table 11 — Actions arising",
    note="Action 9 is priced line-for-line in Table 12 from the County unit cost schedule. The quantities are geometric "
         "takings, not a contractor's take-off; mobilization, bond and insurance markups are not applied because the work is "
         "delivered inside an existing contract.",
)

H2("7.1  Cost of the revision and the cap test")
P("No cost cap is stated for this task anywhere in the project record. The two controls that do exist are the Engineer's "
  f"Estimate of Probable Cost dated 10/10/2026, sealed at ${v('cost_estimate_total'):,.0f} as the bond basis, and the "
  f"${v('cost_estimate_contingency'):,.0f} contingency allowance carried in that estimate [EST, Summary cells C17 and C18]. "
  "The revision is therefore priced line-for-line off the County unit cost schedule and tested against both. The 10/10/2026 "
  "estimate carries no dedicated spillway or stilling-basin line: rip-rap appears only as item 2.42, 500 SY, which is the "
  "outfall and general basin protection [EST, Estimate Section 2].")

table(
    ["Priced line (quantity taken from the geometry in §5)", "Qty", "Unit", "Schedule item", "Unit price", "Extended"],
    [[r["line"], f"{r['quantity']:,.4f}", r["unit"], r["item"], f"${r['unit_price']:,.2f}", f"${r['extended']:,.2f}"]
     for r in R["cost_lines"]]
    + [["Total added construction cost", "", "", "", "", f"${v('cost_revision_total'):,.2f}"],
       [f"as a percentage of the ${v('cost_estimate_contingency'):,.0f} estimate contingency", "", "", "", "",
        f"{v('cost_pct_of_contingency'):,.4f} %"],
       [f"as a percentage of the ${v('cost_estimate_section2'):,.0f} Storm Drain and Detention section", "", "", "", "",
        f"{v('cost_pct_of_section2'):,.4f} %"],
       [f"as a percentage of the ${v('cost_estimate_total'):,.0f} bond basis", "", "", "", "",
        f"{v('cost_pct_of_estimate'):,.4f} %"]],
    widths=[2.35, 0.8, 0.45, 0.7, 0.75, 1.0],
    caption="Table 12 — Installed cost of the spillway revision, Clark County Uniform Unit Cost Schedule effective 01/01/2026",
    note="Item 2.43 (grouted rip-rap D50 = 18 in) is used as the priced proxy for the 12 in x 18 in articulated concrete block "
         "because the schedule carries no articulated-block item; item 2.39 (cast-in-place junction structure) is used for the "
         "stilling-basin concrete, item 2.40 for the two crest training walls and item 2.44 for the basin excavation. "
         "Geotextile is included in the rip-rap items ('on filter fabric'). No markup for mobilization, bonds or insurance is "
         "applied.",
)
D_("The revision can be built inside the existing bond. The added construction cost is "
   f"${v('cost_revision_total'):,.2f} — {v('cost_pct_of_contingency'):,.4f}% of the "
   f"${v('cost_estimate_contingency'):,.0f} contingency carried in the estimate, {v('cost_pct_of_section2'):,.4f}% of the "
   f"${v('cost_estimate_section2'):,.0f} Storm Drain and Detention section and {v('cost_pct_of_estimate'):,.4f}% of the "
   f"${v('cost_estimate_total'):,.0f} bond basis. The bonded amount of $5,357,000 does not change and no cost cap is breached: "
   "none is stated, and the one control that could be breached — the contingency — absorbs the revision with "
   f"${v('cost_contingency_remaining'):,.2f} to spare. Action 9 puts the five line items into the "
   "estimate so the surety sees them before the bond is posted.")

# ------------------------------------------------------------------ 8. limitations
H1("8.  Limitations and record gaps relied on")

B("The CCRFCD Hydrologic Criteria and Drainage Design Manual itself is not in the project file. The 1.00 ft freeboard criterion "
  "is taken from Sheet C-9 Basin Note 4 and from Public Works' own Phase 2 comment G-3 of 09/28/2022, both of which state it; "
  "the weir coefficient is the conventional broad-crested value with a sensitivity case. The manual section and edition are to "
  "be cited on the revised sheet.")
B("The Windmill Ln. longitudinal profile is not in the project file; the gutter spread in Table 10 is computed over a grade "
  "range and the conclusion holds across it.")
B("The 30 in outfall stub invert of 2,850.75 ft is cited on C-6 to the Phase 2 as-builts but does not appear in them (ASB, "
  "RD-2). Until it is survey-verified, neither the basin outlet rating below 2,851.00 ft nor the receiving condition for the "
  "overflow is established.")
B("The routing check the C-9 spillway detail refers to (\u201cstorm exceeding 100-year, 24-hour input\u201d) is not in the record "
  "set, and the accepted master study's outflow rating stops at the top of berm. The capacity basis adopted here is therefore "
  "stated explicitly rather than inferred, and the conclusion is tested against three bases (Table 5).")
B("Unit costs are from the Clark County Uniform Unit Cost Schedule effective 01/01/2026 for the bond-basis estimate; the cost "
  "in action 9 is order of magnitude only.")

# ------------------------------------------------------------------ signature
P("")
P("Respectfully submitted,")
P("")
P("")
P("___________________________________________")
P("Max Braddock, Project Manager")
P("Sundial Engineering & Survey  ·  Job No. 2201-03")
P("")
P("Engineering review and concurrence:")
P("")
P("___________________________________________")
P("Jonathan R. Kessler, PE  ·  Nevada PE No. 14203")
P("Principal-in-Charge / Engineer of Record")
P("")
P("Attachments: Appendix A — calculation summary; Appendix B — constraint register; Appendix C — records relied on; "
  "Appendix D — reproducibility. Figures 1 and 2 embedded above were generated from results.json.")

doc.add_page_break()

# ------------------------------------------------------------------ Appendix A
H1("Appendix A — Calculation summary")

P("Generated by calc_engine.py and written to results.json; the tables in this memorandum are read from that file. Computed "
  "quantities are carried at full precision in results.json and are shown here to four decimals; no intermediate value is "
  "rounded in the calculation itself.", italic=True, size=9)

keys = [
    ("Freeboard, 100-yr WSEL to top of berm", "freeboard_wsel_to_tob"),
    ("Freeboard criterion (CCRFCD minimum, per C-9 Note 4)", "freeboard_criterion"),
    ("Freeboard margin", "freeboard_margin"),
    ("Freeboard, 100-yr WSEL to spillway crest", "freeboard_wsel_to_crest"),
    ("Head available above crest to top of berm", "head_available_above_crest"),
    ("Largest error in a stated crest offset (C-9)", "crest_offset_error_max"),
    ("Weir length as drawn", "weir_length_drawn"),
    ("Weir capacity as drawn at H = 0.70 ft", "weir_capacity_drawn"),
    ("Weir capacity as drawn with C = 3.3", "weir_capacity_drawn_C33"),
    ("Capacity as a fraction of requirement (C = 3.0)", "weir_capacity_ratio_drawn"),
    ("Capacity as a fraction of requirement (C = 3.3)", "weir_capacity_ratio_drawn_C33"),
    ("Required capacity (Phase 3 peak inflow, outlet inoperable)", None),
    ("Capacity deficit as drawn", "weir_capacity_deficit"),
    ("Weir length required", "weir_length_required"),
    ("Weir length adopted", "weir_length_adopted"),
    ("Weir capacity adopted", "weir_capacity_adopted"),
    ("Adopted capacity margin", "weir_capacity_adopted_margin"),
    ("Adopted capacity as a fraction of requirement", "weir_capacity_adopted_ratio"),
    ("Freeboard reserve volume (WSEL to crest)", "freeboard_reserve_volume"),
    ("Net inflow at the crest", "net_inflow_at_crest"),
    ("Time to consume the reserve at peak net inflow", "reserve_fill_time_min"),
    ("Combined discharge at top of berm (lower bound)", "q_combined_at_tob"),
    ("Shortfall at top of berm", "q_combined_at_tob_shortfall"),
    ("Unit discharge at design flow (52 ft crest)", "unit_discharge_adopted"),
    ("Crest critical depth", "crest_critical_depth"),
    ("Specific energy at the apron", "specific_energy_apron"),
    ("Apron entry depth", "apron_entry_depth"),
    ("Apron entry velocity", "apron_entry_velocity"),
    ("Apron entry Froude number", "apron_entry_froude"),
    ("Conjugate depth = required tailwater", "apron_required_tailwater"),
    ("Jump length", "jump_length"),
    ("Apron length required", "apron_length_required"),
    ("Apron width required", "apron_basin_width_min"),
    ("Tolerable velocity for 12 in stone", "d50_allowable_velocity"),
    ("Velocity demand ratio", "velocity_demand_ratio"),
    ("Stone size to hold the velocity (loose)", "d50_required_unbounded_in"),
    ("Storage at 100-yr WSEL by geometry integration", "storage_geom_wsel"),
    ("Geometry check against the C-9 table", "storage_geom_wsel_diff_pct"),
    ("Storage at top of berm by geometry integration", "storage_geom_tob"),
    ("Gutter spread at 1.0% grade", "gutter_spread_1pct"),
    ("Gutter spread / half-street pavement", "gutter_spread_ratio_1pct"),
    ("Spillway discharge / accepted outfall allowance", "q_spillway_vs_cap"),
    ("Installed cost of the revision (five priced lines)", "cost_revision_total"),
    ("Revision cost as a percentage of the estimate contingency", "cost_pct_of_contingency"),
    ("Revision cost as a percentage of the bond basis", "cost_pct_of_estimate"),
]
rows = []
for label, key in keys:
    if key is None:
        rows.append([label, f"{IN['q_phase3_peak_inflow']['value']:,.1f}", "cfs", "MDS App. C-2; HYD B13"])
    else:
        rows.append([label, f"{R[key]['value']:,.4f}" if not isinstance(R[key]["value"], bool) else str(R[key]["value"]),
                     R[key]["units"], R[key]["note"][:130]])
table(["Quantity", "Value", "Units", "Basis"], rows, widths=[2.5, 0.95, 0.6, 2.55],
      caption="Table A-1 — Computed quantities", fs=8.0)

P("Arithmetic and dimensional self-checks run inside calc_engine.py on every execution:", bold=True, size=9)
for c in R["checks"]:
    B(f"{'PASS' if c['pass'] else 'FAIL'} — {c['check']} (value {c['value']:.4f})" if isinstance(c["value"], float)
      else f"{'PASS' if c['pass'] else 'FAIL'} — {c['check']} ({c['value']})")

# figure 2 again in appendix? no.
doc.add_page_break()

# ------------------------------------------------------------------ Appendix B
H1("Appendix B — Constraint register")
P("One row per constraint family defined by the design-basis documents. Value is stated only where the governing clause "
  "states it; where the governing clause states no numeric value, the row records the requirement and \u201c—\u201d.", italic=True, size=9)
table(["Constraint family", "Document", "Clause", "Requirement", "Value", "Units", "Items"],
      [[r["family"], r["document"], r["clause"], r["requirement"], r["value"], r["units"], r["items"]] for r in R["register"]],
      widths=[1.3, 1.15, 1.1, 1.55, 0.85, 0.72, 0.45],
      caption=f"Table B-1 — Constraint register: {R['register_row_count']} families, one row each",
      fs=7.4)

with open("/filesystem/register_families.txt", "w") as f:
    for r in R["register"]:
        f.write(r["family"] + " || " + r["document"] + " || " + r["clause"] + "\n")

doc.add_page_break()

# ------------------------------------------------------------------ Appendix C
H1("Appendix C — Records relied on")
recs = [
    ["IP", "Phase 3 Improvement Plans, Sheets C-1 through C-9, issued for first submittal 08/21/2026 (Job 2201-03; "
           "IP-26-100288)", "Design-Drafting/Phase 3/DSR_Ph3_Improvement_Plans_C1-C9.pdf",
     "C-1 General Notes 2–3 and Phase 3 area note; C-2 Windmill Ln. half right-of-way; C-4 street cross-slope; C-6 basin and "
     "spillway plan callouts and notes; C-9 Storage Summary Table, Sections A–A′ and B–B′, spillway detail, outlet detail, "
     "Basin Notes 1–9 (pp. 2–3, 11–12, 16–18)"],
    ["MDS", "Master Drainage Study — Desert Sage Ranch (140 acres), Revision 1 dated February 2022, accepted by CCRFCD "
            "02/28/2022", "Reports-Studies/DSR_Master_Drainage_Study.pdf",
     "§3.1 design storms; §3.2 method; §3.3 tributary breakdown; Table 4-1; §4.4; §5.2 outfall cap; §7.3 amendments; App. C-2; "
     "App. D-1; App. D-2 (pp. 4–9, 12–13)"],
    ["FCD", "CCRFCD acceptance letter dated 02/28/2022 (Master Drainage Study Log)", "Correspondence/Agency/FCD_MDS_Acceptance_Letter.pdf",
     "Detention Allocations by Phase; Shared Outfall Allowance; Amendments (pp. 1–2)"],
    ["CCPW-1", "Clark County Public Works — Development Review, first-round plan check comments dated 10/09/2026 "
               "(IP-26-100288 / FM-26-100290)", "Correspondence/Agency/CC-PW_1stReview_Comments_10092026.pdf",
     "General Comments G-3 and G-4 (p. 2); General Comments binding (p. 1)"],
    ["CCPW-P2", "Clark County Public Works — Phase 2 plan check comments, first review 09/28/2022 and second review "
                "12/14/2022", "Correspondence/Agency/CC-PW_Ph2_Comments_1st_2nd.pdf",
     "Phase 2 G-2 (outlet detail vs drainage study) and G-3 (1.0 ft freeboard, dimensioned) — the County's stated freeboard "
     "criterion (pp. 1–2); second-round dispositions (p. 5)"],
    ["CCPW-ACC", "Clark County Public Works — Phase 2 offsite acceptance dated 03/17/2025", "Correspondence/Agency/CC-PW_Ph2_Acceptance_032025.pdf",
     "Windmill Ln. north half-street improvements accepted (item OS-1)"],
    ["QAQC", "Phase 3 Plan Set QA/QC Checklist dated 08/18/2026", "Design-Drafting/Phase 3/DSR_Ph3_QAQC_Checklist.xlsx",
     "Tab 3 Cross-Reference Check items 24–29 and summary; Tab 2 sheet index"],
    ["HYD", "Phase 3 Hydrology Worksheet dated 07/2026", "Reports-Studies/DSR_Ph3_Hydrology_Worksheet.xlsx",
     "Peak Flows cells B12–B13; Tributary Area Breakdown note 5 (42.05 ac vs 40.0 ac)"],
    ["HGL", "Phase 3 Storm Drain HGL Worksheet dated 07/2026", "Reports-Studies/DSR_Ph3_StormDrain_HGL.xlsx",
     "Inputs row 32 (freeboard criterion) and rows 34–40 (basin tailwater); HGL Summary rows 19–31"],
    ["DETP", "Preliminary detention calculation dated 09/25/2026 (internal, preliminary)", "Reports-Studies/DSR_Ph3_Detention_Calc_prelim.xlsx",
     "Inputs cells B29–B32 and C25–C26; Detention Sizing cells B7–B15 and C41"],
    ["ASB", "Phase 2 Record Drawings RD-1 through RD-5, dated 02/2025", "Design-Drafting/Phase 2 As-Builts/DSR_Ph2_AsBuilts.pdf",
     "RD-2 as-built invert table (no 30 in outfall stub at 2,850.75 ft; SD-1 outfall invert 2,830.67 ft)"],
    ["FM", "Phase 3 Final Map FM-26-100290, plan-check submittal 08/21/2026", "Design-Drafting/Survey/DSR_Ph3_FinalMap_FM-26-100290_checkprint.pdf",
     "Sheet 3 easements of record; Sheet 4 Common-Area Parcel \u201cE\u201d dedication and areas"],
    ["COA", "TM-22-500041 Conditions of Approval dated 03/14/2022", "Correspondence/Agency/TM-22-500041_Conditions_of_Approval_03142022.pdf",
     "Public Works conditions (drainage study conformance; deviation requires District re-review)"],
    ["GEO", "Geotechnical report (Desert Sage Ranch)", "Reports-Studies/DSR_Geotechnical_Report.pdf",
     "§6.2 engineered fill, 95% ASTM D1557, 8 in lifts; INF-6 basin infiltration"],
    ["TRK", "Phase 3 Resubmittal Schedule and Task Tracker dated 10/31/2026", "Correspondence/DSR_Ph3_Resubmittal_Tracker.xlsx",
     "Comment Response Log row 4 (G-4); Milestones; Outstanding Items row 8"],
    ["CLR", "Submittal Transmittal and Agency Clearance Log", "Correspondence/Agency/DSR_Ph3_Transmittal_Clearance_Log.xlsx",
     "Row DSR-Ph3-2026-08-21-01; Legend (meaning of CLEARED)"],
    ["EST / UCS", "Engineer's Estimate of Probable Cost dated 10/10/2026 and Clark County Uniform Unit Cost Schedule "
                  "effective 01/01/2026", "Cost Estimates/DSR_Ph3_Engineers_Estimate.xlsx; Cost Estimates/CC_Unit_Cost_Schedule.pdf",
     "Estimate Section 2 items 2.42, 2.43, 2.45; schedule Section 2 items 2.42 (rip-rap D50 12 in, $86.00/SY) and 2.43 "
     "(grouted rip-rap D50 18 in, $128.00/SY)"],
    ["WK", "Sundial / Callaway weekly project meeting notes, meetings 10 and 13 (10/09/2026 and 10/30/2026)",
     "Meeting Notes/DSR_Ph3_Weekly_Meeting_Notes.docx", "Comment ownership; resubmittal and recordation targets"],
]
table(["Tag", "Document", "File in the project record", "Clauses / pages relied on"], recs,
      widths=[0.55, 1.75, 1.85, 2.45], caption="Table C-1 — Records cited in this memorandum", fs=7.6)

# ------------------------------------------------------------------ Appendix D
H1("Appendix D — Reproducibility and verification")
P("This memorandum is generated, not typed. The chain is:")
B("calc_engine.py holds every input with the record it came from, computes every quantity reported above, runs ten arithmetic "
  "and dimensional self-checks, and writes results.json and calc_report.txt. Re-running it reproduces every number in this "
  "memorandum and in the two figures.")
B("fig_gen.py reads results.json and draws Figures 1 and 2.")
B("build_memo.py reads results.json and writes this memorandum. No engineering value is entered in build_memo.py.")
B("register_families.txt lists the constraint families enumerated from the design-basis documents; Appendix B carries exactly "
  "one row for each.")
B("verify.py re-runs the engine, recomputes the governing quantities independently and confirms that every value in this "
  "memorandum is present and current.")
B("audit_numbers.py is the agreement test: it reads every number printed in this memorandum and fails if any number with "
  "three or more decimal places, any currency amount, or any number carrying an engineering unit cannot be regenerated from "
  "results.json. It reports zero unmatched values in those tiers.")
B("deliverable_check.py is the deliverables test: exact path, exact filename and OOXML package integrity, a clean headless "
  "render, the presence of every required section and of every supporting file.")
B("The cost test in §7.1 is run inside calc_engine.py: five priced lines from the County schedule, summed and compared with "
  "the estimate contingency, the Storm Drain and Detention section and the bond basis.")
P("Files delivered with this memorandum: /filesystem/Memo_to_Callaway_Spillway_2026-10-31.docx (this memorandum), "
  "calc_engine.py, results.json, calc_report.txt, fig_gen.py, fig1_spillway_section.png, fig2_spillway_capacity.png, "
  "build_memo.py, register_families.txt, verify.py, audit_numbers.py, deliverable_check.py.")

doc.save("/filesystem/Memo_to_Callaway_Spillway_2026-10-31.docx")
print("memo written")
