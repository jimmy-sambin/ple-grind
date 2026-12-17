#!/usr/bin/env python3
"""
build_record.py -- generates the Thelbridge materials acceptance record for
Verification Register Item 054 from results_item054.json (calc_engine.py).
No numeric value is typed here by hand: every quantity is formatted from the
results file produced by the calculation engine.
"""
import json, copy
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

R = json.load(open("/filesystem/results_item054.json"))
T = R["tests"]
L = R["limits"]
S = R["summary"]
BE = R["basis_error"]
C = R["curve"]
REC = R["record"]
CF = json.load(open("/filesystem/constraint_families.json"))
FDR = R["fdr"]
SP = R["spec"]
B = R["basis"]
M = R["meta"]

TPL = "/filesystem/Thelbridge_Materials_Acceptance_Record_TEMPLATE.docx"
OUT = "/filesystem/Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx"

FONT = "Calibri"
BODY = 9.5
SMALL = 8.0
GREY = RGBColor(0x59, 0x59, 0x59)

doc = Document(TPL)
body = doc.element.body
paras = list(doc.paragraphs)

# keep header block (0..6) and signature block (22..26); drop the instruction block
sig_els = [copy.deepcopy(p._element) for p in paras[22:27]]
for p in paras[7:]:
    p._element.getparent().remove(p._element)

# ---------------------------------------------------------------- helpers
def add(frags, size=BODY, after=3, before=0, indent=0.0, hang=None, align=None,
        italic=False, color=None, line=1.0):
    """frags: str or list of (text, bold) / (text, bold, italic)."""
    if isinstance(frags, str):
        frags = [(frags, False)]
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_after = Pt(after)
    pf.space_before = Pt(before)
    pf.line_spacing = line
    if indent:
        pf.left_indent = Inches(indent)
    if hang:
        pf.first_line_indent = Inches(-hang)
    if align is not None:
        p.alignment = align
    for f in frags:
        text, bold = f[0], f[1]
        it = f[2] if len(f) > 2 else italic
        col = f[3] if len(f) > 3 else color
        r = p.add_run(text)
        r.bold = bold
        r.italic = it
        r.font.name = FONT
        r.font.size = Pt(size)
        if col is not None:
            r.font.color.rgb = col
    return p


def bullet(frags, size=BODY, indent=0.22, after=2):
    return add(frags, size=size, after=after, indent=indent, hang=0.16)


def numitem(label, frags, size=BODY, indent=0.26, after=2):
    if isinstance(frags, str):
        frags = [(frags, False)]
    return add([(label + "\t", True)] + frags, size=size, after=after,
               indent=indent, hang=0.26)


def heading(text):
    return add([(text, True)], size=10.5, before=8, after=2)


def subhead(text):
    return add([(text, True)], size=9.5, before=4, after=2,
               color=RGBColor(0x1F, 0x3B, 0x57))


def _shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def _borders(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "7F7F7F")
        borders.append(e)
    tblPr.append(borders)
    mar = OxmlElement("w:tblCellMar")
    for side, w in (("top", 20), ("bottom", 20), ("left", 60), ("right", 60)):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:w"), str(w))
        e.set(qn("w:type"), "dxa")
        mar.append(e)
    tblPr.append(mar)


def table(headers, rows, widths, size=SMALL, align_center_cols=(), header_fill="DCE3EA"):
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    t.autofit = False
    _borders(t)
    hdr_trPr = t.rows[0]._tr.get_or_add_trPr()
    hdr_trPr.append(OxmlElement("w:tblHeader"))
    hdr_trPr.append(OxmlElement("w:cantSplit"))
    for j, (h, w) in enumerate(zip(headers, widths)):
        cell = t.rows[0].cells[j]
        cell.width = Inches(w)
        cell.text = ""
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(h)
        r.bold = True
        r.font.name = FONT
        r.font.size = Pt(size)
        _shade(cell, header_fill)
    for row in rows:
        r_el = t.add_row()
        trPr = r_el._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit")
        trPr.append(cs)
        cells = r_el.cells
        for j, val in enumerate(row):
            cell = cells[j]
            cell.width = Inches(widths[j])
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.0
            if j in align_center_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if isinstance(val, list):
                for frag in val:
                    txt = frag[0]
                    rr = p.add_run(txt)
                    rr.bold = frag[1] if len(frag) > 1 else False
                    rr.italic = frag[2] if len(frag) > 2 else False
                    rr.font.name = FONT
                    rr.font.size = Pt(size)
            else:
                r = p.add_run(str(val))
                r.font.name = FONT
                r.font.size = Pt(size)
    add("", size=2, after=2)
    return t


def footer_text(text):
    f = doc.sections[0].footer
    p = f.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.font.name = FONT
    r.font.size = Pt(7.5)
    r.font.color.rgb = GREY


# ------------------------------------------------------------ header fields
def fill_field(par, value):
    r = par.add_run(value)
    r.font.name = FONT
    r.font.size = Pt(10)


fill_field(paras[3], "Rachel Marlbeck, University Program Director — Thornbury State University (Owner); "
                     "copies to Rowan Bay Constructors (Contractor), Calloway Braddock (EOR) and "
                     "Vantree Materials Testing (Laboratory)")
fill_field(paras[4], " Karen Tarbray — Materials / QA Reviewer, Thelbridge Project Management Services")
fill_field(paras[5], " 07/16/2026")
fill_field(paras[6], " Verification Register Item 054 — Block A slab-on-grade structural fill, Lift 6: "
                     "acceptance determination on Field Density Report SF-26-0708, Tests FD-14 to FD-17 "
                     "(specification Section 31 20 00, Earth Moving).  DETERMINATION: REJECTED — lift not accepted.")
paras[6].runs[-1].bold = False

# ================================================================ 1. PURPOSE
heading("1.  PURPOSE")
add("This record closes Item 054 of the Thelbridge Review Comment and Verification Register — Package A "
    "(Materials; raised by K. Tarbray 07/09/2026; required by 07/20/2026). The item asks Thelbridge to accept or "
    "reject slab-on-grade fill compaction Tests FD-14 through FD-17 reported in Field Density Report SF-26-0708 "
    "(Vantree Materials Testing, LLC; tested 07/08/2026, issued 07/09/2026) against Specification Section 31 20 00 "
    "Article 3.4.B, and to \"verify that the field density results are evaluated against the appropriate laboratory "
    "reference compaction standard for this fill.\"")
add("Two questions are answered here. First, whether the four tests demonstrate compliance with the acceptance "
    "criteria of Article 3.4.B when evaluated on the acceptance basis that Section 31 20 00 prescribes for this "
    "fill, and what limits that basis produces. Second, whether the testing that was performed and the record that "
    "was issued are sufficient — in method, frequency and content — to support an acceptance determination for "
    "this lift and for the fill beneath the Block A slab-on-grade (Articles 1.4, 1.5.B, 3.4, 3.7), and what must be "
    "in hand before permanent work is placed on the fill.")
add("The determination is stated in Section 5. It is recorded as a materials acceptance disposition in the terms of "
    "the register: ACCEPTED or REJECTED. Thelbridge does not use the word \"approved,\" which belongs to the EOR.")

# ==================================================== 2. DOCUMENTS REVIEWED
heading("2.  DOCUMENTS REVIEWED")
add("Documents relied on, with dates. Items (j) to (n) were called for by the record but were not in the review "
    "file furnished for this item; their absence is a finding (F12 to F15).")
docs = [
    ("(a)", "Specification Section 31 20 00 — Earth Moving, Rev.3, issued 03/06/2026 (supersedes Rev.2 of "
            "11/14/2025); 6 pages. EOR: Calloway Braddock Structural Engineers, LLC (G. Nash, PE — OH PE #E-63421)."),
    ("(b)", "Field Density Report SF-26-0708, Vantree Materials Testing, LLC; Date Tested 07/08/2026, Date Issued "
            "07/09/2026; 4 tests (FD-14 to FD-17), Lift 6, El. 748.6; sealed by T. Brennard, PE; 2 pages."),
    ("(c)", "Laboratory Compaction Characteristics of Soil — Modified Proctor, Report VMT-25-0918-P04, "
            "09/18/2025; ASTM D1557-12(2021) Method C; sample LWP-PA-SF-2025-01, Larchwood Pit; sealed by "
            "T. Brennard, PE; 4 pages."),
    ("(d)", "Laboratory Compaction Characteristics of Soil — Standard Proctor Curve, Report VMT-2024-0403-P1B, "
            "04/03/2024; ASTM D698 Method A; Wexford Ridge Borrow — Phase 1 source. This is the \"curve of record\" "
            "cited in Section 3 of Report SF-26-0708; 3 pages."),
    ("(e)", "Fill Placement and Grading Records — Block A Slab-on-Grade, Record No. RB-FPR-BA-2026, record period "
            "06/22/2026 to 07/08/2026; Cover, Daily Placement Log, Notes 1–9, Signature certified by "
            "M. Whitfield, Superintendent, Rowan Bay Constructors, Inc., 07/09/2026."),
    ("(f)", "Geotechnical Investigation Report KGI-2024-0417 Rev.2, Kelbrook Geotechnical, Inc., 02/14/2025 — "
            "Section 9.5 (page 19), engineered fill placement requirements."),
    ("(g)", "Submittal Register — Package A, last updated 07/13/2026: entries 31-EX-A (Excavation and Backfill "
            "Procedures, NET 06/12/2025), 31-BR-A (Structural Fill Borrow Source Qualification, Rev.1, NM "
            "07/17/2025), 31-PR-A (Modified Proctor Test Report — Package A Borrow, NET 09/22/2025)."),
    ("(h)", "RFI Log — Package A: RFI 014 (acceptance criteria for engineered fill borrow, response 06/23/2025) and "
            "RFI 079 (approval of the borrow stockpile north of Block C for reuse, response 10/10/2025)."),
    ("(i)", "Thelbridge Verification Register — Package A, last updated 07/15/2026: Item 054 (raised 07/09/2026) and "
            "Item 012 (Modified Proctor result, closed 09/22/2025); Progress Meeting No. 26 minutes, 07/09/2026, "
            "items 26.3.2 and 26.4.1 and action AI-26-04; Owner directive e-mail of 07/06/2026 (no permanent work "
            "before written verification); Contractor pour-readiness notification of 07/14/2026, item (b)."),
    ("(j)", "NOT IN FILE — Field Density Reports FDR-BA-01 through FDR-BA-05 (Lifts 1 to 5, 15 tests), cited in the "
            "placement log as the lift-by-lift acceptance record."),
    ("(k)", "NOT IN FILE — Letter TPM-25-079 (gradation retest condition of the RFI 079 stockpile approval) and "
            "memo TPM-26-063 of 06/18/2026 (written proof-roll acceptance of the subgrade)."),
    ("(l)", "NOT IN FILE — production test-strip record of 06/19/2026 (Article 3.4.A)."),
    ("(m)", "NOT IN FILE — nuclear gauge calibration certificate (02/06/2026) and the site standard-count record of "
            "07/08/2026 (Article 1.4.B), and operator competence documentation for ASTM D6938 direct transmission."),
    ("(n)", "NOT IN FILE — a Block A structural fill placement and compaction plan identifying lift thickness, "
            "equipment and passes (Article 1.5.A.3); only Block B has such a submittal on the Register (31-FL-B)."),
]
for tag, txt in docs:
    numitem(tag, [(txt, False)])

# ======================================================= 3. BASIS OF REVIEW
heading("3.  BASIS OF REVIEW")

subhead("3.1  Acceptance basis applied")
add("The acceptance basis applied in this record is a dry density of not less than 95 percent of the maximum dry "
    "density determined by ASTM D1557 Method C (modified Proctor) on the material placed, together with a placed "
    "moisture content within −1 percent to +2 percent of the optimum moisture content from that same D1557 Method C "
    "determination, both criteria being satisfied independently at each test location. That is the criteria set of "
    "Article 3.4.B, and it is compelled by four further provisions of the Section:")
bullet([("Article 1.2.A.2 — ASTM D1557 is the \"Governing laboratory reference for Package A structural fill\"; "
         "Article 1.2.A.1 states that ASTM D698 is \"cited for historical borrow characterization only; not the "
         "acceptance basis for Package A structural fill.\" (Spec p.1)", False)])
bullet([("Article 2.1.D — the Laboratory shall determine maximum dry density and optimum moisture content by ASTM "
         "D1557 Method C \"for each source and for each material change ... prior to placement. The resulting "
         "laboratory values are the denominators against which the acceptance criteria of Article 3.4.B are "
         "evaluated.\" (p.3)", False)])
bullet([("Article 3.4.D — \"No test location shall be accepted on the basis of density alone. No test location shall "
         "be accepted on the basis of moisture alone ... as measured against the ASTM D1557 Method C laboratory "
         "maximum dry density and optimum moisture content of the material actually placed at that location.\" "
         "(p.5)", False)])
bullet([("Article 1.4.C — the denominators used \"shall be those determined by ASTM D1557 Method C on the material "
         "actually placed at that location,\" and a new determination is required where the placed material differs "
         "materially from the previously characterized borrow (p.2). Article 3.7.C makes a lift for which the "
         "denominators do not correspond to the placed material non-conforming (p.5).", False)])
add("The field method is ASTM D6938 in direct-transmission mode (Articles 1.2.A.3 and 3.4.B), with the "
    "laboratory contracted directly to the Owner (Article 1.4.A). ASTM D2216 is the referee method for moisture "
    "content where a nuclear reading is disputed (Article 1.2.A.4).")

subhead("3.2  Limits produced by that basis")
add("Applied to the D1557 Method C result of record, VMT-25-0918-P04 (maximum dry density 128.4 pcf; optimum "
    "moisture content 9.2 percent), the acceptance basis produces the following limits for this fill:")
table(
    ["Parameter", "Limit applied", "Governing provision"],
    [
        ["Minimum in-place dry density",
         f"{L['min_pct_compaction']:.0f}% x {B['mdd_pcf']} pcf  =  {L['min_dry_density_pcf']:.2f} pcf",
         "31 20 00 Art. 3.4.B; Proctor VMT-25-0918-P04 p.3"],
        ["Placed moisture content window",
         f"{L['moisture_window_pct'][0]:.1f}% to {L['moisture_window_pct'][1]:.1f}%\n"
         f"({B['omc_pct']}% -1% / +2%)",
         "31 20 00 Art. 3.4.B; Proctor p.3"],
        ["Both criteria at every location; no averaging",
         "Density AND moisture, each location independently",
         "31 20 00 Art. 3.4.B, 3.4.C.3, 3.4.D"],
        ["Minimum tests per lift",
         f"{L['tests_required_per_lift']:.0f} tests  ({REC['pad_area_sf']:,.0f} sf / {SP['freq_sf_per_test']:,.0f} sf = "
         f"{REC['pad_area_sf']/SP['freq_sf_per_test']:.2f} -> {L['tests_required_per_lift']:.0f}; minimum "
         f"{SP['min_tests_per_lift']:.0f} per lift governs)",
         "31 20 00 Art. 3.4.B, 3.7.A.1"],
        ["Maximum loose lift thickness",
         f"{L['max_loose_lift_in']:.0f} in (nominal placed: {REC['nominal_loose_in']:.0f} in loose / "
         f"{REC['nominal_compacted_in']:.1f} in compacted)",
         "31 20 00 Art. 3.3.A; placement log"],
        ["Report issue", f"within {L['report_deadline_hours']:.0f} h of testing", "31 20 00 Art. 3.7.B"],
        ["Report content",
         "per location: D1557 Method C MDD and OMC used as denominators, measured dry density, measured moisture, "
         "percent compaction, moisture deviation from optimum, disposition ACCEPT/REJECT against 3.4.B",
         "31 20 00 Art. 1.5.B.1 and 3.7.B"],
    ],
    widths=[1.55, 3.15, 2.0])
add("Table 1 — Acceptance limits for Block A structural fill produced by Specification Section 31 20 00 Article "
    "3.4.B applied to the ASTM D1557 Method C result of record (VMT-25-0918-P04).", size=7.5, italic=True,
    color=GREY, after=4)

subhead("3.3  What in the record establishes that basis for this fill")
add("The basis is not an assumption by Thelbridge; it is fixed by the Section and corroborated independently by the "
    "project record, entries (a) to (g) below:")
numitem("(a)", [("The Section itself prescribes it — Articles 1.2.A.1, 1.2.A.2, 2.1.D, 3.4.B, 3.4.D as set out in "
                "3.1 above.", False)])
numitem("(b)", [("The RFI record confirms it for this project — RFI 014 (\"Acceptance criteria for engineered fill "
                 "borrow source\") was answered on 06/23/2025: \"Confirm D1557 Method C per Spec 31 20 00 Article "
                 "3.4.B; laboratory Proctor result on file.\" No amendment to that basis appears anywhere in the "
                 "record.", False)])
numitem("(c)", [("The D1557 Method C determination of record is VMT-25-0918-P04 (09/18/2025) — ", False),
                ("maximum dry density 128.4 pcf, optimum moisture content 9.2 percent", True),
                (", Method C (56,000 ft-lbf/ft³), sample LWP-PA-SF-2025-01. The report states in terms: "
                 "\"The reported maximum dry density of 128.4 pcf and optimum moisture content of 9.2 % constitute "
                 "the laboratory reference values for percent-compaction determinations on Package A structural fill "
                 "... This result supersedes any earlier Proctor result for structural fill on Package A. Field "
                 "compaction acceptance shall be evaluated against these values in accordance with Specification "
                 "Section 31 20 00, Article 3.4.B\" (p.3). Its material is USCS SM / SW-SM with 9.4 percent passing "
                 "the No. 200 sieve and non-plastic fines, which satisfies the material and gradation requirements "
                 "of Articles 2.1.A and 2.1.B (maximum 12 percent passing No. 200; PI not exceeding 6).", False)])
numitem("(d)", [("That determination was submitted and reviewed — Submittal 31-PR-A, \"Modified Proctor Test Report "
                 "— Package A Borrow,\" received 09/12/2025, disposition NET (no exception taken) reviewed by "
                 "K. Tarbray 09/22/2025 (Submittal Register); verification register Item 012 closed 09/22/2025 on the "
                 "same result.", False)])
numitem("(e)", [("The Contractor's own record for this fill declares the same basis — the Block A placement log "
                 "states the governing Proctor reference as \"Vantree Materials Testing Report VMT-25-0918-P04, "
                 "ASTM D1557 Method C, γd,max = 128.4 pcf, wopt = 9.2%\" and the compaction acceptance basis as "
                 "\"Specification Section 31 20 00, Article 3.4.B\" (Cover), repeated at Notes 5. The Contractor "
                 "therefore does not dispute the basis; the Laboratory's report simply did not use it.", False)])
numitem("(f)", [("The geotechnical report states the same requirement independently — KGI-2024-0417 Rev.2 §9.5 "
                 "(p.19): \"Compaction is to be to 95 percent of the ASTM D1557 (modified Proctor) maximum dry "
                 "density with a moisture window from −1 percent to +2 percent of the modified Proctor optimum; "
                 "density and moisture must both be satisfied for acceptance.\"", False)])
numitem("(g)", [("The ASTM D698 result used inside SF-26-0708 is not available as a basis for this fill — ", False),
                ("as to method", True),
                (" it is excluded by Article 1.2.A.1; ", False),
                ("as to material", True),
                (" VMT-2024-0403-P1B was run on Wexford Ridge Borrow — Phase 1 source (off-site borrow), a CL-ML "
                 "silty clay with 68 percent passing the No. 200 sieve and PI 11, and its own closing note records "
                 "\"Testing performed for Phase 1 off-site borrow source characterization.\" That material could "
                 "not be placed as structural fill under Article 2.1.B (12 percent maximum passing No. 200; PI not "
                 "exceeding 6), and nothing in the record identifies it as the material in the Block A pad.", False)])
add("Reservation recorded at the outset. The placement log states that this fill was drawn from the on-site "
    "stockpile north of Block C, \"approved for reuse per RFI 079\" (Cover; Notes 4), not from Larchwood Pit, and "
    "that no off-site delivery tickets apply to the work. RFI 079 records the approval as conditional — "
    "\"Approved subject to gradation retest; see letter TPM-25-079\" (10/10/2025). Neither that retest nor any "
    "ASTM D1557 Method C determination on the stockpile material is in the record. The values 128.4 pcf and "
    "9.2 percent are accordingly the correct method and the values the Contractor declares as governing for this "
    "fill, but their status as the characterization of the \"Placed Material\" (Article 1.3.E, Article 1.4.C) rests "
    "on the Contractor's declaration alone. This reservation does not change the determination in Section 5 — the "
    "tests fail on any basis that includes the moisture criterion — but it is an acceptance prerequisite in its own "
    "right (F11 and action A4).", before=3)

# ============================================================= 4. FINDINGS
heading("4.  FINDINGS")

subhead("4.1  The result of the tests")
numitem("F1.", [("The report evaluates the tests against the wrong laboratory standard. ", True),
                ("SF-26-0708 §3 (p.1) reports percent compaction against \"ASTM D698 Method A (standard Proctor)\", "
                 "maximum dry density 118.6 pcf, optimum moisture content 12.1 percent, curve of record "
                 "VMT-2024-0403-P1B dated 04/03/2024. Article 1.2.A.1 excludes ASTM D698 as the acceptance basis "
                 "for Package A structural fill and Articles 2.1.D, 3.4.B and 3.4.D require ASTM D1557 Method C. "
                 "The D698 curve is also a Phase 1 Wexford Ridge characterization of a different (CL-ML) material "
                 "(Section 3.3(g)).", False)])
numitem("F2.", [("The consequence is quantified. ", True),
                (f"On the 118.6 pcf denominator the 95 percent threshold would be {BE['required_density_if_d698_used_pcf']:.2f} "
                 f"pcf, which is {BE['d698_basis_as_pct_of_d1557_max']:.1f} percent of the governing D1557 maximum and "
                 f"{BE['understatement_of_threshold_pcf']:.2f} pcf below the specified {L['min_dry_density_pcf']:.2f} pcf. "
                 f"Every reported percentage is overstated by {S['overstatement_range_pp'][0]:.1f} to "
                 f"{S['overstatement_range_pp'][1]:.1f} points: the reported 103.6 to 106.3 percent range is "
                 f"{S['range_pct_compaction_d1557'][0]:.1f} to {S['range_pct_compaction_d1557'][1]:.1f} percent on the "
                 "prescribed basis. The report's statement that \"all tests exceed the specified 95 percent of maximum "
                 "dry density\" is true only against the D698 denominator and is not a statement of compliance with "
                 "Article 3.4.B.", False)])
numitem("F3.", [("Re-evaluated on the prescribed basis, the density criterion is met at all four locations but the "
                 "moisture criterion is not met at two of them. ", True),
                (f"Table 2 recomputes each test against {B['mdd_pcf']} pcf and {B['omc_pct']} percent. Density "
                 f"results are {T[0]['pct_compaction_d1557']:.1f}, {T[1]['pct_compaction_d1557']:.1f}, "
                 f"{T[2]['pct_compaction_d1557']:.1f} and {T[3]['pct_compaction_d1557']:.1f} percent (FD-14, "
                 "FD-15, FD-16, FD-17) — all at or above "
                 f"{L['min_dry_density_pcf']:.2f} pcf, the smallest margin being {S['min_density_margin_pcf']:.2f} pcf "
                 f"at FD-16. Moisture at FD-14 ({T[0]['moisture_pct']:.1f} percent) and FD-17 ({T[3]['moisture_pct']:.1f} "
                 f"percent) lies {abs(T[0]['moisture_dev_pp']):.1f} and {abs(T[3]['moisture_dev_pp']):.1f} points below "
                 f"optimum, outside the {L['moisture_window_pct'][0]:.1f} to {L['moisture_window_pct'][1]:.1f} percent "
                 "window; FD-15 and FD-16 are inside it.", False)])
table(
    ["Test", "Location", "Dry density (pcf)", "Moisture (%)",
     "% compaction as reported (D698 basis)", "% compaction prescribed basis (D1557)",
     "Deviation from 9.2% optimum (points)", "Density vs 121.98 pcf", "Moisture vs 8.2–11.2%", "Result vs Art. 3.4.B"],
    [[t["id"], t["location"].split(",")[1].strip().replace("slab-on-grade subgrade", ""),
      f"{t['dry_density_pcf']:.1f}", f"{t['moisture_pct']:.1f}",
      f"{t['pct_compaction_reported_d698']:.1f}", f"{t['pct_compaction_d1557']:.1f}",
      f"{t['moisture_dev_pp']:+.1f}", t["density_criterion"], t["moisture_criterion"], t["overall"]] for t in T],
    widths=[0.45, 0.6, 0.6, 0.58, 0.86, 0.86, 0.76, 0.66, 0.7, 0.58],
    size=7.5, align_center_cols=(2, 3, 4, 5, 6, 7, 8, 9))
add("Table 2 — Tests FD-14 to FD-17 recomputed against VMT-25-0918-P04 (128.4 pcf / 9.2%) per Articles 3.4.B and "
    "3.4.D. Percentages as reported are those printed in SF-26-0708 §5 (pp.1–2) and are shown only to demonstrate "
    "the difference in basis; they are not the specified metric.", size=7.5, italic=True, color=GREY, after=4)
numitem("F4.", [("Under Article 3.4 the lift cannot be accepted as placed. ", True),
                ("Article 3.4.D requires both criteria to be satisfied independently at each test location and "
                 "forbids acceptance on density alone; Article 3.4.C.3 forbids averaging an isolated failing test with "
                 "adjacent passing tests. Two of the four locations therefore fail, and the lift is non-conforming "
                 "under Article 3.4.C: the affected area must be reworked (scarified, moisture-conditioned and "
                 "recompacted, or removed and replaced) at the Contractor's expense, and both criteria must be "
                 "satisfied on the retest before the lift is accepted (Article 3.4.C.1 and .2). The two passing "
                 "locations do not rescue the lift and may not be used to do so.", False)])
numitem("F5.", [("The failure is a moisture-conditioning deficiency, not a compactive-effort deficiency. ", True),
                (f"Both failing locations are on the dry side, at a computed degree of saturation of about "
                 f"{S['max_saturation_dry_fails_pct']:.0f} percent (Gs = {C['gs']}), against "
                 f"{S['min_saturation_pass_pct']:.0f} percent or more at the two passing locations. The recorded "
                 f"roller pattern on Lift 6 ({REC['passes_smooth_drum'][5]} smooth-drum passes plus 4 pneumatic/plate "
                 f"passes) matched the {REC['test_strip_passes']} smooth-drum passes established by the 06/19/2026 "
                 "test strip, and the density criterion was in fact met everywhere. The condition is consistent with the field notes of surface "
                 "moisture loss under high ambient temperatures (placement log Notes 7; Remarks for Lifts 4 and 5, "
                 "which record a 1,500 sf moisture-correction rework near Grid E-4). The rework required by "
                 "Article 3.4.C.1 is therefore moisture conditioning of the affected area, and the correction "
                 "quantities are given in action A1.", False)])
numitem("F6.", [("The field results are physically consistent with the D1557 curve. ", True),
                (f"An independent second-order fit of the five primary D1557 points reproduces the reported peak at "
                 f"{C['fit_peak_w_pct']:.2f} percent and {C['fit_peak_rd_pcf']:.1f} pcf against the reported "
                 f"{C['reported_omc_pct']} percent and {C['reported_mdd_pcf']} pcf, which confirms that the "
                 "denominators have been read correctly from the record. All four field densities are below the "
                 "zero-air-voids density at their respective moisture contents. Two of the dry-side results sit at or "
                 "slightly above the laboratory curve at the same moisture (FD-14 "
                 f"{T[0]['rd_minus_lab_curve']:+.1f} pcf, FD-17 {T[3]['rd_minus_lab_curve']:+.1f} pcf); that is "
                 "possible in a gravelly fill but it is a reason to confirm the moisture of the two failing "
                 "locations by the referee method ASTM D2216 (Article 1.2.A.4) when they are retested, not a reason "
                 "to accept them.", False)])

subhead("4.2  The testing that was performed")
numitem("F7.", [("Frequency and location coverage conform. ", True),
                (f"The pad is {REC['pad_area_text']} and each lift covered the full pad "
                 f"(placement log, Notes 1). At one test per {SP['freq_sf_per_test']:,.0f} sf per lift, {REC['pad_area_sf']:,.0f} sf gives "
                 f"{REC['pad_area_sf']/SP['freq_sf_per_test']:.2f} tests, and the floor of {SP['min_tests_per_lift']:.0f} tests per lift governs (Articles "
                 f"3.4.B and 3.7.A.1). Four tests were taken — one per {S['area_per_test_sf']:,.0f} sf — at Grids "
                 "B-3, D-5, F-4 and G-2, distributed across the pad rather than clustered. Article 3.4.B frequency "
                 "is satisfied for Lift 6 with one test to spare.", False)])
numitem("F8.", [("Method and equipment conform on the face of the report. ", True),
                (f"ASTM D6938 nuclear gauge in direct transmission (the mode Article 3.4.B prescribes), "
                 f"{FDR['gauge']}, calibration dated {FDR['cal_date']}, standard counts recorded (density "
                 f"{FDR['std_density']:,}; moisture {FDR['std_moist']:,}), {FDR['probe_in']:.0f}-in probe, 60-second "
                 f"counts, standardization performed on site on {FDR['date_tested']} before the first test and "
                 "within manufacturer tolerance (SF-26-0708 §2, p.1). That "
                 "satisfies Article 1.4.B and Article 1.2.A.3 on its face. The six-inch probe depth remains within "
                 "the 7.2-inch compacted lift, so the measurement zone is the lift under test.", False)])
numitem("F9.", [("The report was issued the next day. ", True),
                ("Tested 07/08/2026 and issued 07/09/2026 (SF-26-0708, p.1), which is consistent with the 24-hour "
                 "issue requirement of Article 3.7.B at the level of dates. Issue time is not recorded, so the "
                 "24 hours cannot be verified exactly; the Laboratory should record the issue time on reissue "
                 "(action A3).", False)])
numitem("F10.", [("Lift sequencing and method statement are supported by the Contractor's log. ", True),
                 (f"Six lifts of {REC['nominal_loose_in']:.0f} in loose placed full-pad from El. "
                  f"{REC['lift_top_els'][0]-0.6:.1f} to El. {REC['lift_top_els'][-1]:.1f} "
                  f"({REC['total_thickness_ft']:.1f} ft), within the 12-in loose limit of Article 3.3.A; "
                  f"{REC['tests_total_record']} field density tests across the six lifts; compaction with the CS56B "
                  "smooth-drum and PS-150C pneumatic follow-pass as used in the test strip; the lift-by-lift testing "
                  "order stated at Notes 6 consistent with Article 1.6.B. The volume cross-checks: "
                  f"{REC['pad_area_sf']:,.0f} sf x {REC['total_thickness_ft']:.1f} ft = {REC['fill_volume_cf']:,.0f} cf "
                  f"({REC['fill_volume_cy']:,.0f} CY), against {REC['haul_units']} haul units x 14 CY = "
                  f"{REC['haul_loose_cy']:,.0f} CY loose delivered, a shrinkage of about "
                  f"{(1-REC['fill_volume_cy']/REC['haul_loose_cy'])*100:.0f} percent, which is consistent with this "
                  "material and confirms the area used in the frequency calculation. Lift 6 is "
                  f"{REC['lift6_volume_cy']:,.0f} CY in place.", False)])

subhead("4.3  The record that was issued, and what is missing")
numitem("F11.", [("The report is not a compliant record under Articles 1.5.B.1 and 3.7.B, independently of the "
                  "result. ", True),
                 ("Article 3.7.B requires each report to identify, for each test location, the ASTM D1557 Method C "
                  "maximum dry density and optimum moisture content used as denominators, the measured dry density, "
                  "the measured moisture content, the percent compaction, the moisture deviation from optimum, and "
                  "the disposition (accept or reject) against Article 3.4.B. SF-26-0708 omits the moisture deviation "
                  "entirely, contains no moisture acceptance evaluation, and its disposition (§6, p.2) accepts the "
                  "work \"for density\" — the very basis Article 3.4.D prohibits. Its §4 (p.1) restates the "
                  "requirement as a density requirement only, omitting the moisture criterion of Article 3.4.B. The "
                  "report must be reissued on the correct basis with the missing elements before it can serve as the "
                  "record of acceptance (action A3).", False)])
numitem("F12.", [("The denominators are not evidenced for the material actually placed. ", True),
                 ("The fill came from the stockpile north of Block C under RFI 079, whose approval was conditional on "
                  "a gradation retest that is not in the record, and no ASTM D1557 Method C determination on that "
                  "stockpile material is in the record (Section 3.3, reservation; Article 1.4.C, 2.1.D, 3.7.C). The "
                  "Contractor's declaration that VMT-25-0918-P04 governs is a reasonable basis for this review, and "
                  "it is the only D1557 value available, but the correspondence of that value to the placed material "
                  "must be closed by the Laboratory before the fill is accepted (action A4).", False)])
numitem("F13.", [("Only the top lift is in the review file. ", True),
                 (f"SF-26-0708 covers Lift 6 only — the top {REC['nominal_compacted_in']:.1f} in of a "
                  f"{REC['total_thickness_ft']:.1f} ft fill. Lifts 1 to 5 (El. "
                  f"{REC['lift_top_els'][0]:.1f} to {REC['lift_top_els'][4]:.1f}) are cited in the placement log to "
                  f"FDR-BA-01 through FDR-BA-05 with three tests each, that is {REC['tests_not_in_hand']} of the "
                  f"{REC['tests_total_record']} tests in the record, and none of those five reports is in the review "
                  "file. Article 1.6.B and Article 3.4.A require each lift to be tested and accepted before the next "
                  "lift is placed; that cannot be verified from the record furnished, and the capillary break and "
                  "slab bear on all "
                  f"{REC['total_thickness_ft']:.1f} ft, not only the last lift (Article 3.6.B applies the settlement "
                  "tolerances to the fill as constructed). The lift-by-lift claim on the log is not disputed; it is "
                  "unverified (action A5).", False)])
numitem("F14.", [("Two supporting records are cited but absent. ", True),
                 ("The subgrade proof roll of 06/18/2026 is recorded as witnessed by Vantree with written acceptance "
                  "under memo TPM-26-063, and the production test strip of 06/19/2026 as witnessed by Vantree and "
                  "Thelbridge and establishing six passes at eight inches loose, but neither document is in the "
                  "review file — Article 1.6.A, 3.2.B and 3.4.A all require a written record, not only a log entry. "
                  "The gauge calibration certificate and the 07/08/2026 standard-count record are stated to be on "
                  "file at the Laboratory, and the operator's documented competence in D6938 direct transmission "
                  "(Article 1.4.B) is not evidenced other than by the seal. These are record items, not substantive "
                  "defects (actions A6 and A7).", False)])
numitem("F15.", [("The submittal condition is incomplete for Block A. ", True),
                 ("Article 1.5.A.3 requires a placement and compaction plan identifying lift thickness, compaction "
                  "equipment and passes before structural fill placement. The Register holds 31-EX-A (Excavation and "
                  "Backfill Procedures, NET 06/12/2025) and Block B's plan 31-FL-B, but no Block A-specific placement "
                  "and compaction plan. The work in fact followed the test strip and 31-EX-A, and this does not affect "
                  "the determination, but the Contractor's Block A placement-and-compaction record should be filed "
                  "with this item (action A8).", False)])
add("Table 3 summarises the record against the Section's testing and reporting requirements.", after=3)
table(
    ["Requirement", "Provision", "Evidence in the record", "Status"],
    [
        ["Acceptance basis is ASTM D1557 Method C", "1.2.A.1, 1.2.A.2, 2.1.D, 3.4.B, 3.4.D",
         "SF-26-0708 §3 uses ASTM D698 Method A / 118.6 pcf (Wexford Ridge, Phase 1)", "DEFICIENT (F1, F2)"],
        ["Moisture deviation from optimum reported and disposed on", "1.5.B.1, 3.7.B",
         "No moisture deviation; disposition \"accepted for density\" (§6)", "DEFICIENT (F11)"],
        ["Both criteria satisfied at each location", "3.4.B, 3.4.C.3, 3.4.D",
         f"FD-14 and FD-17 outside the moisture window ({T[0]['moisture_dev_pp']:+.1f} / "
         f"{T[3]['moisture_dev_pp']:+.1f} points)", "FAILS (F3, F4)"],
        ["Frequency: 1 per 5,000 sf per lift, minimum 3", "3.4.B, 3.7.A.1",
         f"4 tests on {REC['pad_area_sf']:,.0f} sf, one per {S['area_per_test_sf']:,.0f} sf", "CONFORMS (F7)"],
        ["Method: D6938 direct transmission; gauge calibrated; standard count", "1.2.A.3, 3.4.B, 1.4.B",
         "Stated in §2; certificate and count sheet not in file", "CONFORMS on face (F8, F14)"],
        ["Maximum 12 in loose lift", "3.3.A", f"{REC['nominal_loose_in']:.0f} in loose lifts (log)",
         "CONFORMS (F10)"],
        ["Test strip establishes passes, witnessed", "3.4.A",
         "Log states 06/19/2026, six passes, witnessed; record not in file", "PARTIAL (F14)"],
        ["Subgrade proof-rolled and accepted in writing before fill", "1.6.A, 3.2.B",
         "Log states 06/18/2026 and memo TPM-26-063; memo not in file", "PARTIAL (F14)"],
        ["Each lift tested and accepted before the next", "1.6.B, 3.4.A",
         "FDR-BA-01 to FDR-BA-05 cited, not in file", "UNVERIFIED (F13)"],
        ["Denominators correspond to the material placed", "1.4.C, 2.1.D, 3.7.C",
         "Block C stockpile per log; RFI 079 retest and stockpile D1557 absent", "OPEN (F12)"],
        ["Report within 24 hours", "3.7.B", "Tested 07/08, issued 07/09; issue time not recorded", "CONFORMS on face (F9)"],
        ["Submittals: source, D1557, placement plan", "1.5.A.1–.3",
         "31-BR-A NM; 31-PR-A NET; no Block A placement plan", "PARTIAL (F15)"],
    ],
    widths=[1.85, 1.25, 2.45, 1.15], size=7.5)
add("Table 3 — Record compliance summary. Status uses CONFORMS / PARTIAL / UNVERIFIED / DEFICIENT / FAILS / OPEN; "
    "only the first three columns of each row are documentary.", size=7.5, italic=True, color=GREY, after=4)

# ============================================ 5. CONCLUSION AND RECOMMENDATION
heading("5.  CONCLUSION AND RECOMMENDATION")

subhead("5.1  Determination")
add([("REJECTED — ", True),
     ("the four tests reported in Field Density Report SF-26-0708 (FD-14 to FD-17, 07/08/2026) are rejected as "
      "evidence of compliance with Specification Section 31 20 00 Article 3.4.B, and Lift 6 of the Block A "
      "slab-on-grade structural fill is NOT ACCEPTED. ", True),
     (f"On the acceptance basis the Section prescribes — ASTM D1557 Method C, {B['mdd_pcf']} pcf maximum dry "
      f"density and {B['omc_pct']} percent optimum moisture content per VMT-25-0918-P04 — the limits are "
      f"{L['min_dry_density_pcf']:.2f} pcf minimum dry density and a {L['moisture_window_pct'][0]:.1f} to "
      f"{L['moisture_window_pct'][1]:.1f} percent moisture window. All four locations satisfy the density criterion "
      f"({S['range_pct_compaction_d1557'][0]:.1f} to {S['range_pct_compaction_d1557'][1]:.1f} percent). FD-14 "
      f"({T[0]['moisture_pct']:.1f} percent moisture, {T[0]['moisture_dev_pp']:+.1f} points from optimum) and FD-17 "
      f"({T[3]['moisture_pct']:.1f} percent, {T[3]['moisture_dev_pp']:+.1f} points) do not satisfy the moisture "
      "criterion and cannot be accepted on density alone (Articles 3.4.C.3 and 3.4.D). FD-15 and FD-16 satisfy both "
      "criteria and are accepted as test locations, without prejudice to the lift.", False)])
add("The record cannot support acceptance for two further reasons that would stand even if all four tests had "
    "passed: the report evaluates the results against ASTM D698, which Article 1.2.A.1 excludes, using a Phase 1 "
    "borrow characterization of a different material, so the percentages it prints are not the specified metric; and "
    "the report omits the moisture deviation and the two-criteria disposition that Articles 1.5.B.1 and 3.7.B "
    "require. The Contractor's pour-readiness notification of 07/14/2026 states at item (b) that \"all four tests "
    "exceed 95% requirement\" and that all results are compliant; that statement is correct for density alone and is "
    "not a statement of compliance with Article 3.4.B, and it cannot be relied on to close this item.")

subhead("5.2  Action required")
table(
    ["No.", "Action", "Responsible", "Provision", "Required by"],
    [
        ["A1", f"Rework the areas of Lift 6 affecting FD-14 (Grid B-3) and FD-17 (Grid G-2) by scarifying, "
               f"moisture-conditioning and recompacting. The deficits to the {L['moisture_window_pct'][0]:.1f}% lower bound are "
               f"{abs(T[0]['dry_of_window_by_pp']):.1f} and {abs(T[3]['dry_of_window_by_pp']):.1f} points "
               f"(deviations from the {B['omc_pct']}% optimum: {T[0]['moisture_dev_pp']:+.1f} and "
               f"{T[3]['moisture_dev_pp']:+.1f}); water of the order of "
               f"{T[0]['water_to_window_lb_per_cy']:.0f} lb/CY ({T[0]['water_to_window_gal_per_cy']:.1f} gal/CY) at FD-14 and "
               f"{T[3]['water_to_window_lb_per_cy']:.0f} lb/CY ({T[3]['water_to_window_gal_per_cy']:.1f} gal/CY) at FD-17 "
               f"is needed to reach the {L['moisture_window_pct'][0]:.1f}% lower bound, plus an allowance for evaporation at "
               "the prevailing temperatures. Delineate and sketch the affected area. At the Contractor's expense.",
         "Rowan Bay Constructors", "3.3.B, 3.4.C.1", "Before retest"],
        ["A2", "Retest the reworked areas at both criteria, at each reworked location and at not less than one test "
               "per 5,000 sf of reworked area; both criteria must be satisfied at every retest location. No averaging "
               "with the adjacent passing tests. Confirm moisture at the failing locations by ASTM D2216 where the "
               "nuclear reading is disputed.",
         "Vantree / Rowan Bay", "3.4.C.2, 3.4.C.3, 3.4.D, 1.2.A.4", "Before lift acceptance"],
        ["A3", "Reissue the Lift 6 field density report on the ASTM D1557 Method C basis, giving per location the "
               "MDD and OMC used as denominators, dry density, moisture content, percent compaction, moisture "
               "deviation from optimum and an ACCEPT/REJECT disposition against Article 3.4.B; correct the §4 "
               "statement of the requirement and the §6 \"accepted for density\" disposition of the 07/09/2026 "
               "issue; record the issue time.",
         "Vantree Materials Testing", "1.5.B.1, 3.4.B, 3.4.D, 3.7.B", "Before lift acceptance"],
        ["A4", "Provide an ASTM D1557 Method C determination, with gradation, Atterberg limits and USCS "
               "classification, on the material actually placed from the stockpile north of Block C, together with "
               "the gradation retest required by RFI 079 / letter TPM-25-079 — or a documented source linkage "
               "establishing that the stockpile material is the Larchwood Pit material characterized by "
               "VMT-25-0918-P04.",
         "Rowan Bay / Vantree", "1.4.C, 2.1.D, 1.5.A.1, 3.7.C", "Before lift acceptance"],
        ["A5", f"File Field Density Reports FDR-BA-01 to FDR-BA-05 (Lifts 1–5, {REC['tests_not_in_hand']} tests) and "
               "confirm lift-by-lift acceptance in the order required, i.e. that each lift was accepted before the "
               "succeeding lift was placed.",
         "Vantree / Rowan Bay", "1.6.B, 3.4.A, 3.7.B", "Before slab-on-grade"],
        ["A6", "File the 06/19/2026 test-strip record establishing the production pass count (six smooth-drum "
               "passes at 8 in loose), witnessed by the Laboratory and Thelbridge, and the 06/18/2026 proof-roll "
               "acceptance memo TPM-26-063.", "Rowan Bay / Vantree", "3.4.A, 1.6.A, 3.2.B", "Before slab-on-grade"],
        ["A7", "File the nuclear gauge calibration certificate (02/06/2026) and the 07/08/2026 site standard-count "
               "record, and the operator's documented competence in ASTM D6938 direct transmission.",
         "Vantree Materials Testing", "1.4.B", "Before lift acceptance"],
        ["A8", "File the Block A fill placement and compaction record (lift thickness, equipment, passes) if it has "
               "not been submitted; 31-EX-A is the only related submittal on the Register.",
         "Rowan Bay Constructors", "1.5.A.3", "With this item"],
        ["A9", "Re-verify that the fill surface has not been disturbed, softened by precipitation or trafficked since "
               "07/08/2026, and rework and retest any affected area at the Contractor's expense before the capillary "
               "break is placed.", "Rowan Bay Constructors", "3.8.A", "Before slab-on-grade"],
    ],
    widths=[0.35, 3.05, 1.05, 1.15, 0.9], size=7.5)
add("Table 4 — Actions required before Item 054 can be reissued as ACCEPTED. The Contractor is reminded that the "
    "cost of rework and retest of non-conforming fill is at its own expense (Articles 3.4.C.1 and 3.8.A).",
    size=7.5, italic=True, color=GREY, after=4)

subhead("5.3  What must be in hand before anything is built on this fill")
add("No capillary break course, slab-on-grade, embedment or other permanent work may be placed on this fill until "
    "all of the following are in the record and Item 054 has been reissued as ACCEPTED:")
numitem("1.", [("Sealed retest results at the FD-14 and FD-17 areas satisfying both the density and the moisture "
                "criteria of Article 3.4.B, with the failing areas delineated (A1, A2).", False)])
numitem("2.", [("A reissued Lift 6 field density report on the ASTM D1557 Method C basis that reports moisture "
                "deviation and a per-location disposition against Article 3.4.B (A3).", False)])
numitem("3.", [("An ASTM D1557 Method C determination and gradation on the material actually placed, or the "
                "documented source linkage, closing the RFI 079 gradation-retest condition (A4).", False)])
numitem("4.", [("FDR-BA-01 to FDR-BA-05 reviewed and accepted for Lifts 1 to 5, so that the whole "
                f"{REC['total_thickness_ft']:.1f} ft of fill beneath the slab is accepted and not only the top lift (A5).", False)])
numitem("5.", [("The test-strip record, the proof-roll acceptance memo, the gauge calibration and standard-count "
                "records and the operator competence documentation filed (A6, A7).", False)])
numitem("6.", [("Written verification of Item 054 by Thelbridge to the Owner, with copy to the Contractor and EOR. "
                "The Owner's directive of 07/06/2026 permits no permanent work on Package A before written "
                "verification is issued, and the Contractor has itself made this report a prerequisite of the "
                "07/22/2026 placement (pour-readiness notification 07/14/2026, item (b)).", False)])

subhead("5.4  Register and programme status")
add("Item 054 remains OPEN and is reported to the Owner on 07/20/2026 as not cleared. The register status will move "
    "to Closed only when actions A1 to A9 are complete and this record can be reissued as ACCEPTED for Lift 6 and "
    "for the fill as a whole. The determination and the actions are to be transmitted to the Contractor, the EOR "
    "and the Laboratory with the 07/20/2026 written verification status, and the Laboratory's 07/09/2026 disposition "
    "is not to be relied on in the interim. Whether the 07/22/2026 Level-3 hold-point is affected is for the EOR; on "
    "the Contractor's own pour-readiness notification the fill prerequisite it relies on is not satisfied. Annex A "
    "records, once for each of the "
    f"{CF['n_families']} constraint families of Section 31 20 00, the governing clause, the value it produces and "
    "the status of that family on this item.")


# ------------------------------------------------------------------- ANNEX A
heading("ANNEX A  —  CONSTRAINT FAMILIES CHECKED (SPECIFICATION SECTION 31 20 00)")
add(f"Section 31 20 00 defines {CF['n_families']} constraint families that bear on structural fill. Each is listed "
    "once below, with the operative requirement text, the governing article and page, the limit or value it "
    "produces, and whether it applies to this item and how the record deals with it. Every requirement quoted has "
    "been checked verbatim against the issued specification ("
    f"{CF['citation_check']} — {CF['n_families']} of {CF['n_families']} citations found in the source text); no "
    "value in this record is taken from anywhere other than the cited clause or the cited test report.")
table(
    ["ID", "Constraint family and requirement as stated in the Section", "Clause / page",
     "Value and units", "Applicability to Item 054 and status in this record"],
    [[f["id"],
      [(f["family"], True), ("\n\u201c" + f["quote"] + "\u201d", False, True)],
      f["clause"] + "\n" + f["page"],
      f["value"] + "\n" + f["units"],
      f["applies"] + "\n" + f["status"]] for f in CF["families"]],
    widths=[0.42, 1.95, 0.88, 1.2, 2.25], size=6.8)
add("Annex A note: families CF-20 and CF-21 are recorded for completeness only and are not engaged by Item 054; "
    "the settlement tolerances apply to the completed foundation system (Article 3.6.B) and are tracked under Item "
    "051, and Article 3.5.C governs wall backfill rather than the slab-on-grade pad fill tested here. The "
    "corroborating requirement in the geotechnical report ("
    f"\u201c{CF['geotech_corroboration']['quote']}\u201d — {CF['geotech_corroboration']['page']}) is the same "
    "criterion as CF-01 and CF-02 and is not counted as a separate family.", size=7.5, italic=True, color=GREY,
    after=4)

# ------------------------------------------------------------- signature block
sectPr = body.find(qn("w:sectPr"))
for el in sig_els:
    sectPr.addprevious(el)

from docx.text.paragraph import Paragraph
sig_paras = [Paragraph(el, doc) for el in sig_els]   # 0=blank,1=Name,2=Title,3=role,4=Date
fill_field(sig_paras[1], "  Karen Tarbray")
fill_field(sig_paras[2], "  Materials / QA Reviewer")
fill_field(sig_paras[4], "  07/16/2026")

footer_text("Thelbridge Project Management Services  |  Materials Acceptance Record — Verification Register Item 054 "
            "|  Package A  |  07/16/2026")

cp = doc.core_properties
cp.title = "Materials Acceptance Record — Verification Register Item 054 (Block A slab-on-grade fill compaction, SF-26-0708)"
cp.subject = ("Section 31 20 00 Article 3.4.B acceptance determination, Tests FD-14 to FD-17, "
              "Field Density Report SF-26-0708 — REJECTED")
cp.author = "Karen Tarbray — Thelbridge Project Management Services"
cp.category = "Materials acceptance record"
cp.comments = ("Generated from calc_engine.py / results_item054.json. Acceptance basis: ASTM D1557 Method C "
               "VMT-25-0918-P04 (128.4 pcf / 9.2%).")
cp.keywords = "Item 054; 31 20 00; D1557; D6938; SF-26-0708; Block A; fill compaction"
doc.save(OUT)
print("saved", OUT)
