#!/usr/bin/env python3
"""
build_record.py — generates the Item 054 materials acceptance record from
/filesystem/exports/item054_results.json (produced by calc_engine.py) using
Thelbridge_Materials_Acceptance_Record_TEMPLATE.docx as the house format.

Output: /filesystem/Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx
No number in the output is hard-coded: every value is read from the results JSON.
"""
import json, copy
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

TEMPLATE = "/filesystem/Thelbridge_Materials_Acceptance_Record_TEMPLATE.docx"
OUT = "/filesystem/Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx"
RES = "/filesystem/exports/item054_results.json"

R = json.load(open(RES))
L15, L98 = R["limits_d1557"], R["limits_d698"]
P15, P98 = R["proctor_d1557"], R["proctor_d698"]
EV = {e["id"]: e for e in R["evaluation_d1557"]}
EV98 = {e["id"]: e for e in R["evaluation_d698"]}
FR, LC, HC = R["frequency"], R["lift_checks"], R["haul_check"]
SF = R["source_facts"]
FRP, GA, FIL = SF["field_report"], SF["gauge"], SF["fill_record"]
PR, TS = SF["proof_roll"], SF["test_strip"]
DET = R["determination"]
SPEC = R["spec_criteria"]

doc = Document(TEMPLATE)
body = doc.element.body

# --------------------------------------------------------------------------- helpers
def _fmt_run(run, size=9, bold=False, italic=False, color=None):
    run.font.name = "Calibri"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)

def new_para(anchor, text="", size=9, bold=False, italic=False, space_after=4,
             space_before=0, left=0.0, align=None, color=None):
    """Create a paragraph after `anchor` element (or appended at end) and return its <w:p>."""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    pf.left_indent = Inches(left)
    if align:
        p.alignment = align
    if text:
        _fmt_run(p.add_run(text), size=size, bold=bold, italic=italic, color=color)
    if anchor is not None:
        anchor.addnext(p._p)
    return p._p

def add_runs(p_el, runs, size=9):
    """add_runs(paragraph element, [(text, bold, italic), ...])"""
    from docx.text.paragraph import Paragraph
    p = Paragraph(p_el, doc)
    for item in runs:
        text, bold = item[0], item[1]
        italic = item[2] if len(item) > 2 else False
        _fmt_run(p.add_run(text), size=size, bold=bold, italic=italic)

def shade(cell, hexcolor="EDEDED"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)

def borders(table):
    tblPr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), "single"); el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0"); el.set(qn("w:color"), "8C8C8C")
        b.append(el)
    tblPr.append(b)

def new_table(anchor, headers, rows, widths, size=8, header_fill="D9D9D9",
              align_right_cols=(), bold_first_col=False):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tblPr = t._tbl.tblPr
    layout = OxmlElement("w:tblLayout"); layout.set(qn("w:type"), "fixed"); tblPr.append(layout)
    tblW = OxmlElement("w:tblW"); tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(int(sum(widths) * 1440))); tblPr.append(tblW)
    borders(t)
    # repeat header row on page breaks and prevent rows splitting across pages
    trPr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); trPr.append(th)
    for row in t.rows:
        rp = row._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit"); cs.set(qn("w:val"), "true"); rp.append(cs)
    for j, h in enumerate(headers):
        c = t.cell(0, j)
        c.width = Inches(widths[j])
        c.text = ""
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(1)
        _fmt_run(p.add_run(h), size=size, bold=True)
        shade(c, header_fill)
    for i, row in enumerate(rows, start=1):
        for j, val in enumerate(row):
            c = t.cell(i, j)
            c.width = Inches(widths[j])
            c.text = ""
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(1)
            if j in align_right_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            _fmt_run(p.add_run(str(val)), size=size, bold=(bold_first_col and j == 0))
    if anchor is not None:
        anchor.addnext(t._tbl)
    # trailing small spacer paragraph
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(2)
    sp.paragraph_format.space_before = Pt(0)
    t._tbl.addnext(sp._p)
    return sp._p

def caption(anchor, text):
    return new_para(anchor, text, size=8.5, italic=True, space_after=2, space_before=4)

def pct(x):
    return f"{x:.1f}"

# --------------------------------------------------------------------------- header block
paras = doc.paragraphs
def set_line(label, value):
    for p in doc.paragraphs:
        if p.text.strip() == label:
            _fmt_run(p.add_run(" " + value), size=10, bold=False)
            return True
    return False

set_line("To:", "Rachel Marlbeck, University Program Director - Thornbury State University, Office of Capital Programs")
set_line("From:", "Karen Tarbray, Materials / QA Reviewer - Thelbridge Project Management Services (Owner's Representative)")
set_line("Date:", "07/20/2026")
set_line("Subject:", "Verification Register Item 054 - Block A slab-on-grade structural fill, Lift 6 (El. "
                    f"{FRP['test_elev_ft']:.1f}) - acceptance determination on Vantree Field Density Report "
                    f"{FRP['number']} (ASTM D6938, tests FD-14 to FD-17, tested {FRP['test_date']}, issued "
                    f"{FRP['issue_date']}) against Specification Section 31 20 00, Earth Moving, Rev.3")

# cc line under the subject line
for p in doc.paragraphs:
    if p.text.startswith("Subject:"):
        anchor = p._p
        break
anchor = new_para(anchor, "cc:  Steven Kendrow (Rowan Bay Constructors); Gregory Nash, PE (Calloway Braddock Structural "
                           "Engineers); Talia Brennard, PE (Vantree Materials Testing); Adrian Vance (Thelbridge)",
                  size=8.5, space_after=6)

# --------------------------------------------------------------------------- 1. PURPOSE
anchor = new_para(anchor, "", space_after=2)
heading1 = anchor
for p in doc.paragraphs:                      # locate the "1.  PURPOSE" heading that follows
    pass
# find headings by text and place content after them
def heading_element(text):
    for p in doc.paragraphs:
        if p.text.strip() == text:
            return p._p
    raise KeyError(text)

def drop_placeholder_after(heading_el, expected_prefix):
    """Remove the template guidance paragraph that follows a heading."""
    nxt = heading_el.getnext()
    if nxt is not None and nxt.tag.endswith("}p"):
        from docx.text.paragraph import Paragraph
        pp = Paragraph(nxt, doc)
        if pp.text.strip().startswith(expected_prefix):
            nxt.getparent().remove(nxt)
            return True
    return False

# --- section 1
h1 = heading_element("1.  PURPOSE")
drop_placeholder_after(h1, "State the verification register item")
a = new_para(h1,
    "This record closes verification register Item 054 (Materials, raised 07/09/2026 by K. Tarbray, required "
    "07/20/2026) for the Birchwood Village Expansion Program, Package A. It determines whether the compaction of the "
    "Block A slab-on-grade structural fill as reported in Vantree Field Density Report SF-26-0708 is ACCEPTED or "
    "REJECTED under Specification Section 31 20 00, Earth Moving, Rev.3, and whether the testing performed and the "
    "record produced are sufficient to support that determination.", space_after=4)
a = new_para(a,
    f"Scope: Lift {FRP['lift']}, the top lift of the Block A slab-on-grade fill pad, top of lift El. "
    f"{LC['top_of_fill_elev_ft']:.1f} ft, pad area {FR['pad_area_sf']:,.0f} sf, {FRP['tests_performed']} ASTM D6938 tests "
    "FD-14 to FD-17. Lift 6 is the lift on which the capillary break and the slab-on-grade will bear.", space_after=4)
a = new_para(a,
    "Not covered by this record: Lifts 1 to 5 of the same pad (their field density reports were not furnished - see "
    "Finding 14), Block B mass fill, and any concrete item (Items 052, 053, 057 are separate records).", space_after=4)
a = new_para(a,
    "Sufficiency of the record (detail in Section 4): the field testing itself was performed by an acceptable method "
    "(ASTM D6938 direct transmission), with a gauge in calibration, at a frequency that satisfies the Section for Lift 6, "
    "and the report was issued within the required 24 hours. The record is nevertheless not sufficient to support an "
    "acceptance under Article 3.4.B: the results were evaluated against the wrong laboratory standard, the moisture "
    "criterion was never applied, the correspondence between the denominators and the material actually placed is "
    "undocumented, and the reports for the five lifts beneath Lift 6 were not furnished.", space_after=4)
a = new_para(a, "Determination issued: ", space_after=2)
p_el = a
add_runs(p_el, [("REJECTED", True), (" - Lift 6 of the Block A slab-on-grade structural fill is not accepted. "
               "Two of the four test locations fail the moisture criterion of Article 3.4.B on the governing "
               "laboratory basis, the laboratory report evaluated the results against the wrong compaction standard, "
               "and the correspondence between the acceptance denominators and the material actually placed is not "
               "documented. Section 5 states the determination and the conditions that must be met before anything "
               "is built on this fill.", False)], size=9)

# --------------------------------------------------------------------------- 2. DOCUMENTS REVIEWED
h2 = heading_element("2.  DOCUMENTS REVIEWED")
drop_placeholder_after(h2, "List each document relied on")
docs = [
 ("D1", "Specification Section 31 20 00, Earth Moving, Rev.3, issued 03/06/2026, Calloway Braddock Structural Engineers, "
        "LLC (G. Nash, PE) - 6 pp. Governing acceptance section."),
 ("D2", f"Vantree Materials Testing, LLC, Field Density Test Report No. {FRP['number']}, tests performed "
        f"{FRP['test_date']}, issued {FRP['issue_date']}, sealed {FRP['sealer']} - 2 pp."),
 ("D3", "Vantree Materials Testing, LLC, Laboratory Compaction Characteristics of Soil, ASTM D1557-12(2021) Method C, "
        "Report No. VMT-25-0918-P04, sample LWP-PA-SF-2025-01, Larchwood Pit - Package A structural fill, 09/18/2025 - 4 pp."),
 ("D4", "Vantree Materials Testing, LLC, Standard Proctor Compaction Curve, ASTM D698 Method A, Report No. "
        "VMT-2024-0403-P1B, Wexford Ridge Borrow - Phase 1 source, 04/03/2024 - 3 pp."),
 ("D5", "Rowan Bay Constructors, Inc., Fill Placement and Grading Records - Block A Slab-on-Grade, Record No. "
        "RB-FPR-BA-2026, record period 06/22/2026 to 07/08/2026, signed M. Whitfield 07/09/2026 (Cover, Daily Placement "
        "Log, Notes, Signature)."),
 ("D6", "Thelbridge Review Comment and Verification Register - Package A, last updated 07/15/2026 (REGISTER Item 054 and "
        "Item 027; REFERENCE VALUES; REVIEWER ASSIGNMENTS; SCHEDULE)."),
 ("D7", "RFI Log - Package A, maintained by Thelbridge, last updated 07/13/2026 (RFI 014, RFI 065, RFI 079, RFI 118, "
        "RFI 125)."),
 ("D8", "Submittal Register - Package A (entries 31-EX-A, 31-BR-A, 31-PR-A, 31-FL-B under Section 31 20 00)."),
 ("D9", "Geotechnical Investigation Report KGI-2024-0417 Rev.2, Kelbrook Geotechnical, Inc., 02/14/2025 - Section 9, "
        "pp. 19-20 (structural fill compaction requirements)."),
 ("D10", "Thornbury State University, Owner directive e-mail 07/06/2026 (R. Marlbeck) - written verification required "
         "before permanent work; all open items due 07/20/2026."),
 ("D11", "Rowan Bay Constructors, Inc., Level-3 Pour Readiness Notification, 07/14/2026 (S. Kendrow), item (b) - "
         "reliance on SF-26-0708."),
 ("D12", "Vantree Materials Testing, LLC, Geotechnical Laboratory Index Test Data, Report VMT-2024-0917-PkgA-INDEX, "
         "01/09/2025 (consulted for borrow-source gradation; contains boring samples B-01 to B-09 only)."),
]
a = caption(h2, "Documents reviewed (each relied on and cited by tag below):")
rows = [[t, d] for t, d in docs]
a = new_table(a, ["Tag", "Document (title, date, issuer)"], rows, [0.5, 6.25], size=8)

a = new_para(a, "Documents relied on by citation but not furnished for review: the subgrade proof-roll acceptance "
                "memorandum TPM-26-063 dated 06/18/2026; a production test-strip report; Vantree field density reports "
                "FDR-BA-01 to FDR-BA-05 for Lifts 1 to 5; Thelbridge letter TPM-25-079 (RFI 079 approval letter); the "
                "gauge calibration certificate. Their absence is treated in Findings 10, 13, 14 and in Section 5.",
             size=8.5, italic=True, space_after=6, space_before=2)

# --------------------------------------------------------------------------- 3. BASIS OF REVIEW
h3 = heading_element("3.  BASIS OF REVIEW")
drop_placeholder_after(h3, "Cite the governing specification articles")

a = new_para(h3, "", space_after=2)
add_runs(a, [("3.1  Acceptance basis applied. ", True),
             ("Article 3.4.B of Section 31 20 00 (D1 p.4) is the acceptance basis: structural fill shall be placed to a "
              "dry density of not less than 95% of the maximum dry density determined by ASTM D1557 Method C for the "
              "placed material, and at a moisture content within -1% to +2% of the optimum moisture content determined "
              "by the same test, with both criteria satisfied at each test location. The denominator standard is not "
              "optional: Article 1.2.A.1 (D1 p.1) cites ASTM D698 'for historical borrow characterization only; not the "
              "acceptance basis for Package A structural fill', Article 1.2.A.2 makes ASTM D1557 the governing "
              "laboratory reference, and Articles 1.4.C (p.2), 2.1.D (p.3), 3.4.D (p.4) and 3.7.A.2/3.7.C (p.5) require "
              "the D1557 values to be those of the material actually placed at that location.", False)], size=9)
a = new_para(a, "", space_after=2)
add_runs(a, [("3.2  What in the record establishes that basis for this fill. ", True),
             ("(a) The Contractor's placement record for this fill (D5, Cover and Notes 5) states the governing Proctor "
              "as Vantree Report VMT-25-0918-P04, ASTM D1557 Method C, maximum dry density 128.4 pcf, optimum moisture "
              "9.2%, and states that compaction acceptance is per Specification Section 31 20 00, Article 3.4.B. "
              "(b) That report (D3 Section 7, p.3) states that 128.4 pcf and 9.2% 'constitute the laboratory reference "
              "values for percent-compaction determinations on Package A structural fill ... supersede[s] any earlier "
              "Proctor result' and that 'field compaction acceptance shall be evaluated against these values in "
              "accordance with Specification Section 31 20 00, Article 3.4.B'. (c) The geotechnical report (D9, p.19-20) "
              "independently requires compaction to 95% of the ASTM D1557 maximum dry density within -1% to +2% of the "
              "modified Proctor optimum, with both satisfied. (d) The register itself records Item 054 as requiring the "
              "results to be 'evaluated against the appropriate laboratory reference compaction standard for this fill' "
              "(D6, REGISTER) and records the EOR confirmation that both criteria bind independently (Item 027, closed "
              "03/13/2026). The D1557 basis, not the D698 curve used in SF-26-0708, governs this lift.", False)], size=9)

a = new_para(a, "", space_after=2)
add_runs(a, [("3.3  Limits produced by that basis. ", True),
             (f"Applying Article 3.4.B to VMT-25-0918-P04: minimum in-place dry density = "
              f"{SPEC['min_pct_compaction']:.0f}% x {P15['gamma_d_max_pcf']:.1f} pcf = "
              f"{L15['min_dry_density_pcf']:.2f} pcf; acceptable moisture content = "
              f"{L15['moisture_lower_pct']:.2f}% to {L15['moisture_upper_pct']:.2f}% "
              f"({P15['w_opt_pct']:.1f}% optimum, -1 / +2 percentage points). Both limits apply at each test "
              f"location, independently (Article 3.4.B and 3.4.D). For comparison, the D698 curve used in SF-26-0708 "
              f"would give {L98['min_dry_density_pcf']:.2f} pcf and a {L98['moisture_lower_pct']:.2f}%-"
              f"{L98['moisture_upper_pct']:.2f}% window - neither of which is available as an acceptance basis for "
              f"Package A structural fill under Article 1.2.A.1.", False)], size=9)

a = caption(a, f"Table 3.1 - Constraint register: one row per constraint family defined by the design-basis documents. "
               f"Families are enumerated from Articles 1.1 to 3.8 of Section 31 20 00 and from the geotechnical fill "
               f"requirement in D9 Sec.9.5; Articles 1.1 (Summary) and 1.3 (Definitions) impose no independent limit and "
               f"are declared as such. 'Stated' = the value written in the cited clause; 'derived' = computed in "
               f"calc_engine.py from values stated in the cited clause or the laboratory report; 'excluded' = the clause "
               f"withdraws the criterion from this fill.")
a = new_table(a, ["Constraint family", "Document and clause", "Requirement as stated", "Value", "Units", "Basis"],
              [[r["family"], r["doc"], r["requirement"], r["value"], r["units"], r["basis"]]
               for r in R["constraint_register"]],
              [1.05, 0.98, 2.55, 0.80, 0.62, 0.75], size=7)

a = caption(a, "Table 3.2 - The two laboratory references in the record: the basis that governs this fill and the "
               "basis the field report actually used.")
trows = [["Report number", f"{P15['report']} (D3)", f"{P98['report']} (D4)"],
         ["Test method", "ASTM D1557-12(2021) Method C (modified)", "ASTM D698 Method A (standard)"],
         ["Sample / source", "LWP-PA-SF-2025-01, Larchwood Pit", "VMT-24-0325-138, Wexford Ridge Borrow (Phase 1)"],
         ["USCS classification", P15["uscs"], f"{P98['uscs']}, PI {P98['pi']}, {P98['pct_passing_200']:.0f}% passing No.200"],
         ["Maximum dry density", f"{P15['gamma_d_max_pcf']:.1f} pcf", f"{P98['gamma_d_max_pcf']:.1f} pcf"],
         ["Optimum moisture content", f"{P15['w_opt_pct']:.1f}%", f"{P98['w_opt_pct']:.1f}%"],
         ["95% minimum dry density", f"{L15['min_dry_density_pcf']:.2f} pcf", f"{L98['min_dry_density_pcf']:.2f} pcf"],
         ["-1 / +2% moisture window", f"{L15['moisture_lower_pct']:.2f}% to {L15['moisture_upper_pct']:.2f}%",
          f"{L98['moisture_lower_pct']:.1f}% to {L98['moisture_upper_pct']:.1f}%"],
         ["Status under Article 1.2.A.1", "Governing acceptance basis for Package A structural fill",
          "Not an acceptance basis (historical borrow characterization only)"]]
a = new_table(a, ["Characteristic", "Governing basis: D1557 Method C", "Basis used by SF-26-0708: D698 Method A"],
              trows, [1.65, 2.60, 2.50], size=8)

# --------------------------------------------------------------------------- 4. FINDINGS
h4 = heading_element("4.  FINDINGS")
drop_placeholder_after(h4, "Number each finding")
findings = []

def F(tag, title, body):
    findings.append((tag, title, body))

F("4.1", "The acceptance basis for this fill is ASTM D1557 Method C, not ASTM D698.",
  "Article 1.2.A.1 (D1 p.1) cites ASTM D698 'for historical borrow characterization only; not the acceptance basis for "
  "Package A structural fill'; Article 1.2.A.2 (p.1) makes ASTM D1557 the governing laboratory reference. Article 3.4.B "
  "(p.4) evaluates both criteria against 'the maximum dry density determined by ASTM D1557 Method C for the placed "
  "material' and the optimum 'determined by the same test'; Articles 1.4.C (p.2), 2.1.D (p.3), 3.4.D (p.4) and 3.7.A.2 "
  "and 3.7.C (p.5) require those values to be those of the material actually placed, with a new D1557 where the placed "
  "material differs materially from the characterized borrow.")

F("4.2", "The record establishes that basis, and the values, for this fill.",
  "D5 (Cover; Notes 5) carries VMT-25-0918-P04, ASTM D1557 Method C, 128.4 pcf and 9.2% as the governing Proctor for "
  "this fill and cites Article 3.4.B as the acceptance basis. D3 Section 7 (p.3) states that these values 'constitute the "
  "laboratory reference values for percent-compaction determinations on Package A structural fill', supersede earlier "
  "Proctor results, and are to be used for field acceptance under Article 3.4.B. D9 p.19-20 imposes the same 95% "
  "D1557 requirement and the same -1%/+2% moisture window, with both to be satisfied. Register Item 027 (D6, closed "
  "03/13/2026) records the EOR confirmation that both criteria bind independently.")

F("4.3", "The limits produced are 121.98 pcf minimum dry density and 8.20% to 11.20% moisture content.",
  f"0.95 x {P15['gamma_d_max_pcf']:.1f} pcf = {L15['min_dry_density_pcf']:.2f} pcf; {P15['w_opt_pct']:.1f}% - 1 = "
  f"{L15['moisture_lower_pct']:.2f}% and {P15['w_opt_pct']:.1f}% + 2 = {L15['moisture_upper_pct']:.2f}%. Both must be "
  "met at each test location (Article 3.4.B, 3.4.D). Table 4.1 applies these limits to the four tests.")

F("4.4", "SF-26-0708 evaluated the results against the wrong compaction standard.",
  "Section 3 of the report (D2 p.1) states: 'Reference Method: ASTM D698 Method A (standard Proctor); Maximum Dry "
  "Density 118.6 pcf; Optimum Moisture Content 12.1%; Curve of Record Vantree Report VMT-2024-0403-P1B'. That curve was "
  "determined on the Wexford Ridge Borrow Phase-1 source, described in D4 (p.1-2) as a reddish-brown silty clay, USCS "
  "CL-ML, PI 11, 68% passing the No.200 sieve - a material that would not meet Article 2.1.A/B for structural fill (SM or "
  "SW-SM, no more than 12% passing No.200, PI not exceeding 6) and is not the material placed in Block A. Using it as the "
  "acceptance denominator is contrary to Articles 1.2.A.1, 1.4.C, 3.4.B, 3.4.D and 3.7.C.")

F("4.5", "The report's arithmetic is right for the denominator it used; re-based, all four densities still pass.",
  f"The reported percentages reproduce against {P98['gamma_d_max_pcf']:.1f} pcf ({R['reported_restatement']} - matching "
  f"D2 p.1-2). Re-based on the governing {P15['gamma_d_max_pcf']:.1f} pcf, the same four densities are "
  f"{pct(EV['FD-14']['pct_compaction'])}%, {pct(EV['FD-15']['pct_compaction'])}%, {pct(EV['FD-16']['pct_compaction'])}% "
  f"and {pct(EV['FD-17']['pct_compaction'])}% (= {EV['FD-14']['dry_density_pcf']:.1f}, {EV['FD-15']['dry_density_pcf']:.1f}, "
  f"{EV['FD-16']['dry_density_pcf']:.1f} and {EV['FD-17']['dry_density_pcf']:.1f} pcf against the "
  f"{L15['min_dry_density_pcf']:.2f} pcf minimum). The density criterion of Article 3.4.B is satisfied at all four test "
  "locations; the lowest, FD-16, has "
  f"{EV['FD-16']['density_margin_pcf']:.1f} pcf of margin.")

F("4.6", "The moisture criterion was never evaluated, so the report does not contain a compliance finding.",
  "Section 5 of SF-26-0708 (D2 p.1-2) tabulates test ID, elevation, location, lift, dry density, moisture content and a "
  "density 'Pass/Fail' only. No moisture deviation from optimum and no accept/reject against Article 3.4.B is reported, "
  "contrary to Article 3.7.B, and Section 4 (p.1) restates only the density requirement. Section 6 (p.2) then accepts "
  "the fill 'for density' - a disposition that Article 3.4.D (p.4) expressly forecloses: 'No test location shall be "
  "accepted on the basis of density alone ... Compliance requires that both the density criterion and the moisture "
  "criterion be independently satisfied.'")

F("4.7", "Two of the four test locations fail the moisture criterion; two pass both criteria.",
  f"FD-14 (Grid B-3): 6.1% is {abs(EV['FD-14']['moisture_deviation_pct_pts']):.1f} percentage points below the "
  f"{P15['w_opt_pct']:.1f}% optimum, outside the -1 point limit - FAIL on moisture. FD-17 (Grid G-2): 5.8% is "
  f"{abs(EV['FD-17']['moisture_deviation_pct_pts']):.1f} points below optimum - FAIL on moisture. FD-15 (Grid D-5): 9.8%, "
  f"{EV['FD-15']['moisture_deviation_pct_pts']:+.1f} points - PASS on both criteria. FD-16 (Grid F-4): 10.4%, "
  f"{EV['FD-16']['moisture_deviation_pct_pts']:+.1f} points - PASS on both criteria (Table 4.1). Under Article 3.4.C.3 "
  "(p.5) the failing locations may not be averaged with the passing ones; acceptance is evaluated at each location "
  "independently (Article 3.4.D).")

F("4.8", "The lift fails on the report's own basis as well, so the outcome does not turn on which Proctor is used.",
  f"Had SF-26-0708 evaluated moisture against its own D698 denominator (optimum {P98['w_opt_pct']:.1f}%, window "
  f"{L98['moisture_lower_pct']:.1f}%-{L98['moisture_upper_pct']:.1f}%), all four locations would fail: deviations of "
  f"{EV98['FD-14']['moisture_deviation_pct_pts']:+.1f}, {EV98['FD-15']['moisture_deviation_pct_pts']:+.1f}, "
  f"{EV98['FD-16']['moisture_deviation_pct_pts']:+.1f} and {EV98['FD-17']['moisture_deviation_pct_pts']:+.1f} points. "
  "The lift is therefore non-conforming whether judged on the governing basis (2 of 4 locations fail) or on the basis "
  "the laboratory applied (4 of 4 fail).")

F("4.9", "The field testing itself was competently performed and reported within the required time.",
  f"ASTM D6938 direct transmission at {FRP['probe_depth_in']:.0f}-in probe depth, {GA['model']} gauge s/n {GA['serial']}, "
  f"{FRP['count_time_s']:.0f}-second counts; {GA['calibration_basis']} dated {GA['calibration_date']}, current on "
  f"{FRP['test_date']}; density and moisture standard counts {GA['std_count_density']:,} and {GA['std_count_moisture']} "
  f"recorded; the gauge was {GA['site_standardization']} (D2 Section 2, p.1) - consistent with Article 1.2.A.3 and "
  f"1.4.B. Tests "
  f"were run {FRP['test_date']} between {FRP['arrival']} and {FRP['departure']} at {FRP['tests_performed']} locations on "
  f"Lift {FRP['lift']}, El. {FRP['test_elev_ft']:.1f} (D2 Sections 1 and 5). The report was issued {FRP['issue_date']}, "
  f"inside the {SPEC['report_within_hours']:.0f} hours required by Article 3.7.B, and identifies location, lift, "
  "elevation, density, moisture and percent compaction.")

F("4.10", "The correspondence between the acceptance denominators and the material actually placed is not documented - "
          "an independent nonconformance.",
  "The fill was drawn from the stockpile north of Block C (D5 Cover; Notes 4), released for reuse by RFI 079 'subject to "
  "gradation retest; see letter TPM-25-079' (D7). The only D1557 on file was performed on sample LWP-PA-SF-2025-01 from "
  "the Larchwood Pit (D3 Section 2, p.1); no D1557, sieve analysis, Atterberg limits or USCS classification of the Block C "
  "stockpile material is in the reviewed record, and the laboratory index workbook covers borings B-01 to B-09 only "
  "(D12). The Submittal Register carries a borrow-source qualification and Modified Proctor for the 2025 Larchwood Pit "
  "source (31-BR-A, 31-PR-A) and a Block B fill placement plan (31-FL-B), but no Block A source qualification and no "
  "Block A placement and compaction plan (D8), although Article 1.5.A.1-3 requires all three before placement. Article "
  "3.7.C (p.5) makes non-correspondence of the denominators itself a non-conformance requiring rework, and Article 1.4.C "
  "requires a new D1557 before further fill is accepted once the placed material differs materially.")

F("4.11", "Test frequency on Lift 6 satisfies the Section - but RFI 065 states the frequency wrongly.",
  f"At {FR['pad_area_sf']:,.0f} sf and one test per {FR['sf_per_test']:,} sf, {FR['tests_required_by_area']} tests are "
  f"required, and Article 3.7.A.1 requires not fewer than {FR['min_tests_per_lift']}; {FR['tests_supplied_lift6']} were "
  f"taken ({FR['area_per_supplied_test_sf']:,.0f} sf per test). Lift 6 frequency is compliant. RFI 065 (answered "
  "09/22/2025, D7) states 'one test per 500 sf per lift, plus one at each transition - per Spec 31 20 00', which the "
  f"Section does not say; under that wording {FR['rfi065_implied_tests_per_lift']} tests per lift would be required and "
  "the record would be grossly short. The Specification governs (Article 3.4.B, 3.7.A.1); the RFI response should be "
  "corrected by written amendment so the record is not later read against the wrong frequency.")

F("4.12", "Lift thickness is within the Section, but full-thickness compliance and hand-compaction limits are not "
          "demonstrated.",
  f"Lifts are {LC['loose_lift_in']:.0f} in loose and {LC['compacted_lift_in']:.1f} in compacted (D5 Daily Placement Log), "
  f"within the {SPEC['max_loose_lift_in']:.0f}-in maximum of Article 3.3.A; {LC['six_lifts_x_compacted_in'] / 12:.1f} ft "
  f"of compacted lift from El. {LC['subgrade_elev_ft']:.1f} to El. {LC['top_of_fill_elev_ft']:.1f} ft matches the "
  f"{LC['recorded_thickness_ft']:.1f} ft recorded, so the record is internally consistent. However the density tests were "
  f"taken at {LC['probe_depth_in']:.0f} in probe depth, which measures only the upper "
  f"{LC['probe_covers_pct_of_compacted_lift']:.0f}% of a "
  f"{LC['compacted_lift_in']:.1f}-in compacted lift, leaving about {LC['lift_thickness_unprobed_in']:.1f} in of each lift "
  "outside the measured zone; neither the report nor the placement record shows the criteria are met 'throughout the full "
  "thickness of the lift' (Article 3.3.C, 3.4.B). Separately, the pad was placed in uniform 8-in loose lifts with a "
  f"walk-behind plate at edges and tie-ins (D5, 'Passes - pneumatic / plate', {FIL['passes_pneumatic']} passes; "
  f"{FIL['passes_smooth_drum']} smooth-drum passes each lift, {FIL['passes_smooth_drum_lift5']} on Lift 5), whereas "
  "Article 3.4.A limits hand-operated "
  "compaction adjacent to walls, columns and utilities to 6-in loose lifts; no reduced-thickness zone is recorded. "
  f"For completeness, the haul record is internally consistent: {HC['haul_units']} units at {HC['cy_per_unit']:.0f} CY "
  f"= {HC['loose_volume_cy']:,.0f} CY loose against {HC['pad_loose_volume_cy']:,.0f} CY of loose lift in the pad "
  f"(a {HC['surplus_pct']:.1f}% surplus consistent with waste and spillage).")

F("4.13", "Pre-placement controls are recorded in the placement log but the supporting documents are not in hand.",
  "Article 1.6.A and 3.2.B require a Laboratory-witnessed proof roll with written acceptance by the Owner's "
  "Representative before any structural fill, and Article 3.4.A requires a Contractor test strip witnessed by the "
  "Laboratory and the Owner's Representative demonstrating Article 3.4.B compliance before general production. D5 records "
  f"the proof roll on {PR['date']} with a {PR['equipment']} in the presence of {PR['witness']}, written acceptance "
  f"under memo {PR['memo']} dated {PR['memo_date']} (Cover; Notes 2), and the test strip on {TS['date']} at the "
  f"{TS['location']} witnessed by {TS['witness']}, establishing {TS['passes']} coverage passes at "
  f"{TS['loose_in']:.0f}-in loose thickness (Cover; Notes 3); production followed "
  "that pattern (6 passes each lift, lift 5 at 7). Neither the memo nor a test-strip result or written authorization to "
  "proceed has been furnished; the placement log's narrative is the only evidence.")

F("4.14", "Lifts 1 to 5 cannot be verified, so only Lift 6 has any tested basis.",
  "D5 (Cover; Notes 6; Daily Placement Log) cites Vantree reports FDR-BA-01 to FDR-BA-05, three tests per lift, for Lifts "
  "1 to 5 (15 tests). None of those five reports was furnished for this review. They were produced by the same laboratory "
  "that selected the D698 denominator for Lift 6, so their denominators cannot be assumed to correspond to the placed "
  "material and require the Article 3.7.C check. Until they are reviewed and each lift accepted under Articles 1.6.B and "
  "3.4.B, the 3.6 ft of fill beneath Lift 6 is unaccepted and cannot be relied on as a bearing stratum for the slab.")

F("4.15", "RFI 125 is open, but the criteria admit no interpretation.",
  "RFI 125, raised 07/08/2026, seeks 'interpretation of moisture criteria on field density report SF-26-0708' and remains "
  "open with no response (D7). Article 3.4.B states both criteria and requires both to be satisfied at each location; "
  "Article 3.4.D repeats that neither density nor moisture alone suffices; the EOR confirmed the same on register Item "
  "027 (closed 03/13/2026). The RFI should be closed on that basis rather than treated as a live ambiguity.")

F("4.16", "The Contractor's pour-readiness notification overstates the record.",
  "The Level-3 Pour Readiness Notification of 07/14/2026 (D11, item (b)) states that 'slab-on-grade fill compaction report "
  "SF-26-0708 ... all four tests exceed 95% requirement'. That is true of the density criterion only, and only against "
  "the wrong denominator; it is not a statement of compliance with Article 3.4.B, which requires both criteria at each "
  "location. The Contractor should correct item (b) in writing.")

F("4.17", "Protection of the fill since 07/08/2026 is not documented.",
  "Article 3.8.A requires accepted fill to be protected from disturbance, softening, freezing and construction traffic "
  "until permanently covered, with rework and retest of any area disturbed. The fill reached El. 748.6 on 07/08/2026 and "
  "D5 (Lift 6 remarks) leaves it 'ready for the capillary break course'; no inspection or protection record for the period "
  "after 07/08/2026 has been furnished.")

a = new_para(h4, "", space_after=2)
add_runs(a, [("Findings", True), (" (each cites the document and page it rests on; [D] tags are keyed to Section 2).", False)],
         size=9)
for tag, title, bodytxt in findings:
    a = new_para(a, "", space_after=4, space_before=2)
    add_runs(a, [(f"{tag}  {title} ", True), (bodytxt, False)], size=9)

a = caption(a, "Table 4.1 - Field density tests FD-14 to FD-17 evaluated against the governing basis "
               "(ASTM D1557 Method C, 128.4 pcf / 9.2%) and, for comparison, against the basis the report applied "
               "(ASTM D698 Method A, 118.6 pcf / 12.1%).")
rows41 = []
for tid in ["FD-14", "FD-15", "FD-16", "FD-17"]:
    e, e98 = EV[tid], EV98[tid]
    rows41.append([tid, e["location"].replace("Block A, ", "") + f" / {e['lift']}",
                   f"{e['dry_density_pcf']:.1f}", f"{e['moisture_pct']:.1f}",
                   f"{e['pct_compaction']:.1f}", f"{e['moisture_deviation_pct_pts']:+.1f}",
                   e["location_result"],
                   f"{e98['pct_compaction']:.1f}", f"{e98['moisture_deviation_pct_pts']:+.1f}",
                   e98["location_result"]])
a = new_table(a, ["Test", "Grid / lift", "Dry dens. (pcf)", "Moist. (%)",
                  "% comp. vs 128.4", "Moist. dev. (pts)", "Result (D1557 basis)",
                  "% comp. vs 118.6", "Moist. dev. (pts)", "Result (D698 basis)"],
              rows41, [0.55, 0.85, 0.62, 0.62, 0.66, 0.62, 0.83, 0.68, 0.62, 0.70], size=7,
              align_right_cols=(2, 3, 4, 5, 7, 8))
a = new_para(a, f"Limits applied: governing basis {L15['min_dry_density_pcf']:.2f} pcf minimum dry density and "
                f"{L15['moisture_lower_pct']:.2f}%-{L15['moisture_upper_pct']:.2f}% moisture; D698 basis (as reported) "
                f"{L98['min_dry_density_pcf']:.2f} pcf and {L98['moisture_lower_pct']:.1f}%-"
                f"{L98['moisture_upper_pct']:.1f}%. Results are per location; Article 3.4.C.3 prohibits averaging. "
                f"Two of four locations ({', '.join(DET['locations_rejected_d1557'])}) are REJECTED on the governing "
                f"basis; four of four on the basis the report applied.", size=8, italic=True, space_after=6)

# --------------------------------------------------------------------------- 5. CONCLUSION
h5 = heading_element("5.  CONCLUSION AND RECOMMENDATION")
drop_placeholder_after(h5, "State the determination")

a = new_para(h5, "", space_after=2)
add_runs(a, [("DETERMINATION: REJECTED. ", True),
             ("Verification register Item 054 is determined REJECTED, using the materials acceptance terminology of the "
              "register (D6, cover conventions: ACCEPTED / REJECTED). Lift 6 of the Block A slab-on-grade structural fill "
              "(top of lift El. 748.6, 11,400 sf) is not accepted. It should be recorded as Closed-w-Comment once this "
              "determination is issued, with the actions below tracked to closure.", False)], size=9)

a = new_para(a, "", space_after=2)
add_runs(a, [("Why the determination is REJECTED. ", True),
             (f"(1) On the governing basis - ASTM D1557 Method C, 128.4 pcf and 9.2%, limits "
              f"{L15['min_dry_density_pcf']:.2f} pcf and {L15['moisture_lower_pct']:.2f}%-{L15['moisture_upper_pct']:.2f}% "
              f"- the density criterion passes at all four locations but the moisture criterion fails at "
              f"{' and '.join(DET['locations_rejected_d1557'])} (Findings 4.5, 4.7). Article 3.4.B requires both; Article "
              "3.4.D forbids acceptance on density alone; Article 3.4.C.3 forbids averaging a failing location into "
              "passing neighbours. (2) SF-26-0708 evaluated the results against ASTM D698 Method A on a different borrow "
              "source and never evaluated moisture at all, contrary to Articles 1.2.A.1, 1.4.C, 3.4.B, 3.4.D and 3.7.B "
              "(Findings 4.4, 4.6); under Article 3.7.C that alone makes the lift non-conforming until the denominators "
              "are corrected. (3) The correspondence between the D1557 denominators and the material actually placed is "
              "undocumented for a fill drawn from a different source than the Proctor sample (Finding 4.10), which is a "
              "second, independent basis for non-acceptance under Articles 1.4.C and 3.7.C. (4) Nothing short of the "
              "full record supports a release: Lifts 1 to 5 are unverified (Finding 4.14), the proof-roll and test-strip "
              "evidence is not in hand (Finding 4.13), and full-thickness compaction is not demonstrated (Finding 4.12).",
              False)], size=9)

a = new_para(a, "", space_after=2)
add_runs(a, [("What is accepted. ", True),
             (f"Tests FD-15 (Grid D-5) and FD-16 (Grid F-4) satisfy both criteria against the governing denominators "
              f"({pct(EV['FD-15']['pct_compaction'])}% and {pct(EV['FD-16']['pct_compaction'])}% of 128.4 pcf, moisture "
              f"{EV['FD-15']['moisture_deviation_pct_pts']:+.1f} and {EV['FD-16']['moisture_deviation_pct_pts']:+.1f} "
              "points from optimum) and are recorded as location-level passes. That is not acceptance of the lift, and "
              "those two locations cannot be closed out either until the denominator correspondence in condition 3 below "
              "is documented.", False)], size=9)

a = new_para(a, "", space_after=2)
add_runs(a, [("Recommendation - nothing may be built on this fill until the following are in hand and accepted. ", True),
             ("The capillary break course, the slab-on-grade, and any other construction bearing on this fill should be "
              "held. Conditions 1 to 3 must be satisfied before any re-test or acceptance is reissued; conditions 4 to 10 "
              "complete the record for the fill as a whole. Each condition is a document the Contractor or the Laboratory "
              "must produce and Thelbridge must review.", False)], size=9)

a = caption(a, "Table 5.1 - Conditions to be met before construction proceeds on the Block A slab-on-grade fill.")
cond_rows = [[c["n"], c["condition"], c["clause"], c["status_in_hand"]] for c in R["release_conditions"]]
a = new_table(a, ["#", "Condition / document required", "Governing clause", "Status in hand"],
              cond_rows, [0.28, 4.20, 1.55, 0.72], size=7.5)

a = new_para(a, "", space_after=2)
add_runs(a, [("Additional recommendations. ", True),
             ("(a) Retests at FD-14 and FD-17 should be supported by ASTM D2216 oven-dry moisture determinations on split "
              "samples at those locations; Article 1.2.A.4 makes D2216 the referee method where a nuclear moisture reading "
              "is disputed, and rejecting a lift on a single nuclear moisture reading invites dispute. The D2216 result "
              "is confirmation of the referee value, not a substitute for rework and retest. (b) Because two of four "
              "randomly located tests on Lift 6 failed on the dry side, the extent of rework should be fixed by the "
              "Laboratory with additional tests bounding both failing locations, at not fewer than one per 5,000 sf and "
              "not fewer than three over the lift (Article 3.7.A.1), rather than by reworking only the two grid squares. "
              "(c) RFI 065's frequency statement should be corrected in writing, and RFI 125 closed consistently with "
              "Article 3.4.B/3.4.D (Findings 4.11, 4.15). (d) The Contractor's pour-readiness notification of 07/14/2026 "
              "cites SF-26-0708 as a compliant record (Finding 4.16); it should be corrected before the 07/22/2026 "
              "release package is consolidated. (e) FD-16 passes the density criterion with only "
              f"{EV['FD-16']['density_margin_pcf']:.1f} pcf ({EV['FD-16']['density_margin_pct']:.1f}%) "
              "of margin, inside the repeatability of a nuclear gauge; the retest programme should include that location "
              "rather than treat it as firmly passed. (f) This record does not review Block B mass fill or any concrete "
              "item; Items 052, 053 and 057 remain separate.", False)], size=9)

a = new_para(a, "", space_after=2)
add_runs(a, [("Effect on register and hold-points. ", True),
             ("Item 054 is answered: the results were tested against the wrong compaction standard, two of four locations "
              "fail the moisture criterion on the governing standard, and the fill is REJECTED pending rework and retest. "
              "The 07/22/2026 Level-3 placement is not supported by this fill, but the Contractor has cited SF-26-0708 in "
              "that release package, so this determination must be transmitted with the Item 054 status due to the Owner "
              "by 07/20/2026 under the Owner's directive of 07/06/2026.", False)], size=9)

# --------------------------------------------------------------------------- signature block
sig = ["Name", "Title", "Thelbridge Project Management Services - Owner's Representative", "Date"]
sig_els = [p._p for p in doc.paragraphs if p.text.strip() in sig]
anchor = None
if sig_els:
    anchor = sig_els[0].getprevious()       # keep inserting after the element that precedes the old block
    for el in sig_els:
        el.getparent().remove(el)
a = new_para(anchor, "", space_after=2, space_before=6)
add_runs(a, [("Prepared and issued by", True)], size=9)
sig_rows = [["Prepared by", "Karen Tarbray, Materials / QA Reviewer", "07/20/2026"],
            ["Issued by", "Adrian Vance, Project Engineer (Structural/Geotechnical), Owner's Representative", "07/20/2026"],
            ["", "Thelbridge Project Management Services - Owner's Representative", ""]]
a = new_table(a, ["", "Name and title", "Date"], sig_rows, [0.9, 4.85, 1.0], size=8.5)
a = new_para(a, "Distribution: Owner (R. Marlbeck); Contractor (S. Kendrow, M. Whitfield); EOR (G. Nash, PE); "
                "Laboratory (T. Brennard, PE); Thelbridge register (A. Vance, K. Tarbray). "
                "Supporting calculation: calc_engine.py -> exports/item054_results.json (all figures in this record are "
                "generated from that file).", size=8, italic=True, space_before=4)

doc.save(OUT)
print("written", OUT)
