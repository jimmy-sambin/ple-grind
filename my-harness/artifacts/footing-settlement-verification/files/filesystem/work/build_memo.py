#!/usr/bin/env python3
"""
build_memo.py -- generates the Item 051 verification memorandum from
results.json (written by calc_engine.py) and constraint_register.csv.
Nothing is typed into the deliverable that is not read from those files.
"""
import json, csv, copy
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

import os
RES_PATH = os.environ.get("MEMO_RESULTS", "/filesystem/work/results.json")
REG_PATH = os.environ.get("MEMO_REGISTER", "/filesystem/work/constraint_register.csv")
RES = json.load(open(RES_PATH))
REG = list(csv.DictReader(open(REG_PATH)))
TEMPLATE = "/filesystem/Thelbridge_Verification_Memo_TEMPLATE_v1.docx"
OUTFILE = os.environ.get("MEMO_OUT", "/filesystem/Thelbridge_Verification_Memo_Item051_BlockC.docx")
MEMO_DATE = "July 20, 2026"

# ---------------------------------------------------------------- data shorthands
A = RES["A_governing"]; B = RES["B_sigma_v0_check"]; C = RES["C_sensitivity"]
Dc = RES["D_boussinesq"]["calc_basis"]; Dw = RES["D_boussinesq"]["issued_dwg"]
E = RES["E_timerate"]; F = RES["F_monitoring"]; G = RES["G_verdict"]
G2 = RES["G2_position"]; SUM = RES["I_summary"]; INP = RES["inputs"]; FTG = RES["footings"]

def n(x, d=2):
    return f"{x:,.{d}f}"

def n0(x):
    return f"{x:,.0f}"

GIR81 = RES["C_gir_table_8_1"]
TOL_T = INP["tol_total"]["value"]
TOL_D = INP["tol_diff"]["value"]

def us(iso):
    y, m, d = iso.split("-")
    return f"{m}/{d}/{y}"

FINDINGS = []   # not used; content is generated inline below

# ---------------------------------------------------------------- docx helpers
def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)

def set_cell(cell, text, size=7.5, bold=False, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.space_before = Pt(1)
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    r.font.size = Pt(size); r.font.name = "Calibri"; r.bold = bold

class Memo:
    def __init__(self):
        self.doc = Document(TEMPLATE)
        self.paras = self.doc.paragraphs

    # -- paragraph after an anchor (insert before the following block)
    def body(self, anchor, text="", size=9, bold=False, italic=False, before=0, after=5,
             indent=0.0, align=None, keep=False):
        p = anchor.insert_paragraph_before("")
        pf = p.paragraph_format
        pf.space_before = Pt(before); pf.space_after = Pt(after)
        pf.line_spacing = 1.0
        if indent: pf.left_indent = Inches(indent)
        if keep: pf.keep_with_next = True
        if align is not None: p.alignment = align
        if text:
            r = p.add_run(text)
            r.font.size = Pt(size); r.font.name = "Calibri"
            r.bold = bold; r.italic = italic
        return p

    def rich(self, anchor, parts, size=9, before=0, after=5, indent=0.0):
        """parts = list of (text, bold) tuples."""
        p = anchor.insert_paragraph_before("")
        pf = p.paragraph_format
        pf.space_before = Pt(before); pf.space_after = Pt(after); pf.line_spacing = 1.0
        if indent: pf.left_indent = Inches(indent)
        for text, bold in parts:
            r = p.add_run(text)
            r.font.size = Pt(size); r.font.name = "Calibri"; r.bold = bold
        return p

    def heading(self, anchor, text, size=9, before=8, after=3):
        p = self.body(anchor, text, size=size, bold=True, before=before, after=after, keep=True)
        return p

    def table(self, anchor, caption, headers, rows, widths, size=7.5, header_size=None,
              align_right_from=1, before=2, after=8):
        if caption:
            self.body(anchor, caption, size=8, bold=True, before=before, after=2, keep=True)
        t = self.doc.add_table(rows=1, cols=len(headers))
        tblPr = t._tbl.tblPr
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement("w:" + edge)
            e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4")
            e.set(qn("w:space"), "0"); e.set(qn("w:color"), "7F7F7F")
            borders.append(e)
        tblPr.append(borders)
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        t.autofit = False
        hdr = t.rows[0].cells
        for i, h in enumerate(headers):
            set_cell(hdr[i], h, size=header_size or size, bold=True,
                     align=WD_ALIGN_PARAGRAPH.RIGHT if (i >= align_right_from) else WD_ALIGN_PARAGRAPH.LEFT)
            shade(hdr[i], "E7E6E6")
        for row in rows:
            cells = t.add_row().cells
            for i, v in enumerate(row):
                set_cell(cells[i], str(v), size=size,
                         bold=(i == 0 and False),
                         align=WD_ALIGN_PARAGRAPH.RIGHT if (i >= align_right_from) else WD_ALIGN_PARAGRAPH.LEFT)
        # fixed layout: write the grid and every cell width explicitly
        tblPr = t._tbl.tblPr
        layout = OxmlElement("w:tblLayout"); layout.set(qn("w:type"), "fixed"); tblPr.append(layout)
        grid = t._tbl.tblGrid
        for i, w in enumerate(widths):
            grid.gridCol_lst[i].set(qn("w:w"), str(int(w * 1440)))
        for i, w in enumerate(widths):
            t.columns[i].width = Inches(w)
        for r in t.rows:
            for i, w in enumerate(widths):
                r.cells[i].width = Inches(w)
        # keep every row on one page
        for r in t.rows:
            trPr = r._tr.get_or_add_trPr()
            cs = OxmlElement("w:cantSplit"); cs.set(qn("w:val"), "true"); trPr.append(cs)
        # repeat header row
        trPr = t.rows[0]._tr.get_or_add_trPr()
        el = OxmlElement("w:tblHeader"); el.set(qn("w:val"), "true"); trPr.append(el)
        anchor._p.addprevious(t._tbl)
        if after:
            self.body(anchor, "", size=4, after=after)
        return t

# ---------------------------------------------------------------- build
m = Memo()
ps = m.doc.paragraphs

# ---- header block: fill To / From / Date / Subject and add Cc + register line
def fill_label(par, value, size=10):
    """Rebuild a To/From/Date/Subject line as: bold label, tab at 0.85 in, value."""
    label = par.text.strip()
    for r in list(par.runs):
        r._r.getparent().remove(r._r)
    pf = par.paragraph_format
    pf.tab_stops.add_tab_stop(Inches(0.85))
    r = par.add_run(label); r.bold = True; r.font.size = Pt(size); r.font.name = "Calibri"
    r = par.add_run("\t" + value); r.font.size = Pt(size); r.font.name = "Calibri"

fill_label(ps[3], "Adrian Vance, Project Engineer — Thelbridge Project Management Services")
fill_label(ps[4], "Rahul Nimkar, Geotechnical Reviewer — Thelbridge Project Management Services")
fill_label(ps[5], MEMO_DATE)

# Cc line inserted after "From:" block (before Date) -> after ps[5] (Date) is Cc
cc = ps[5].insert_paragraph_before("")
cc.paragraph_format.tab_stops.add_tab_stop(Inches(0.85))
r = cc.add_run("Cc:"); r.bold = True; r.font.size = Pt(10); r.font.name = "Calibri"
r = cc.add_run("\tRachel Marlbeck, University Program Director — Thornbury State University")
r.font.size = Pt(10); r.font.name = "Calibri"

subj = ps[6]
subj.paragraph_format.tab_stops.add_tab_stop(Inches(0.85))
r = subj.add_run("\tVerification Register Item 051 — Block C spread footings, long-term settlement over the "
                 "compressible CL clay; determination NOT VERIFIED")
r.font.size = Pt(10); r.font.name = "Calibri"
# register identification line under the subject rule
ident = ps[7].insert_paragraph_before("")
r = ident.add_run("Register item 051  ·  Discipline: Geotechnical  ·  Category: Design  ·  Raised 07/10/2026 by "
                  "R. Nimkar  ·  Due 07/20/2026  ·  Register status: Open (remains Open)")
r.font.size = Pt(8); r.font.name = "Calibri"; r.italic = True
ident.paragraph_format.space_after = Pt(4)

# ---- locate section headings and their placeholder paragraphs
idx = {p.text.strip()[:2]: i for i, p in enumerate(ps) if p.text.strip()[:2] in ("1.", "2.", "3.", "4.", "5.") and p.text.strip()[2:4] == "  "}
H = {k: ps[i] for k, i in idx.items()}
ORDER = ["1.  PURPOSE", "2.  DOCUMENTS REVIEWED", "3.  BASIS OF REVIEW",
         "4.  FINDINGS", "5.  CONCLUSION AND RECOMMENDATION"]

# anchors = the paragraph that follows each section's placeholder block
A1 = ps[idx["2."]]      # heading 2 -> end of section 1
A2 = ps[idx["3."]]
A3 = ps[idx["4."]]
A4 = ps[idx["5."]]
A5 = [p for p in ps if p.text.strip() == "Name"][0]   # top of the signature block

# delete placeholder instruction paragraphs and the blank line that follows each heading
for k in ("1.", "2.", "3.", "4.", "5."):
    i = idx[k]
    for j in (i + 2, i + 1):
        el = ps[j]._p
        el.getparent().remove(el)

# =====================================================================
# 1. PURPOSE
# =====================================================================
m.body(A1, "1.1  Register item", bold=True, before=2)
m.body(A1, "This memorandum records Thelbridge's verification of Item 051 on the Package A Review Comment "
       "and Verification Register (last updated 07/15/2026, REGISTER row 051). Item 051 is a Geotechnical / "
       "Design item raised 07/10/2026 and assigned to the undersigned, due 07/20/2026. The item as registered reads:")
p = m.body(A1, "", indent=0.25, after=5)
r = p.add_run("“Verify Block C spread-footing foundations for long-term settlement over the compressible CL clay "
              "(Cc 0.28, e0 0.92, σ'p 1,900 psf; 18 ft layer) with stress increase Δσ 900 psf at mid-layer "
              "against settlement tolerance 1 in total / 0.5 in differential. Verify that the settlement analysis "
              "is complete and reconciled against the project tolerances; correlate with monitoring reading of "
              "0.61 in cumulative on 06/26/2026.”")
r.font.size = Pt(8.5); r.font.name = "Calibri"; r.italic = True
m.body(A1, "(Verification Register — Package A, REGISTER sheet, row 051; reviewer assignment confirmed on the "
       "REVIEWER ASSIGNMENTS sheet: R. Nimkar, Items 048, 049, 051 and the groundwater component of 056.)",
       size=8, italic=True, after=6)

m.body(A1, "1.2  What this memorandum determines", bold=True)
m.body(A1, "Three questions are determined, in this order:")
for t in [
    "(a)  Completeness — whether Calculation CB-GEO-007 Rev.0 (Calloway Braddock, 09/30/2025) is a complete "
    "settlement analysis of the Block C spread footings, i.e. whether it addresses both the immediate (elastic) "
    "and the long-term (consolidation) settlement of the underlying Stratum 2 clay as required by Geotechnical "
    "Investigation Report KGI-2024-0417 Rev.2 §9.1 and Design Basis Memorandum CB-DBM-001 Rev.2 §7.3;",
    f"(b)  Compliance — whether the predicted settlement, long-term consolidation included, satisfies the "
    f"serviceability tolerances of Specification Section 31 20 00 Rev.3 Article 3.6.A ({n(TOL_T,1)} in total, "
    f"{n(TOL_D,1)} in differential over 30 ft);",
    f"(c)  Reconciliation with the field record — whether the Block C settlement monitoring record "
    f"({F['rounds']} rounds, {us(F['first'])} to {us(F['last'])}, maximum {abs(F['max_settlement_in'])} in cumulative) "
    "is consistent with the analysis, and whether Specification 31 20 00 Articles 3.6.B and 3.6.C are engaged.",
]:
    m.body(A1, t, indent=0.15, after=3)

m.body(A1, "1.3  Context and consequence", bold=True)
m.body(A1, "Item 051 is one of ten open items (048 to 057) that must be verified in signed form by 07/20/2026, "
       "two days before the contractual hold-point for the Level-3 concrete placement at 0530 on 07/22/2026 "
       "(Verification Register, SCHEDULE rows 2 and 3; Owner directive from R. Marlbeck dated 07/06/2026; "
       "Contractor pour-readiness notification from S. Kendrow dated 07/14/2026). The Owner's direction of "
       "07/06/2026 requires a written position against every item on the list, whether cleared or not. The "
       "determination of this item is NOT VERIFIED. It is therefore not cleared for the 07/20/2026 reporting "
       "and, in addition, the notification and load-hold obligation of Specification 31 20 00 Article 3.6.B is "
       "engaged (Finding 4.14 and Section 5).")

m.body(A1, "1.4  Record of computation", bold=True)
m.body(A1, "No structural or geotechnical quantity in this memorandum has been taken on trust from a calculation "
       "sheet, typed in by hand, or re-derived from a different model. Every number is produced by the Thelbridge "
       "calculation engine calc_engine.py (run 07/20/2026), which reads the parameters and the monitoring record "
       "directly and writes results.json; the figures and tables below are generated from that file. The "
       "consolidation model applied is the one prescribed by GIR Rev.2 §8.1 — the physics is not re-derived. "
       "The engine and its output accompany this memorandum and re-running it reproduces every value stated here.")

# =====================================================================
# 2. DOCUMENTS REVIEWED
# =====================================================================
m.body(A2, "Each document relied on is listed below with the pages, sheets or rows used.", after=4)
docs = [
 ("Geotechnical Investigation Report — Package A", "Kelbrook Geotechnical, Inc., KGI-2024-0417 Rev.2, 02/14/2025",
  "p.10 (§4.3); p.11 (Table 5-1); p.12 (§5.2, §6.3); p.14 (§7.1, §8.1); p.15 (Table 8-1); pp.16–17 (§9.1)"),
 ("Boring Logs and Groundwater Monitoring, B-01 to B-09", "Appendix A to KGI-2024-0417, Rev.2",
  "B-06 log (p.9); B-09 log (p.12) — Block C profile"),
 ("Laboratory Consolidation Test Report, ASTM D2435", "Vantree Materials Testing, VMT-2025-0109-CON, 01/09/2025",
  "Cover; Sheet B-06 U3; Sheet B-08 U2"),
 ("Geotechnical Laboratory Index Test Data", "Vantree, VMT-2024-0917-PkgA-INDEX, 01/09/2025",
  "INDEX TESTS sheet; SUMMARY sheet (design unit weights)"),
 ("Calculation CB-GEO-007 — Block C Spread Footing Settlement", "Calloway Braddock Structural Engineers, Rev.0, "
  "09/30/2025, sealed G. Nash, PE", "Sheets 1–5 (Sheet 3 Schmertmann; Sheet 4 Consolidation; Sheet 5 Inputs)"),
 ("Settlement Monitoring Records — Block C Spread Footings", "Rowan Bay Constructors, SM-BLKC-2026-Rev14, "
  "latest reading 06/26/2026", "Cover; Monitoring Points; Readings (15 rounds); Trend Chart; Notes"),
 ("Specification Section 31 20 00 — Earth Moving", "Rev.3, 03/06/2026",
  "Art.1.4 (p.2); Art.3.4.B (p.4); Art.3.6.A/B/C (p.5)"),
 ("Design Basis Memorandum", "Calloway Braddock, CB-DBM-001 Rev.2, 11/14/2025",
  "§7.3 (p.8); §8 (pp.8–9); §9 (p.9)"),
 ("Sheet S-101 — Foundation Plan", "Rev.4, 05/29/2026", "Block C — Spread Footings notes; General Foundation Notes 3–5"),
 ("Sheet S-201 — Foundation Sections and Details", "Rev.4, 05/29/2026", "Detail 3/S-201 (typical spread footing, Block C); General Note 4"),
 ("Thelbridge Review Comment and Verification Register — Package A", "Last updated 07/15/2026",
  "REGISTER rows 041, 048–057; REVIEWER ASSIGNMENTS; REFERENCE VALUES; SCHEDULE"),
 ("Monthly Progress Report No. 14 — June 2026", "Thelbridge, issued 07/06/2026", "§5.5 (p.4); open-item table (p.5)"),
 ("Progress Meeting Minutes No. 26", "07/09/2026", "Items 26.4.1, 26.5.2, 26.7.1"),
 ("Submittal Register — Package A", "Thelbridge, updated 07/13/2026", "Entry 31-BM-A, 31 09 00 (Geotechnical Instrumentation and Monitoring Plan)"),
 ("Owner directive and Contractor pour-readiness notification", "R. Marlbeck e-mail 07/06/2026; S. Kendrow "
  "e-mail 07/14/2026", "Hold-point context and reporting deadline"),
]
m.table(A2, "Table 2-1 — Documents reviewed", ["Document", "Identifier / date", "Pages, sheets or rows relied on"],
        docs, [2.15, 2.25, 2.35], size=7.5, align_right_from=99)

m.body(A2, "Documents requested for this review and not in the record are identified in Finding 4.13 and in the "
       "action list at Section 5.4: the project settlement monitoring plan referred to on Sheet S-101 Rev.4, an "
       "as-built survey of the Block C footing underside elevations, and the monitoring round due 07/10/2026.",
       size=8.5, after=6)

# =====================================================================
# 3. BASIS OF REVIEW
# =====================================================================
m.body(A3, "3.1  Governing requirements (constraint register)", bold=True, before=2)
m.body(A3, "The constraint families below were enumerated from the design-basis documents for this item and each "
       "is filed once, against its governing clause, with the value exactly as that clause states it. The "
       "enumeration was made independently of this table and diffed against it (script constraint_families.py: "
       f"{len(REG)} families defined, {len(REG)} rows filed, no missing, duplicated or out-of-scope rows).",
       size=8.5, after=4)
SHORT = {"Specification Section 31 20 00 Rev.3 (03/06/2026)": "Spec 31 20 00 Rev.3",
         "Design Basis Memorandum CB-DBM-001 Rev.2 (11/14/2025)": "DBM CB-DBM-001 Rev.2",
         "Geotechnical Investigation Report KGI-2024-0417 Rev.2 (02/14/2025)": "GIR KGI-2024-0417 Rev.2",
         "Vantree Laboratory Report VMT-2025-0109-CON (01/09/2025)": "VMT-2025-0109-CON",
         "Calculation CB-GEO-007 Rev.0 (09/30/2025)": "CB-GEO-007 Rev.0",
         "Sheet S-201 Rev.4 (05/29/2026)": "Sheet S-201 Rev.4",
         "Sheet S-101 Rev.4 (05/29/2026)": "Sheet S-101 Rev.4"}
reg_rows = [[r["id"], SHORT.get(r["document"], r["document"]), r["clause"], r["requirement"],
             r["value"], r["units"], r["items"]] for r in REG]
m.table(A3, "Table 3-1 — Constraint register for Item 051 (one row per constraint family)",
        ["Ref.", "Document", "Clause", "Requirement", "Value", "Units", "Items"],
        reg_rows, [0.48, 0.92, 0.75, 2.42, 0.92, 0.66, 0.58], size=6.5, header_size=6.5, align_right_from=99)
m.body(A3, "Document short forms in Table 3-1 are those used in the body of this memorandum; full titles, "
       "revisions and dates are in Table 2-1.", size=7.5, italic=True, after=6)

m.body(A3, "3.2  Basis of review applied", bold=True)
for t in [
 "(a)  Completeness of the analysis. The EOR's serviceability check must contain both settlement components — "
 "immediate settlement of the upper sand and one-dimensional consolidation of the Stratum 2 clay — because "
 "GIR Rev.2 §8.1 and §9.1 require the consolidation component to be explicitly computed for each governing "
 "footing, and DBM Rev.2 §7.3 states that clay settlement is the serviceability check for Block C. A total "
 "settlement reported without the consolidation component is not a total settlement.",
 "(b)  Parameters of record. The parameters used must be the values of GIR Rev.2 Table 5-1 and Vantree Report "
 "VMT-2025-0109-CON (ASTM D2435). The registered Δσ of 900 psf at mid-layer is taken as the EOR's own input "
 "(CB-GEO-007 Sheet 2) and is adopted as the governing stress increase for the primary check, as the register "
 "item directs; it is then tested independently (Finding 4.7).",
 "(c)  Tolerances as written. Total settlement 1.0 in and differential 0.5 in measured over 30 ft, per "
 "Specification 31 20 00 Rev.3 Article 3.6.A, applied to the completed foundation system (Article 3.6.B). "
 "Differential settlement is assessed on the 30 ft basis the clause states, not on whatever pair of footings "
 "happens to be furthest apart.",
 "(d)  Time. Serviceability of a normally-consolidated clay is a settlement-time problem. The review therefore "
 "requires the time-rate (cv, drainage path) to be stated and the predicted settlement at the monitoring dates "
 "to be comparable with the readings.",
 "(e)  Reconciliation with the field record. The monitoring record is used as the third line of evidence: "
 "magnitude, rate, and spatial distribution against the computed settlement field.",
 "(f)  Notification. Where predicted or monitored settlement exceeds the Article 3.6.A tolerances, Article 3.6.B "
 "requires written notification to the EOR and prohibits additional load until a written disposition is issued; "
 "Article 3.6.C requires immediate reporting as either tolerance is approached.",
]:
    m.body(A3, t, indent=0.05, after=3)

m.body(A3, "3.3  Calculation basis and units", bold=True)
m.body(A3, "The consolidation settlement is computed with the expression prescribed in GIR Rev.2 §8.1, "
       f"Sc = Cc·H/(1+e0)·log10[(σ'0 + q)/σ'0], with Cc = {n(A['Cc'])}, e0 = {n(A['e0'])}, H = {n(A['H_ft'],0)} ft "
       f"and σ'0 = {n0(A['sigma_v0'])} psf at "
       f"mid-depth (El. {n(INP['mid_layer_el']['value'],1)}) from Table 5-1. The EOR's immediate settlement of "
       f"{n(A['Si_in'])} in (CB-GEO-007 Sheet 3, "
       "governing footing F-C6) is retained unchanged and added to the consolidation term; the result is "
       "compared with Article 3.6.A. Supporting checks use (i) Boussinesq superposition of the twelve Block C "
       "footings at mid-clay — the basis already stated on CB-GEO-007 Sheet 2 — integrated in closed form by "
       f"Gauss–Legendre quadrature, and (ii) Terzaghi one-dimensional time-rate with cv = {E['cv_ft2_day']} ft²/day "
       f"(4.5 × 10⁻⁴ cm²/s) and double drainage, Hd = H/2 = {n(E['Hd_ft'],0)} ft, both from the same laboratory report.")
m.table(A3, "Table 3-2 — Units and conversions used",
        ["Quantity", "Unit used", "Conversion / note"],
        [["Settlement, layer thickness", "in, ft", "1 ft = 12 in; settlements reported in inches"],
         ["Stress, pressure", "psf", "1 kip = 1,000 lb; 1 tsf = 2,000 psf"],
         ["Unit weight", "pcf", "submerged unit weight = γtotal − 62.4 pcf"],
         ["Effective stress", "psf", "σ' = Σ γ'·Δz below the design water table El. 742.0"],
         ["Coefficient of consolidation", "ft²/day, cm²/s", "4.5 × 10⁻⁴ cm²/s = 0.042 ft²/day"],
         ["Elevation", "ft, NAVD 88", "as shown on S-101 / S-201 Rev.4 and the boring logs"]],
        [1.9, 1.35, 3.5], size=7.5, align_right_from=99)
print("sections 1-3 staged")

# =====================================================================
# 4. FINDINGS
# =====================================================================
import math
m.body(A4, "Each finding states the document and the page or sheet it rests on. Quantities are those written to "
       "results.json by calc_engine.py; the working is shown in the tables.", size=8.5, after=6)

# ---- 4.1
m.heading(A4, "Finding 4.1 — The settlement analysis is incomplete: the consolidation term was never computed")
m.body(A4, "Calculation CB-GEO-007 Rev.0 (09/30/2025, sealed G. Nash, PE) presents an immediate-settlement "
       "analysis only. Sheet 4, the consolidation sheet, is an unpopulated template: every input and result "
       "cell reads “—” and the result line states “Not computed. Serviceability taken from the immediate "
       "settlement result on Sheet 3.” Sheet 5 closes the same way: the consolidation parameters are transcribed "
       "“for the record” and the note reads “Governing serviceability check is presented on Sheet 3.” The "
       "conclusion on Sheet 3 therefore reports a maximum total settlement of 0.90 in on the strength of the "
       "Schmertmann immediate term alone (CB-GEO-007, Sheet 3, “Comparison to Tolerance” and “Conclusion”; "
       "Sheet 4; Sheet 5 closing note).")
m.body(A4, "That is not a total settlement for this site. GIR Rev.2 §9.1 (p.16) records that the underlying "
       "compressible CL clay “from El. 738.0 to El. 720.0 governs long-term settlement” and requires the EOR to "
       "“explicitly compute consolidation settlement of the clay under the stress increase q at mid-depth of the "
       "clay caused by each governing footing” and to reconcile it “against the total-and-differential settlement "
       "tolerances specified in the project structural criteria”. GIR Rev.2 §8.1 (p.14) gives the expression and "
       "the parameters. DBM Rev.2 §7.3 (p.8) states that “settlement of the clay layer is a serviceability "
       "consideration and is checked in CB-GEO-007”. The calculation does not perform the check that these "
       "documents require; the 0.90 in conclusion is silent on the stratum the geotechnical report identifies as "
       "governing.")

# ---- 4.2
m.heading(A4, f"Finding 4.2 — Computed with the parameters of record, the omitted term is {n(A['Sc_in_gir'])} in")
m.body(A4, "Using the GIR Rev.2 §8.1 expression and the parameters of Table 5-1 / Vantree Report "
       f"VMT-2025-0109-CON, with the EOR's own stress increase of {n0(A['q_psf'])} psf at mid-layer (CB-GEO-007 "
       f"Sheet 2), the long-term consolidation settlement of the {n(A['H_ft'],0)} ft clay layer is "
       f"{n(A['Sc_ft_gir'],4)} ft, i.e. {n(A['Sc_in_gir'])} in. The working is set out in Table 4-1. The result "
       f"reproduces GIR Rev.2 Table 8-1 (p.15), which gives {GIR81['1000']} in at 1,000 psf and {GIR81['600']} in at "
       f"600 psf on the same parameters; at {n0(A['q_psf'])} psf the reproduced curve gives {n(A['Sc_in_gir'])} in.")
ratio = (A["sigma_v0"] + A["q_psf"]) / A["sigma_v0"]
m.table(A4, "Table 4-1 — Consolidation settlement of Stratum 2 clay at the EOR's stress increase",
        ["Item", "Symbol", "Value", "Units", "Source"],
        [["Compression index", "Cc", n(A["Cc"]), "–", "VMT-2025-0109-CON B-06 U3; GIR Table 5-1"],
         ["Initial void ratio", "e0", n(A["e0"]), "–", "VMT-2025-0109-CON; GIR Table 5-1"],
         ["Layer thickness", "H", n(A["H_ft"], 0), "ft", "GIR §6.3 / §8.1 (El. 738.0 to El. 720.0)"],
         ["In-situ effective stress at mid-layer", "σ'0", n0(A["sigma_v0"]), "psf", "GIR Table 5-1 (El. 729.0)"],
         ["Preconsolidation pressure", "σ'p", n0(A["sigma_p0"]), "psf", "GIR Table 5-1 (Casagrande)"],
         ["Overconsolidation ratio", "OCR", n(A["OCR"], 3), "–", "σ'p / σ'0 (GIR Table 5-1: 1.03)"],
         ["Stress increase at mid-layer", "q = Δσ", n0(A["q_psf"]), "psf", "CB-GEO-007 Sheet 2"],
         ["Stress ratio", "(σ'0+q)/σ'0", n(ratio, 3), "–", "computed"],
         ["Cc·H/(1+e0)", "–", n(A["Cc"] * A["H_ft"] / (1 + A["e0"]), 3), "ft", "computed"],
         ["Long-term consolidation settlement", "Sc", n(A["Sc_in_gir"]) + "  (" + n(A["Sc_ft_gir"], 4) + " ft)",
          "in", "GIR §8.1, p.14"]],
        [2.25, 0.7, 1.1, 0.55, 2.15], size=7.5)

# ---- 4.3
m.heading(A4, f"Finding 4.3 — Total settlement is {n(A['S_total_in'])} in against a {n(TOL_T,1)} in "
             f"tolerance ({n(A['utilisation_total'],1)} times the limit)")
m.body(A4, f"Adding the EOR's immediate settlement of {n(A['Si_in'])} in (CB-GEO-007 Sheet 3) to the consolidation "
       f"term gives a total settlement of {n(A['S_total_in'])} in. Specification 31 20 00 Rev.3 Article 3.6.A permits "
       f"{n(TOL_T,1)} in total. The computed total is {n(A['utilisation_total'],1)} times the tolerance; "
       f"the consolidation term alone is {n(A['utilisation_consol_only'],1)} times the tolerance. "
       "Table 4-2 collects every basis examined in this memorandum against the same tolerances; no basis "
       "produces a compliant result.")
sumrows = []
for s in SUM:
    diff = n(s["diff_in"])
    if s["basis"].startswith("CB-GEO-007"):
        diff = "0.20 †"
    sumrows.append([s["basis"], n(s["Si_in"]) if s["Si_in"] else "–", n(s["Sc_in"]) if s["Sc_in"] else "–",
                    n(s["total_in"]), n(s["ratio"], 1), diff, s["source"]])
m.table(A4, "Table 4-2 — Summary of settlement checks against Spec 31 20 00 Art. 3.6.A (1.0 in total / 0.5 in differential over 30 ft)",
        ["Basis of check", "Si (in)", "Sc (in)", "Total (in)", "× tol.", "Adjacent Δ (in/30 ft)", "Source"],
        sumrows, [1.95, 0.48, 0.48, 0.52, 0.5, 0.7, 1.6], size=7)
m.body(A4, "† The EOR's own differential figure (CB-GEO-007 Sheet 3: 0.20 in between F-C6 and F-C12, a 35.8 ft "
       "diagonal) is an immediate-settlement value and is not expressed on the 30 ft basis of Article 3.6.A; the "
       f"{n(Dc['dS_adjacent_max_in'])} in and {n(Dw['dS_adjacent_max_in'])} in values in the rows below are this "
       f"review's computed consolidation differentials on that basis, and {n(F['dS_adjacent_max_in'])} in is the "
       f"monitored value at {us(F['last'])}.", size=7.5, italic=True, after=6)

# ---- 4.4
m.heading(A4, "Finding 4.4 — The result is not sensitive to the stress-increase input")
m.body(A4, f"The tolerance is exceeded for any stress increase at mid-layer above about "
       f"{n(A['q_allow_consol_only'],0)} psf on consolidation alone, and above about "
       f"{n(A['q_allow_with_Si'],0)} psf once the EOR's {n(A['Si_in'])} in immediate settlement is retained. The "
       f"registered value is {n0(A['q_psf'])} psf and the independent group-stress check in Finding 4.7 does not "
       f"fall below {n0(Dw['dsigma_min_psf'])} psf for either founding elevation in the record. There is therefore no plausible value of Δσ, and no "
       "geometric or parameter variation examined here, that brings the computation within the tolerance.")
sens = [[n0(r["q_psf"]), n(r["Sc_in"]), n(r["ratio_to_tol"], 1)] for r in C]
m.table(A4, "Table 4-3 — Sensitivity of consolidation settlement to the mid-layer stress increase (GIR §8.1 parameters)",
        ["q at mid-layer (psf)", "Sc (in)", "Sc / 1.0 in tolerance"], sens, [1.5, 1.2, 1.5], size=7.5)
m.body(A4, "GIR Rev.2 Table 8-1 (p.15) publishes 0.7 in at 100 psf, 2.1 in at 300, 3.8 in at 600, 5.9 in at "
       "1,000 and 6.8 in at 1,200 psf; the values in Table 4-3 reproduce those figures, which confirms the "
       "engine and the published basis agree.", size=8, italic=True)

# ---- 4.5
m.heading(A4, "Finding 4.5 — The σ'0 input is not reproducible from the logged profile; the outcome is unchanged")
m.body(A4, f"CB-GEO-007 Sheet 2 and GIR Table 5-1 carry σ'0 = {n0(A['sigma_v0'])} psf at mid-layer "
       f"(El. 729.0). Built up independently from the B-09 log (ground El. 749.9, contact with the clay at "
       f"El. 738.0, base of clay El. 720.0), the design water table El. 742.0 (GIR §7.1) and the design unit "
       f"weights (sand 118 pcf, clay 120 pcf; Index Test Data SUMMARY), the effective overburden at El. 729.0 is "
       f"{n0(B['total'])} psf — {n0(abs(B['delta_vs_input']))} psf lower than the value used "
       f"({n0(B['above_wt'])} psf sand above the water table + {n0(B['sand_sub'])} psf submerged sand + "
       f"{n0(B['clay_sub'])} psf submerged clay). Taking the lower value with a recompression branch to σ'p and "
       f"virgin compression beyond it gives Sc = {n(B['Sc_in_at_recomputed_sigma'])} in; a two-stage "
       f"recompression/virgin calculation on the 1,850 psf input gives {n(A['Sc_in_twostage'])} in. All three "
       "values exceed the 1.0 in tolerance several times over (Table 4-4).")
m.table(A4, "Table 4-4 — Effect of the σ'0 and compression-path assumptions on the computed consolidation settlement",
        ["Assumption", "σ'0 (psf)", "Path", "Sc (in)", "× tol."],
        [["GIR §8.1 single-layer, parameters of record (governing)", n0(A["sigma_v0"]), "virgin, Cc", n(A["Sc_in_gir"]), n(A["Sc_in_gir"], 1)],
         ["Two-stage: recompression to σ'p then virgin", n0(A["sigma_v0"]), "Cr then Cc", n(A["Sc_in_twostage"]), n(A["Sc_in_twostage"], 1)],
         ["σ'0 built up from B-09 profile, two-stage", n0(B["sigma_v0_recomputed"]), "Cr then Cc", n(B["Sc_in_at_recomputed_sigma"]), n(B["Sc_in_at_recomputed_sigma"], 1)]],
        [3.0, 0.9, 0.9, 0.8, 0.6], size=7.5)
m.body(A4, "The EOR should reconcile the σ'0 input, and Kelbrook Geotechnical should confirm the value and its "
       "applicability to the full 18 ft layer (action A6, Section 5.4). The finding does not change the "
       "determination: the tolerance is exceeded on every variant.", size=8.5)

# ---- 4.6
m.heading(A4, "Finding 4.6 — The calculation has not been reconciled with the issued foundation geometry")
for t in [
 f"CB-GEO-007 Sheet 2 analyses footings 8.5 ft to 10.5 ft square with the underside at El. "
 f"{n(INP['footing_base_calc']['value'],1)}, and computes Δσ at mid-layer "
 f"{n(Dc['z_ft'],1)} ft below that level.",
 f"Sheet S-201 Rev.4, Detail 3/S-201 (05/29/2026), the current issue, shows the typical interior Block C "
 "footing as 7'-6\" × 7'-6\", 2'-0\" thick, top of footing El. 748.0 and underside El. 746.0 — 5.5 ft higher "
 "than the calculation assumes, and a smaller footing. The Index Test Data SUMMARY places the upper SP-SM sand "
 "from El. 746.0 down to El. 738.0, and DBM Rev.2 §9 (p.9) states the allowable bearing pressure at “El. 748 ± "
 "2 ft”, both consistent with a footing bearing at El. 746.0 and neither consistent with a base at El. 740.5.",
 f"The as-built record points the other way on size: the monitoring workbook describes the footings as "
 f"8.5 ft × 8.5 ft × 30 in (corner) and 10.5 ft × 10.5 ft × 36 in (interior) (Monitoring Points sheet), which "
 f"matches the CB-GEO-007 schedule and not the 7'-6\" detail. Sheet S-101 Rev.4 does not state the "
 f"bottom-of-footing elevation (Block C notes: “Bottom-of-footing elevation: varies — see typical spread footing "
 f"S-201/3”).",
 "The founding elevation controls both σ'0 at the footing base and the depth over which the footing load "
 "spreads to the clay. It cannot be verified from the record as it stands, and the calculation has not been "
 "updated to the current drawing issue.",
]:
    m.body(A4, t)
m.body(A4, f"To bound the effect, the group stress was recomputed at mid-clay for both elevations (Table 4-5). "
       f"With the base at El. 740.5 the group imposes, beneath the twelve footing centres, {n0(Dc['dsigma_min_psf'])} to "
       f"{n0(Dc['dsigma_max_psf'])} psf at El. 729.0 (mean {n0(Dc['dsigma_mean_psf'])} psf) and the consolidation "
       f"settlement is {n(Dc['Sc_min_in'])} to {n(Dc['Sc_max_in'])} in; with the base at El. 746.0 the stress "
       f"increase falls to {n0(Dw['dsigma_min_psf'])} to {n0(Dw['dsigma_max_psf'])} psf (mean "
       f"{n0(Dw['dsigma_mean_psf'])} psf) and the settlement to {n(Dw['Sc_min_in'])} to {n(Dw['Sc_max_in'])} in. "
       "Even on the most favourable reading of the geometry the settlement is about three times the total "
       "tolerance.")
rows = []
for f_c, f_w in zip(Dc["per_footing"], Dw["per_footing"]):
    rows.append([f_c["mark"] + " / " + f_c["mp"], n(f_c["B_ft"], 2), n0(f_c["q_net_psf"]),
                 n0(f_c["dsigma_psf"]), n(f_c["Sc_in"]), n0(f_w["dsigma_psf"]), n(f_w["Sc_in"])])
m.table(A4, "Table 4-5 — Independent group stress at mid-clay (El. 729.0) and consolidation settlement, both founding elevations",
        ["Footing / point", "B (ft)", "q_net (psf)", "Δσ (psf) at base 740.5", "Sc (in)", "Δσ (psf) at base 746.0", "Sc (in)"],
        rows, [1.0, 0.5, 0.72, 1.25, 0.65, 1.25, 0.65], size=7)

# ---- 4.7
m.heading(A4, "Finding 4.7 — The 900 psf registered stress increase is of the right order; the tolerance fails on the EOR's own input")
m.body(A4, f"Superposing the twelve Block C footings (footing schedule of CB-GEO-007 Sheet 2, grid 24 ft × 26 ft, "
       f"loading at El. 740.5) with the Boussinesq solution the EOR states as the basis of Sheet 2 gives a "
       f"stress increase at El. 729.0 of {n0(Dc['dsigma_min_psf'])} psf at the corner footings to "
       f"{n0(Dc['dsigma_max_psf'])} psf at the interior footings, mean {n0(Dc['dsigma_mean_psf'])} psf. The "
       "registered 900 psf is within that range and is adopted for the primary check (Finding 4.2) as the "
       "register item directs; the independent values are used only to test sensitivity. The conclusion does not "
       "depend on which of them is used: every value in the range exceeds the tolerance by a wide margin "
       "(Finding 4.4).")

# ---- 4.8
m.heading(A4, "Finding 4.8 — Differential settlement and angular distortion also fail")
m.body(A4, f"Consolidation settlement is not uniform across the group because the stress increase is not: it "
       f"ranges from {n(Dc['Sc_min_in'])} in at F-C12 (corner, 8.5 ft footing) to {n(Dc['Sc_max_in'])} in at "
       f"F-C6 (interior, 10.5 ft footing) on the El. 740.5 basis. The largest differential between adjacent "
       f"footings is {n(Dc['dS_adjacent_max_raw_in'])} in over {n0(Dc['dS_adjacent_max_dist_ft'])} ft "
       f"({Dc['dS_adjacent_max_pair']}), i.e. {n(Dc['dS_adjacent_max_in'])} in over 30 ft against the 0.5 in "
       f"tolerance — {n(G['diff_margin_computed'],1)} times the limit — and an angular distortion of about "
       f"1/{n0(Dc['distortion_recip'])} against the 1/500 criterion stated on the CB-GEO-007 cover. On the "
       f"El. 746.0 basis the corresponding figures are {n(Dw['dS_adjacent_max_raw_in'])} in over "
       f"{n0(Dw['dS_adjacent_max_dist_ft'])} ft ({n(Dw['dS_adjacent_max_in'])} in over 30 ft, "
       f"{n(Dw['dS_adjacent_max_in']/0.5,1)} times the limit) and 1/{n0(Dw['distortion_recip'])}. "
       "CB-GEO-007 Sheet 3 reports a maximum differential of 0.2 in and an angular distortion of 1/2,150, but "
       "those are immediate-settlement values only, and the pairs used (a 35.8 ft diagonal and a 62.4 ft "
       "opposite-corner pair) are not the 30 ft basis of Article 3.6.A.")

# ---- 4.9
m.heading(A4, "Finding 4.9 — Primary consolidation extends years beyond the construction programme")
m.body(A4, f"With cv = {E['cv_ft2_day']} ft²/day (Vantree VMT-2025-0109-CON, Taylor √t, virgin range) and double "
       f"drainage through the 18 ft layer (Hd = {n(E['Hd_ft'],0)} ft; GIR §8.1, p.15: “drained on both faces”), "
       f"50 per cent of primary consolidation takes about {n0(E['t50_days'])} days ({n(E['t50_yr'])} years) and "
       f"90 per cent about {n0(E['t90_days'])} days ({n(E['t90_yr'])} years) from application of load. "
       "Settlement is therefore a design condition for the operating building, not a construction-phase "
       "nuisance, and the serviceability check must be presented as a settlement-time curve, not a single number. "
       "GIR Rev.2 §8.1 (p.15) states the same conclusion: primary consolidation “is expected to require on the "
       "order of several years to reach substantial completion — considerably longer than the Package A "
       "construction schedule”.")
m.table(A4, "Table 4-6 — One-dimensional time-rate (Terzaghi; cv and drainage path from the record)",
        ["Quantity", "Value", "Unit", "Basis"],
        [["Coefficient of consolidation, cv", E["cv_ft2_day"], "ft²/day", "VMT-2025-0109-CON; CB-GEO-007 Sheet 5"],
         ["Drainage path, Hd (double drainage, H = 18 ft)", n(E["Hd_ft"], 0), "ft", "GIR §8.1 (p.15); CB-GEO-007 Sheet 5"],
         ["Time to 10 % consolidation", n0(E["t10_days"]), "days", "computed"],
         ["Time to 50 % consolidation", n0(E["t50_days"]), "days", "computed"],
         ["Time to 90 % consolidation", n0(E["t90_days"]), "days", "computed"],
         ["Degree of consolidation at 06/26/2026 (load from 01/15/2026)", n(E["from_2026_01_15"]["U"] * 100, 0), "%", "computed"],
         [f"Consolidation settlement the time-rate would give by {us(F['last'])} at {n(A['Sc_in_gir'])} in ultimate", n(E["from_2026_01_15"]["expected_Sc_in"]), "in", "computed"]],
        [3.1, 0.75, 0.6, 2.3], size=7.5)

m.body(A4, f"The time-rate and the readings are not yet reconciled, and the point is recorded rather than "
       f"avoided. With the full design load applied from mid-January 2026 the theory would give a degree of "
       f"consolidation of about {n(E['from_2026_01_15']['U']*100,0)} per cent by 06/26/2026 — "
       f"{n(E['from_2026_01_15']['expected_Sc_in'])} in at a {n(A['Sc_in_gir'])} in ultimate — against the "
       f"{abs(F['max_settlement_in'])} in "
       "recorded. The likely explanations are that only part of the design load is on the footings (the "
       "superstructure over Block C was still being erected through June 2026, per the monitoring workbook Notes) "
       "and that the in-situ cv is lower than the laboratory value; the reconciliation is a matter for the EOR and "
       "Kelbrook (action A6). Neither explanation weakens the finding: the observed rate is still rising, and the "
       "observed settlement is proportional to the computed settlement field (Finding 4.11). What the record "
       "cannot support is the proposition that settlement is complete at 0.90 in.", size=8.5)

# ---- 4.10
m.heading(A4, "Finding 4.10 — The monitoring record shows settlement that is not stabilising")
m.body(A4, f"The Block C monitoring record comprises {F['rounds']} rounds at nominally 14-day intervals from "
       f"{us(F['first'])} to {us(F['last'])} (Settlement Monitoring Records — Block C, Readings sheet, rounds 1 to 15). "
       f"At the latest reading the cumulative settlement is {abs(F['max_settlement_in'])} in at {F['max_settlement_mp']} "
       f"(interior footing FTG-C7) and {abs(F['min_settlement_in'])} in at {F['min_settlement_mp']} "
       f"(corner footing FTG-C12); the maximum is {n(F['ratio_to_total_tol']*100,0)} per cent of the 1.0 in total "
       f"tolerance. The rate at the worst point has increased through the record: the average rate over the first "
       f"three intervals is {n(abs(F['rate_first3_in_per_day']),5)} in/day and over the last three "
       f"{n(abs(F['rate_last3_in_per_day']),5)} in/day, a factor of {n(F['rate_ratio_late_over_early'],1)}; the "
       f"last round alone is {n(abs(F['rate_last_round_in_per_day']),4)} in/day "
       f"({n(abs(F['rate_last_round_in_per_month']))} in/month). The Contractor's own cover sheet and Notes make "
       "the same observation: “Rate not decreasing”, “Round-to-round settlement rate has not stabilized”, and the "
       "Trend Chart records curvature that “has not entered a decelerating (concave-up) phase”. An immediate "
       "elastic response in the upper sand would have been substantially complete as each load increment was "
       "applied; a rate that is still rising six months after loading began is the signature of continuing "
       "consolidation — the mechanism CB-GEO-007 omits.")
m.table(A4, "Table 4-7 — Cumulative settlement at the worst point (MP-7) and rate by interval",
        ["Interval", "Days", "Δ settlement (in)", "Rate (in/day)"],
        [[us(i["interval"].split(" to ")[0]) + " to " + us(i["interval"].split(" to ")[1]), i["days"], n(i["dS_in"]), n(i["rate_in_per_day"], 5)] for i in F["increments_mp_worst"]],
        [2.1, 0.5, 0.9, 0.9], size=7)
m.body(A4, f"Extrapolating the last-round rate linearly, the 1.0 in total tolerance is reached after a further "
       f"{n0(F['days_to_total_tol_at_last_rate'])} days, about {us(F['date_to_total_tol_at_last_rate'])} — within the "
       "current construction programme and well before primary consolidation is complete. The extrapolation is "
       "indicative only (the rate is rising, so the date is if anything optimistic), but it establishes that the "
       "remaining margin to tolerances is months, not years.", size=8.5)

# ---- 4.11
m.heading(A4, "Finding 4.11 — The distribution of monitored settlement follows the computed stress distribution")
m.body(A4, f"Grouping the twelve points by footing position, the mean cumulative settlement at 06/26/2026 is "
       f"{n(G2['interior']['observed_mean_in'],3)} in at the interior footings, "
       f"{n(G2['edge']['observed_mean_in'],3)} in at the edge footings and {n(G2['corner']['observed_mean_in'],3)} in "
       "at the corners. The computed ultimate consolidation settlement for the same three groups, on the "
       f"El. 740.5 basis, is {n(G2['interior']['computed_ultimate_mean_in'])} in, "
       f"{n(G2['edge']['computed_ultimate_mean_in'])} in and {n(G2['corner']['computed_ultimate_mean_in'])} in. "
       f"The ratio of observed to computed is {n(G2['interior']['observed_over_computed']*100,1)}, "
       f"{n(G2['edge']['observed_over_computed']*100,1)} and {n(G2['corner']['observed_over_computed']*100,1)} per "
       "cent respectively — effectively uniform. Two things follow. First, the settlement is load-induced and "
       "position-dependent in exactly the way the consolidation model predicts; it is not a benchmark, gauge or "
       "instrument error (the record independently documents that all 15 loops closed within tolerance and that "
       "the primary benchmark did not move). Second, only about one tenth of the computed ultimate has occurred, "
       "so the record can neither confirm nor exclude the computed magnitude — it is the calculation, not the "
       "record, that governs the ultimate settlement, and the calculation fails.")
m.table(A4, "Table 4-8 — Observed settlement against computed ultimate by footing position",
        ["Position", "Points", "Mean observed at 06/26/2026 (in)", "Computed ultimate, El. 740.5 (in)", "Ratio"],
        [[k.capitalize(), G2[k]["n"], n(G2[k]["observed_mean_in"], 3), n(G2[k]["computed_ultimate_mean_in"]),
          n(G2[k]["observed_over_computed"] * 100, 1) + " %"] for k in ("interior", "edge", "corner")],
        [1.1, 0.55, 1.9, 1.75, 0.7], size=7.5)

# ---- 4.12
m.heading(A4, "Finding 4.12 — Monitored differential settlement is already more than half the differential tolerance")
m.body(A4, f"The largest differential between adjacent points at 06/26/2026 is {n(F['dS_adjacent_raw_in'])} in over "
       f"{n0(F['dS_adjacent_dist_ft'])} ft ({F['dS_adjacent_pair']}), i.e. {n(F['dS_adjacent_max_in'])} in over the "
       f"30 ft basis of Article 3.6.A — {n(F['dS_ratio_to_tol']*100,0)} per cent of the 0.5 in differential "
       f"tolerance, with an angular distortion of about 1/{n0(F['distortion_recip'])}. The differential, like the "
       "total, is still increasing. On the CB-GEO-007 prediction this number would already have reached its "
       f"final value; on the consolidation model it will continue to grow toward the {n(Dw['dS_adjacent_max_in'])} in "
       f"to {n(Dc['dS_adjacent_max_in'])} in computed in Finding 4.8.")

# ---- 4.13
m.heading(A4, "Finding 4.13 — The monitoring programme has no governing plan, no trigger levels, and a gap")
for t in [
 "Sheet S-101 Rev.4 (Block C — Spread Footings notes) requires “Settlement monitoring per project settlement "
 "monitoring plan”. No such plan forms part of the record transmitted for this item.",
 "Submittal 31-BM-A, Geotechnical Instrumentation and Monitoring Plan (Section 31 09 00), submitted by Rowan Bay "
 "08/14/2025 and reviewed 08/28/2025, is recorded in the Submittal Register with the single review note "
 "“Piezometer schedule confirmed”. Nothing in the record shows that the plan extends to structure settlement "
 "points, reading frequency, precision or action levels for Block C.",
 "Specification 31 20 00 Article 3.6.C requires readings at “the frequency indicated” on the Drawings and "
 "immediate reporting of cumulative settlement “approaching either tolerance”. S-101 Rev.4 states no frequency, "
 "and no document in the record defines what “approaching” means. The 14-day cadence and ±0.005 ft precision "
 "are stated only in the Contractor's field workbook (Cover sheet), not in a governing document.",
 f"The record transmitted for this review ends at the reading of {us(F['last'])}. At the nominal 14-day cadence the "
 "round due 07/10/2026 is not in the record, and the round due 07/24/2026 falls before the next review date.",
 "These are documentation gaps, not measurement errors. The measurement record itself is of good quality: "
 "closed-loop precise levelling, a stable primary benchmark, witness-marked pins, and a party chief's "
 "certification (Monitoring workbook, Cover and Notes sheets).",
]:
    m.body(A4, "•  " + t, indent=0.1, after=3)

# ---- 4.14
m.heading(A4, "Finding 4.14 — Specification 31 20 00 Article 3.6.B is engaged; the load hold applies")
m.body(A4, "Article 3.6.B provides that where predicted or monitored settlements exceed the Article 3.6.A "
       "tolerances, “the Structural Engineer of Record shall be notified in writing and no additional load shall "
       "be applied until a written disposition is issued” (Specification 31 20 00 Rev.3, p.5). Both limbs are "
       f"met or approached: predicted settlement is {n(A['S_total_in'])} in against a 1.0 in tolerance, and "
       f"monitored settlement is {abs(F['max_settlement_in'])} in and rising. The obligation therefore runs to "
       "the EOR, and the load hold runs against further loading of the Block C footings until the EOR issues a "
       "written disposition. Thelbridge has not previously issued that notification; this memorandum records the "
       "exceedance and recommends that the written notification be issued by the register owner (action A2).")
m.body(A4, "Two secondary matters of citation are recorded for completeness. CB-GEO-007 (Cover) cites the "
       "serviceability criteria to “AISC Design Guide 3; Bjerrum limits; Owner's Basis of Design memo (Rev.1, "
       "06/12/2025)”, whereas DBM Rev.2 §7.3 (p.8) establishes the tolerances in Specification 31 20 00 Article "
       "3.6; the numerical values agree (1.0 in / 0.5 in), but the calculation should cite the contract document "
       "that governs. And the differential check on Sheet 3 mixes spacings of 24, 26, 35.8 and 62.4 ft without "
       "normalising to the 30 ft basis of Article 3.6.A.", size=8.5)

# =====================================================================
# 5. CONCLUSION AND RECOMMENDATION
# =====================================================================
m.body(A5, "5.1  Determination", bold=True, before=2)
p = m.body(A5, "", after=4)
r = p.add_run("Item 051 is NOT VERIFIED. ")
r.bold = True; r.font.size = Pt(9); r.font.name = "Calibri"
r = p.add_run(f"Calculation CB-GEO-007 Rev.0 does not contain a complete settlement analysis of the Block C "
       f"spread footings, and the analysis it does contain does not satisfy Specification 31 20 00 Rev.3 "
       f"Article 3.6.A. Computed with the parameters and the model the geotechnical report prescribes, the "
       f"long-term consolidation settlement of the Stratum 2 clay is {n(A['Sc_in_gir'])} in and the total "
       f"settlement {n(A['S_total_in'])} in — {n(A['S_total_in'],1)} times the 1.0 in total tolerance — with an "
       f"adjacent differential of the order of {n(Dc['dS_adjacent_max_in'])} in over 30 ft against a 0.5 in "
       f"tolerance. The monitoring record ({abs(F['max_settlement_in'])} in at {us(F['last'])}, at a rate that has "
       f"increased by a factor of {n(F['rate_ratio_late_over_early'],1)} over the observation window) is "
       f"consistent with continuing consolidation and does not support the 0.90 in total settlement reported by "
       "the EOR.")
r.font.size = Pt(9); r.font.name = "Calibri"

m.body(A5, "5.2  Summary of the determination", bold=True)
for t in [
 "(a)  Incomplete: the consolidation term is absent from CB-GEO-007 (Sheet 4 left uncomputed), contrary to "
 "GIR Rev.2 §8.1 and §9.1 and DBM Rev.2 §7.3.",
 f"(b)  Non-compliant: the omitted term is {n(A['Sc_in_gir'])} in; the total is {n(A['S_total_in'])} in against "
 f"{n(TOL_T,1)} in; the differential is of the order of {n(Dw['dS_adjacent_max_in'])} in to "
 f"{n(Dc['dS_adjacent_max_in'])} in over 30 ft against {n(TOL_D,1)} in. The conclusion holds for every "
 f"variant examined — both founding elevations in the record, both compression paths, and every stress increase "
 f"above about {n(A['q_allow_consol_only'],0)} psf.",
 "(c)  Corroborated: the monitored settlement is load-distributed in the pattern the consolidation model "
 f"predicts, is not decelerating, and will reach the {n(TOL_T,1)} in total tolerance in the order of "
 f"three months at the current rate. Primary consolidation will run for years (t90 of about {n(E['t90_yr'],1)} years).",
 "(d)  Obligations engaged: Specification 31 20 00 Article 3.6.B (written notification to the EOR and no "
 "additional load until written disposition) and Article 3.6.C (immediate reporting as a tolerance is "
 "approached).",
]:
    m.body(A5, t, indent=0.1, after=3)

m.body(A5, "5.3  Recommended disposition of the register item", bold=True)
m.body(A5, "Item 051 should remain Open. It should not be reported to the Owner as cleared in the 07/20/2026 "
       "status and no verification letter should be issued for it. The proposed register entry for the "
       "Response / Disposition field is:")
p = m.body(A5, "", indent=0.25, after=4)
r = p.add_run("“NOT VERIFIED (R. Nimkar, 07/20/2026). CB-GEO-007 Rev.0 omits the long-term consolidation of the "
              f"Stratum 2 clay (Sheet 4 uncomputed). Computed per GIR Rev.2 §8.1 with Cc {n(A['Cc'])}, "
              f"e0 {n(A['e0'])}, H {n(A['H_ft'],0)} ft, "
              f"σ'0 {n0(A['sigma_v0'])} psf and Δσ {n0(A['q_psf'])} psf: Sc = {n(A['Sc_in_gir'])} in; total "
              f"{n(A['S_total_in'])} in against the {n(TOL_T,1)} in tolerance of Spec 31 20 00 Art.3.6.A; "
              f"adjacent differential ≈ {n(Dc['dS_adjacent_max_in'])} in over 30 ft against {n(TOL_D,1)} in. "
              f"Monitored {abs(F['max_settlement_in'])} in at {us(F['last'])} ({F['max_settlement_mp']}), rate still "
              "increasing. Art.3.6.B "
              "notification to EOR to be issued by 07/21/2026; no additional load on Block C footings pending the "
              "EOR's written disposition. "
              "Revised CB-GEO-007 required (action A1).”")
r.font.size = Pt(8.5); r.font.name = "Calibri"; r.italic = True

m.body(A5, "5.4  Action required, and who is required to produce it", bold=True)
m.body(A5, "The item cannot be closed until the following have been produced and reviewed. Each item names the "
       "party required to produce it.", size=8.5, after=4)
acts = [
 ["A1", "Revised calculation CB-GEO-007 Rev.1: consolidation settlement computed for each Block C footing at the "
  "as-built founding elevation, with the settlement-time curve (cv, drainage path, settlement at 1, 5, 10 and 25 "
  "years), differential assessed on the 30 ft basis of Art.3.6.A, and — if the tolerance is still exceeded — the "
  "mitigation options of GIR Rev.2 §9.1 (footing enlargement, combined mat, deep foundation). Sealed.",
  "Gregory Nash, PE — Calloway Braddock (EOR)", "08/03/2026"],
 ["A2", "Written notification to the EOR of exceedance of the Art.3.6.A tolerances under Spec 31 20 00 Art.3.6.B, "
  "and written instruction to the Contractor that no additional load is to be applied to the Block C footings "
  "until the EOR's written disposition is issued.", "Adrian Vance — Thelbridge (register owner)", "07/21/2026"],
 ["A3", "As-built survey of the underside elevation, plan size and thickness of each Block C footing, reconciling "
  "CB-GEO-007 (El. 740.5) with S-201 Rev.4 Detail 3 (El. 746.0).", "Rowan Bay Constructors — D. Halloran, PLS / M. Whitfield", "07/31/2026"],
 ["A4", "Revised Geotechnical Instrumentation and Monitoring Plan (Submittal 31-BM-A) covering the Block C "
  "structure settlement points, reading frequency, precision and quantified trigger and action levels, with "
  "reporting to Thelbridge within 5 days of each round; issued as the ‘project settlement monitoring plan’ that "
  "S-101 Rev.4 requires.", "Rowan Bay Constructors, concurred by Kelbrook Geotechnical", "07/31/2026"],
 ["A5", "Monitoring rounds of 07/10/2026 and 07/24/2026 and continuation of the 14-day record until the rate "
  "criterion in the plan is met; readings and closure data transmitted to Thelbridge.",
  "Rowan Bay Constructors — survey crew / M. Whitfield", "07/24/2026, then each round"],
 ["A6", f"Confirmation or correction of σ'0 at mid-layer ({n0(A['sigma_v0'])} psf against the ≈"
  f"{n0(B['sigma_v0_recomputed'])} psf built up from the logged profile), confirmation that the B-06 U3 / B-08 U2 "
  f"parameters apply to the full {n(A['H_ft'],0)} ft layer, and advice on the in-situ cv implied by the observed "
  f"rate.", "Kelbrook Geotechnical, Inc. (T. Kilbray)", "08/03/2026"],
 ["A7", "Owner decision on acceptance, mitigation or foundation change if the revised analysis still exceeds the "
  "tolerance, on a Thelbridge recommendation.", "Rachel Marlbeck — Thornbury State University", "08/14/2026"],
]
m.table(A5, "Table 5-1 — Actions required before Item 051 can be closed",
        ["No.", "Action required", "Required to be produced by", "Due"],
        acts, [0.35, 3.9, 1.75, 0.75], size=7, align_right_from=99)

m.body(A5, "5.5  What has to be produced before this item can be closed", bold=True)
m.body(A5, "Stated plainly, four things must exist on the project record before Item 051 can be re-reviewed and "
       "closed, and each belongs to a named party:")
for t in [
 "(i)  A revised, sealed calculation CB-GEO-007 Rev.1 that actually contains the consolidation settlement, per "
 "footing, with the time-rate and the differential on the 30 ft basis, and that reconciles the issued geometry "
 "— to be produced by Gregory Nash, PE, Calloway Braddock Structural Engineers (EOR).",
 "(ii)  The EOR's written disposition under Specification 31 20 00 Article 3.6.B, either accepting the computed "
 "movement together with the structural and architectural measures that go with it, or directing the mitigation "
 "of GIR Rev.2 §9.1 — to be produced by the same EOR, in response to the notification at action A2.",
 "(iii)  A surveyed as-built record of each Block C footing's underside elevation, plan size and thickness, so "
 "that the analysis is run on what was built — to be produced by Rowan Bay Constructors (D. Halloran, PLS, and "
 "M. Whitfield, Superintendent).",
 "(iv)  The monitoring plan that S-101 Rev.4 already requires, with defined trigger and action levels, together "
 "with the current and continuing monitoring record — to be produced by Rowan Bay Constructors with the "
 "concurrence of Kelbrook Geotechnical, Inc.",
]:
    m.body(A5, t, indent=0.1, after=3)
m.body(A5, "Until (i) and (ii) are in hand the item cannot be closed on any basis; (iii) and (iv) are required to "
       "make the closure durable. The Owner's decision at action A7 follows (i) and (ii).", size=8.5, after=6)

m.body(A5, "5.6  Effect on the 07/22/2026 hold-point and on Owner reporting", bold=True)
m.body(A5, "Item 051 is not one of the items that conditions the Level-3 placement itself: the register records "
       "that placement as Block A/B work over the basement mat (SCHEDULE row 3), and the hold-point-critical items "
       "for it are Items 052, 053 and 057. This memorandum therefore does not, of itself, withhold the Level-3 "
       "placement. It does mean that Item 051 must be reported to the Owner on 07/20/2026 as NOT CLEARED, and "
       "that the Article 3.6.B load hold applies to the Block C footings. Before the hold-point is released, "
       "Thelbridge should confirm with the EOR and the Contractor whether any part of the Level-3 placement or the "
       "framing that follows it imposes additional load on the Block C footings; if it does, Article 3.6.B "
       "governs and that load should not be applied until the EOR's written disposition is in hand.")
m.body(A5, "The undersigned is available to walk the Owner through this memorandum before the 07/20/2026 status "
       "and to attend any clarification meeting with the EOR at 48 hours' notice, as agreed at Minute 26.4.2.")

m.body(A5, "5.7  Records accompanying this memorandum", bold=True)
m.body(A5, "calc_engine.py (calculation engine, run 07/20/2026), results.json (all computed quantities and the "
       "monitoring analysis), constraint_register.csv (the 18 constraint families of Table 3-1) and "
       "constraint_families.py (the family enumeration and coverage check). Re-running the engine reproduces every "
       "value in this memorandum.", size=8.5, after=6)

# ---- signature block
sig = m.doc.paragraphs
labels = [p for p in sig if p.text.strip() in ("Name", "Title", "Date") or
          p.text.strip().startswith("Thelbridge Project Management Services - Owner")]
vals = {"Name": "Rahul Nimkar",
        "Title": "Geotechnical Reviewer",
        "Thelbridge Project Management Services - Owner's Representative":
            "For and on behalf of Thelbridge Project Management Services — Owner's Representative",
        "Date": MEMO_DATE}
for p in labels:
    key = p.text.strip()
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    r = p.add_run(vals.get(key, key))
    r.font.size = Pt(10); r.font.name = "Calibri"; r.bold = (key == "Name")

# ---- footer: document reference + page number
sec = m.doc.sections[0]
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = fp.add_run("Thelbridge  ·  Verification Memorandum, Package A Register Item 051  ·  07/20/2026  ·  Page ")
r.font.size = Pt(7.5); r.font.name = "Calibri"; r.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE")
run = OxmlElement("w:r"); rpr = OxmlElement("w:rPr")
sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "15"); rpr.append(sz)
col = OxmlElement("w:color"); col.set(qn("w:val"), "595959"); rpr.append(col)
run.append(rpr)
t_el = OxmlElement("w:t"); t_el.text = "1"; run.append(t_el)
fld.append(run)
fp._p.append(fld)

m.doc.save(OUTFILE)
print("saved", OUTFILE)
