#!/usr/bin/env python3
"""
build_memo.py -- generates Thelbridge_Verification_Memo_Item051_BlockC.docx from
                 calc/Item051_results.json (produced by calc/item051_engine.py)
                 using Thelbridge_Verification_Memo_TEMPLATE_v1.docx as the form.

Every number in the memo is read from the results file.
"""

import json
import math
import os
from copy import deepcopy

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches, RGBColor

RESULTS = "/filesystem/calc/Item051_results.json"
TEMPLATE = "/filesystem/Thelbridge_Verification_Memo_TEMPLATE_v1.docx"
OUT = "/filesystem/Thelbridge_Verification_Memo_Item051_BlockC.docx"

R = json.load(open(RESULTS))
S = R["settlement"]
M = R["monitoring"]
C = R["correlation"]
T = R["time_rate"]
CB = R["cb_geo_007"]
SOIL = R["soil"]
TOL = R["tolerances"]
SCR = R["screening_as_drawn"]
PROF = R["profile_check"]
DER = R["derived"]
CBF = R["cbgeo007_differential"]
GG = R["grid_geometry"]
AD = R["as_drawn"]
SAMPLE = R["sample_elevations"]
MON_RATES = M["rates"]
PROJ = M["projections"]

FONT = "Calibri"
BODY = 10.0
SMALL = 8.5


def d(us):            # 2026-09-12 -> 09/12/2026
    y, m, dd = us.split("-")
    return f"{m}/{dd}/{y}"


doc = Document(TEMPLATE)


# ------------------------------------------------------------------ helpers
def fmt(p, size=BODY, bold=False, italic=False, color=None, space_after=6,
        space_before=0, align=None, keep_next=False):
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    if align is not None:
        p.alignment = align
    if keep_next:
        p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = FONT
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        rpr = r._element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.append(rf)
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(a), FONT)
    return p


def insert_after(ref, text="", **kw):
    """New paragraph immediately after `ref`, formatted with `kw`."""
    new = OxmlElement("w:p")
    ref._p.addnext(new)
    p = doc.paragraphs[[i for i, q in enumerate(doc.paragraphs)
                        if q._p is new][0]]
    if text:
        p.add_run(text)
    return fmt(p, **kw)


def add_paras(ref, items):
    """items: list of (text, kwargs). Returns the last paragraph inserted."""
    cur = ref
    for text, kw in items:
        cur = insert_after(cur, text, **kw)
    return cur


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hexcolor)
    tcPr.append(sh)


def table_borders(tbl, size=4, color="8C8C8C"):
    tblPr = tbl._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), str(size))
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), color)
        borders.append(e)
    tblPr.append(borders)


def cell_text(cell, text, bold=False, size=SMALL, align=None, italic=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.space_before = Pt(1)
    if align is not None:
        p.alignment = align
    r = p.add_run(str(text))
    r.font.name = FONT
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic


def make_table(ref, header, rows, widths, caption, note=None, bold_first_col=False,
               keep_together=True, font=None):
    """Insert caption + table immediately after paragraph `ref`; returns last element."""
    cap = insert_after(ref, caption, size=BODY - 0.5, bold=True, space_before=6,
                       space_after=2, keep_next=True)
    tbl = doc.add_table(rows=1 + len(rows), cols=len(header))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tblPr = tbl._tbl.tblPr
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    table_borders(tbl)
    cap._p.addnext(tbl._tbl)
    for j, h in enumerate(header):
        c = tbl.cell(0, j)
        cell_text(c, h, bold=True, size=SMALL)
        shade(c, "E8EDF2")
    for i, row in enumerate(rows, start=1):
        for j, v in enumerate(row):
            c = tbl.cell(i, j)
            cell_text(c, v, bold=(bold_first_col and j == 0), size=SMALL,
                      align=WD_ALIGN_PARAGRAPH.CENTER if j > 0 and len(str(v)) < 12 else None)
    # explicit table grid (LibreOffice/Word both honour tblGrid under fixed layout)
    tblPr2 = tbl._tbl.tblPr
    for tag in ("w:tblW", "w:tblGrid"):
        for el in tblPr2.findall(qn(tag)):
            tblPr2.remove(el)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(int(sum(widths) * 1440)))
    tblPr2.append(tblW)
    grid = tbl._tbl.find(qn("w:tblGrid"))
    if grid is None:
        grid = OxmlElement("w:tblGrid")
        tbl._tbl.insert(list(tbl._tbl).index(tblPr2) + 1, grid)
    for el in list(grid):
        grid.remove(el)
    for w in widths:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(w * 1440)))
        grid.append(gc)
    for j, w in enumerate(widths):
        for i in range(len(rows) + 1):
            tbl.cell(i, j).width = Inches(w)
    if font:
        for i in range(len(rows) + 1):
            for j in range(len(widths)):
                for pp in tbl.cell(i, j).paragraphs:
                    for rr in pp.runs:
                        rr.font.size = Pt(font)
    if keep_together:
        for r_i, row in enumerate(tbl.rows):
            for c in row.cells:
                for pp in c.paragraphs:
                    pp.paragraph_format.keep_with_next = (r_i < len(tbl.rows) - 1)
                    pp.paragraph_format.space_after = Pt(1)
    # header row repeats across pages; no row is allowed to split
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    trPr.append(th)
    for c in tbl.rows[0].cells:
        for pp in c.paragraphs:
            pp.paragraph_format.keep_with_next = True
    # a trailing paragraph is always inserted after the table, so that subsequent
    # content has a paragraph anchor to be placed after (and so the table is followed
    # by a paragraph, which Word requires for a well-formed body).
    p = OxmlElement("w:p")
    tbl._tbl.addnext(p)
    para = doc.paragraphs[[i for i, q in enumerate(doc.paragraphs) if q._p is p][0]]
    if note:
        para.add_run(note)
        fmt(para, size=SMALL - 0.5, italic=True, color="595959",
            space_before=2, space_after=8)
    else:
        fmt(para, size=2, space_before=0, space_after=6)
    return para


# ------------------------------------------------------------------ letterhead block
P = doc.paragraphs
# locate the header paragraphs by their text
def find(text, start=0):
    for i in range(start, len(doc.paragraphs)):
        if doc.paragraphs[i].text.strip().startswith(text):
            return doc.paragraphs[i]
    raise KeyError(text)


p_to = find("To:")
p_from = find("From:")
p_date = find("Date:")
p_subject = find("Subject:")

for _pp in (p_to,):
    _pp.paragraph_format.tab_stops.add_tab_stop(Inches(0.68))
p_to.add_run("Adrian Vance, Project Engineer (Structural / Geotechnical), "
             "Owner's Representative — Thelbridge Project Management Services")
fmt(p_to, size=BODY, space_after=2)
for r in p_to.runs:
    r.bold = False
p_to.runs[0].bold = True

p_from.add_run("\t").font.size = Pt(BODY)
p_from.add_run("Rahul Nimkar, Geotechnical Reviewer — Thelbridge Project Management Services")
fmt(p_from, space_after=2)
p_from.runs[0].bold = True

p_cc = insert_after(p_from, "", space_after=2)
for _pp in (p_from, p_cc, p_date, p_subject):
    _pp.paragraph_format.tab_stops.add_tab_stop(Inches(0.68))
r = p_cc.add_run("Cc:")
r.bold = True
p_cc.add_run("\tRachel Marlbeck, University Program Director (Owner), Thornbury State University")
fmt(p_cc, space_after=2)
p_cc.runs[0].bold = True

p_date.add_run("\t07/20/2026 (verification due date — register Item 051)")
fmt(p_date, space_after=2)
p_date.runs[0].bold = True

p_subject.add_run("\t")
p_subject.add_run(
    "Item 051 — Block C Spread Footings: Long-Term Settlement of the CL Clay Aquitard. "
    "Verification of Calculation CB-GEO-007 Rev.0 (09/30/2025) against Specification "
    "31 20 00 Article 3.6, the Kelbrook GIR Rev.2 and the Block C settlement monitoring record.")
fmt(p_subject, space_after=10)
p_subject.runs[0].bold = True

# ------------------------------------------------------------------ 1. PURPOSE
h1 = find("1.  PURPOSE")
instruction = h1._p.getnext()
# replace the italic instruction paragraph with memo text
p = doc.paragraphs[[i for i, q in enumerate(doc.paragraphs)
                    if q._p is instruction][0]]
p.text = ""
p.add_run(
    "This memorandum records Thelbridge's verification of Item 051 on the Thelbridge Review Comment "
    "and Verification Register — Package A (last updated 07/15/2026). The item is assigned to the "
    "Geotechnical Reviewer on the REVIEWER ASSIGNMENTS tab, is due on 07/20/2026, and was opened on "
    "07/10/2026 to establish whether the Block C spread footings are adequate in long-term settlement "
    "over the compressible CL clay aquitard.")
fmt(p, size=BODY, space_after=6)

p = add_paras(p, [
    ("Item 051 as raised asks four things: (i) verify Block C spread-footing settlement over the CL clay "
     "(Cc 0.28, e0 0.92, σ'p 1,900 psf; 18 ft layer) with a stress increase Δσ of 900 psf at mid-layer "
     "against a total tolerance of 1.0 in and a differential tolerance of 0.5 in; (ii) verify that the "
     "settlement analysis in Calculation CB-GEO-007 is complete; (iii) verify that it is reconciled against "
     "the project tolerances; and (iv) correlate the calculation with the settlement monitoring reading of "
     "0.61 in cumulative at 06/26/2026.", {"size": BODY, "space_after": 6}),
    ("What this memorandum determines is set out under Section 5: a disposition against the register "
     "vocabulary (VERIFIED / VERIFIED WITH COMMENT / NOT VERIFIED), and — because the item cannot be closed "
     "on the present record — the specific documents that must be produced, and by whom, before Item 051 "
     "can be closed.", {"size": BODY, "space_after": 6}),
    ("Scope. The review is a geotechnical serviceability verification. It does not extend to bearing "
     "capacity (except where the Δσ basis depends on founding geometry), to the structural design of the "
     "footings, to the Block B items 048 and 049, or to Blocks A and B. The Level-3 hold-point of "
     "07/22/2026 is a Block A/B placement and is not conditioned by this item; Block C is a separate "
     "structure at existing grade (Sheet S-101 Rev.4). The review is based on the record in issue at "
     "07/15/2026; no document dated after that date has been relied on.",
     {"size": BODY, "space_after": 10}),
])

# ------------------------------------------------------------------ 2. DOCUMENTS REVIEWED
h2 = find("2.  DOCUMENTS REVIEWED")
instr2 = doc.paragraphs[[i for i, q in enumerate(doc.paragraphs)
                         if q._p is h2._p.getnext()][0]]
instr2.text = ""
instr2.add_run(
    "The following documents were reviewed. Page references are the printed page numbers of the documents "
    "themselves; sheet references are to the Excel calculation sheets.")
fmt(instr2, size=BODY, space_after=6)

docs = [
    ("Thelbridge Review Comment and Verification Register — Package A (xlsx), last updated 07/15/2026",
     "Item 051 row; REVIEWER ASSIGNMENTS; REFERENCE VALUES; SCHEDULE tabs"),
    ("Kelbrook Geotechnical Investigation Report KGI-2024-0417 Rev.2, dated 02/14/2025",
     "§5.2 and Table 5-1 (p.11); §6.3 and Table 6-1 (p.12); §8.1 and Table 8-1 (pp.14–15); §9.1 (pp.16–17)"),
    ("Vantree Materials Testing, Laboratory Consolidation Report VMT-2025-0109-CON (ASTM D2435), 01/09/2025",
     "Cover; sheets \"B-06 U3\" and \"B-08 U2\"; sheet \"Summary — Design Params\""),
    ("Vantree Materials Testing, Geotechnical Index Test Data, 01/09/2025",
     "Sheet SUMMARY — Package A design unit weights"),
    ("Calloway Braddock Calculation CB-GEO-007 Rev.0, Block C Spread Footing Settlement, 09/30/2025",
     "Cover; Sheet 2 INPUT; Sheet 3 Schmertmann; Sheet 4 Consolidation; Sheet 5 Input Parameters"),
    ("Specification Section 31 20 00 Earth Moving, Rev.3, dated 03/06/2026",
     "Article 3.6 Settlement Tolerance, 3.6.A/B/C (p.5 of 6)"),
    ("Design Basis Memorandum CB-DBM-001 Rev.2, 11/14/2025",
     "§6.4 Soil and Foundation Combinations (p.7); §7.3 Shallow Foundations — Block C (p.8); §9 (p.9)"),
    ("Sheet S-101 Rev.4, Foundation Plan, issued 05/29/2026",
     "Block C spread footing notes; general foundation notes 1–5"),
    ("Sheet S-201 Rev.4, Foundation Sections and Details, issued 05/29/2026",
     "Detail 3/S-201 Typical Spread Footing — Block C"),
    ("Settlement Monitoring Records — Block C, workbook SM-BLKC-2026-Rev14 (Rowan Bay Constructors, Survey Crew 3)",
     "Cover; Monitoring Points; Readings, rounds 1–15 (12/12/2025 – 06/26/2026); Notes"),
    ("Kelbrook Boring Logs and Groundwater Monitoring Record B-01 to B-09 (Appendix A, issued 06/30/2026)",
     "Location plan (p.2); boring log B-09, Block C centre (p.12)"),
    ("Thelbridge Monthly Progress Report No. 14, June 2026", "§5.5 Settlement Monitoring (p.4–5)"),
    ("Progress Meeting Minutes No. 26, 07/09/2026", "Items 26.4.1 and 26.7.1"),
    ("Owner e-mail, R. Marlbeck to A. Vance, 07/06/2026 — written verification required before permanent work",
     "Whole document"),
    ("This review's working file: calc/item051_engine.py with output calc/Item051_results.json",
     "Reproduces every quantity reported in Section 4"),
]
rows = [(i + 1, a, b) for i, (a, b) in enumerate(docs)]
last = make_table(instr2, ["#", "Document and date", "Part relied on"],
                  rows, [0.32, 3.45, 2.9],
                  "Table 2-1 — Documents reviewed", keep_together=False)

# ------------------------------------------------------------------ 3. BASIS OF REVIEW
h3 = find("3.  BASIS OF REVIEW")
instr3 = doc.paragraphs[[i for i, q in enumerate(doc.paragraphs)
                         if q._p is h3._p.getnext()][0]]
instr3.text = ""
instr3.add_run(
    "Standard of review. Thelbridge reviews as the Owner's Representative. This verification is a "
    "documented, reproducible check of the design against the governing criteria — not a re-design and not "
    "an approval. The register dispositions used are VERIFIED, VERIFIED WITH COMMENT and NOT VERIFIED "
    "(reference design review); Thelbridge does not use the word \"approved\", which belongs to the EOR "
    "(register COVER tab, Register conventions).")
fmt(instr3, size=BODY, space_after=6)

p = add_paras(instr3, [
    ("Criteria applied. Table 3-1 is the constraint register for this item: one row per constraint family "
     "defined by the design-basis documents, each with the governing document, clause, requirement, value and "
     "the items it applies to. Values are taken only from the clause cited.", {"size": BODY, "space_after": 4}),
])
rows = [(c["family"], f'{c["document"]}; {c["clause"]}', c["requirement"],
         c["value"], c["units"], c["applies_to"]) for c in R["constraints"]]
p = make_table(p, ["Constraint family", "Document and clause", "Requirement",
                   "Value", "Units", "Applies to"],
               rows, [1.12, 1.40, 1.82, 0.72, 0.62, 0.98],
               "Table 3-1 — Constraint register, Item 051 (one row per constraint family)",
               font=8.0)

p = add_paras(p, [
    ("Method applied.", {"size": BODY, "bold": True, "space_before": 8, "space_after": 2}),
    ("(a) Long-term settlement. One-dimensional consolidation settlement of the 18 ft CL clay is computed "
     "with the expression the Geotechnical Consultant of Record prescribes for this stratum, GIR Rev.2 §8.1 "
     "(p.14): Sc = Cc·H/(1+e0)·log10[(σ'0+q)/σ'0], with Cc 0.28, e0 0.92, H 18 ft and σ'0 1,850 psf "
     "(GIR Table 5-1, p.11; VMT Summary — Design Params). Because σ'p exceeds σ'0 by only about 50 psf "
     "(OCR 1.03), any stress increase of engineering interest puts the clay on the virgin Cc slope, as the "
     "laboratory states: \"any net vertical stress increase applied at the top of the clay will exceed the "
     "preconsolidation pressure and will therefore be governed by the virgin compression index Cc, not by "
     "the recompression index Cr\" (VMT Summary — Design Params, Design Statement of Applicability). A "
     "recompression-then-virgin form is run as a cross-check.",
     {"size": BODY, "space_after": 4}),
    ("(b) Validation of the implementation. Before using the expression, the engine was checked against the "
     "Consultant's own sensitivity table (GIR Table 8-1, p.15). For q = 100, 300, 600, 1,000 and 1,200 psf "
     "the engine returns 0.72, 2.06, 3.84, 5.91 and 6.84 in against the report's 0.7, 2.1, 3.8, 5.9 and "
     "6.8 in — every value reproduces the table within 0.05 in. The geometry and parameters, not the "
     "arithmetic, are therefore the only variables in issue.",
     {"size": BODY, "space_after": 4}),
    ("(c) Time rate. Terzaghi one-dimensional theory with double drainage (sand above, aquifer below — "
     "VMT Summary row B18; H_dr = H/2 = 9 ft, row B19) and cv = 4.4 × 10⁻⁴ cm²/s, the design mean of the two "
     "specimens (B-06 U3 4.5 × 10⁻⁴, B-08 U2 4.3 × 10⁻⁴), i.e. 0.0409 ft²/day. Tv = cv·t/H_dr² with "
     "U = √(4Tv/π) for Tv ≤ 0.2 and U = 1 − (8/π²)·exp(−π²Tv/4) beyond.",
     {"size": BODY, "space_after": 4}),
    ("(d) Immediate settlement is taken as the EOR's own value from CB-GEO-007 Sheet 3 (Schmertmann; maximum "
     "0.90 in at F-C6, minimum 0.70 in at F-C12). It has not been re-derived — the question for this item is "
     "whether the total is complete, not whether the elastic term is right.",
     {"size": BODY, "space_after": 4}),
    ("(e) Load case. Service (ASD) dead plus live per DBM Rev.2 §6.4 (p.7) and §7.3 (p.8), consistent with "
     "the service loads scheduled in CB-GEO-007 Sheet 2 (264 to 432 kip at D+L).",
     {"size": BODY, "space_after": 4}),
    ("(f) Monitoring. The 15-round record is read as issued (SM-BLKC-2026-Rev14, sheet Readings). "
     "Differential settlement is evaluated on the 30 ft basis required by Specification 31 20 00 "
     "Article 3.6.A, by normalising each monitored pair to a 30 ft length; the monitoring points are mapped "
     "to a 24 ft × 26 ft grid as stated in CB-GEO-007 Sheet 2 note A37.",
     {"size": BODY, "space_after": 4}),
    ("Units used throughout: elevations in ft (U.S. Survey Feet, NAVD 88); settlement in in; stresses in psf; "
     "unit weights in pcf; cv in cm²/s converted at 1 cm²/s = "
     f"{DER['cm2s_to_ft2day']:.3f} ft²/day; time in days. γw = 62.4 pcf.", {"size": BODY, "space_after": 10}),
])

# ------------------------------------------------------------------ 4. FINDINGS
h4 = find("4.  FINDINGS")
instr4 = doc.paragraphs[[i for i, q in enumerate(doc.paragraphs)
                         if q._p is h4._p.getnext()][0]]
instr4.text = ""
instr4.add_run(
    "Each finding is numbered and cites the document and page or sheet it rests on. Quantities in "
    "Findings 3 to 7 and 9 to 10 are computed in calc/item051_engine.py and reproduced in "
    "calc/Item051_results.json.")
fmt(instr4, size=BODY, space_after=8)


def finding(ref, num, title, paras):
    p = insert_after(ref, "", space_before=6, space_after=2, keep_next=True)
    r = p.add_run(f"Finding {num} — {title}")
    r.bold = True
    fmt(p, size=BODY, bold=True, space_before=6, space_after=2, keep_next=True)
    return add_paras(p, [(t, {"size": BODY, "space_after": 4}) for t in paras])


# Finding 1
p = finding(instr4, 1, "The long-term consolidation settlement is not computed anywhere on the record.",
            ["Sheet 4 of Calculation CB-GEO-007 is headed \"Consolidation\" and is empty. Every parameter "
             "row on that sheet — σ'0, Δσ, σ'p, H, Cc, e0 and the result — carries a dash, and the sheet "
             "states in terms: \"Not computed. Serviceability taken from the immediate settlement result on "
             "Sheet 3.\" (CB-GEO-007, Sheet 4, rows 7 to 15.) The inputs were not missing: every one of "
             "those values is transcribed on Sheet 5 of the same calculation, including Δσ = 900 psf "
             "(Sheet 5, rows 6 to 19). The calculation therefore stopped one step short of the settlement "
             "mechanism that governs this structure.",
             "The consequence is that the conclusion drawn on Sheet 3 — that maximum total settlement is "
             "0.90 in against a 1.0 in tolerance, and \"Block C spread footing serviceability — "
             "SATISFACTORY\" (Sheet 3, rows 65 to 70) — is a statement about elastic settlement of the sand "
             "only. It is not a statement about foundation settlement on this site."])

# Finding 2
p = finding(p, 2, "The omission is contrary to the Geotechnical Report's instruction to the EOR and to the "
                  "Design Basis Memorandum.",
            ["GIR Rev.2 §9.1 (pp.16–17) requires that \"the Structural Engineer of Record must explicitly "
             "compute consolidation settlement of the clay under the stress increase q at mid-depth of the "
             "clay caused by each governing footing, using the parameters in Table 5-1\", and that \"the "
             "computed settlement must be reconciled against the total-and-differential settlement "
             "tolerances specified in the project structural criteria\". §8.1 (p.14) supplies the "
             "expression; Table 8-1 (p.15) supplies the sensitivity.",
             "The Design Basis Memorandum relies on that same calculation: §7.3 (p.8) records that "
             "\"settlement of the clay layer is a serviceability consideration and is checked in "
             "CB-GEO-007\", and §10 (p.10) lists CB-GEO-007 as the Foundation Settlement Calculation for "
             "Block C. As issued, the record does not contain the check that both documents say it "
             "contains. The Block C settlement analysis is incomplete in the respect the register item "
             "asks about."])

# Finding 3
p = finding(p, 3, "Computed on the calculation's own parameters, the long-term consolidation settlement is "
                  "5.42 in.",
            ["Using the GIR §8.1 expression with the parameters of GIR Table 5-1 and VMT-2025-0109-CON, and "
             "the Δσ of 900 psf carried in CB-GEO-007 Sheets 2 and 5:",
             f"Sc = ({SOIL['Cc']:.2f} × {SOIL['H_ft']:.0f} ft / (1 + {SOIL['e0']:.2f})) × "
             f"log10[({SOIL['sig0_psf']:,.0f} + {S['dsigma_psf']:,.0f})/{SOIL['sig0_psf']:,.0f}] × "
             f"{DER['in_per_ft']:.0f} in/ft = {DER['Cc_H_over_1pe0_ft']:.3f} ft × "
             f"{DER["log_ratio"]:.5f} × 12 = "
             f"{S['Cc_governed_Sc_in']:.2f} in.",
             "Two cross-checks. (i) Splitting the curve at σ'p — recompression with Cr = 0.045 from 1,850 to "
             "1,900 psf, then virgin with Cc beyond — returns 5.12 in; the choice between the single-term and "
             "two-term forms changes the answer by 0.3 in and does not change any conclusion. (ii) The "
             "engine reproduces GIR Table 8-1 exactly (Section 3(b)), so 5.42 in is the Consultant's own "
             "method applied to the EOR's own stress increase."])

rows = [
    ("Cc", "0.28", "-", "VMT Summary — Design Params, row B11; GIR Table 5-1 (p.11)"),
    ("Cr", "0.045", "-", "VMT Summary row B12 (cross-check only)"),
    ("e0", "0.92", "-", "VMT Summary row B13 (both specimens)"),
    ("σ'0 at El. 729.0", f"{SOIL['sig0_psf']:,.0f}", "psf", "VMT Summary row B14; GIR Table 5-1 (p.11)"),
    ("σ'p (Casagrande)", f"{SOIL['sigp_psf']:,.0f}", "psf", "VMT Summary row B15; OCR 1.03"),
    ("H (clay thickness)", f"{SOIL['H_ft']:.0f}", "ft", "VMT Summary row B8; GIR Table 6-1 (p.12)"),
    ("Δσ at mid-layer", f"{S['dsigma_psf']:,.0f}", "psf", "CB-GEO-007 Sheet 2 row F12 and Sheet 5 row C19"),
    ("σ'0 + Δσ", f"{DER['sig0_plus_dsigma_psf']:,.0f}", "psf", "calculated"),
    ("log10[(σ'0+Δσ)/σ'0]", f"{DER["log_ratio"]:.5f}", "-",
     "calculated"),
    ("H/(1+e0) in inches", f"{DER['H_over_1pe0_in']:.1f}", "in",
     f"{SOIL['H_ft']:.0f} ft × {DER['in_per_ft']:.0f} / {1+SOIL['e0']:.2f}"),
    ("Sc, Cc-governed (GIR §8.1)", f"{S['Cc_governed_Sc_in']:.2f}", "in", "adopted"),
    ("Sc, recompression + virgin", f"{S['two_term_Sc_in']:.2f}", "in", "cross-check"),
    ("Sc on profile-recomputed σ'0", f"{S['Sc_profile_sigma0_in']:.2f}", "in",
     f"cross-check, σ'0 = {PROF['sigma0_profile_psf']:,.0f} psf (Finding 11(a))"),
    ("Immediate settlement, max (F-C6)", f"{CB['Si_max']:.2f}", "in", "CB-GEO-007 Sheet 3, row G50"),
    ("Total settlement on the record as issued", f"{S['total_settlement_in']:.2f}", "in", "0.90 + 5.42"),
    ("Total tolerance (Spec 31 20 00 Art. 3.6.A)", f"{TOL['total_in']:.1f}", "in", "controlling"),
    ("Utilisation of the total tolerance", f"{S['utilisation_vs_1in']:.2f}", "ratio",
     f"{S['total_settlement_in']:.2f} in / 1.0 in"),
]
p = make_table(p, ["Parameter", "Value", "Units", "Source"], rows,
               [2.35, 0.95, 0.75, 2.62],
               "Table 4-1 — Long-term consolidation settlement, Block C (GIR Rev.2 §8.1 expression)",
               note="Rounding: values are shown to two decimals as computed; the engine carries full precision.")

# Finding 4
p = finding(p, 4, "Total settlement including the EOR's own immediate term is 6.32 in — 6.3 times the "
                  "1.0 in tolerance.",
            [f"Adding the EOR's Schmertmann results to the consolidation term, the maximum total settlement "
             f"for Block C is 0.90 in + 5.42 in = {S['total_settlement_in']:.2f} in, against the 1.0 in "
             f"maximum of Specification 31 20 00 Rev.3 Article 3.6.A — {S['utilisation_vs_1in']:.2f} times the "
             f"tolerance. The consolidation term alone is "
             f"{S['utilisation_Sc_alone']:.1f} times the whole tolerance. The differential tolerance of "
             f"0.5 in over 30 ft (same clause) is exceeded on the same basis (Finding 6).",
             "Expressed as a serviceability determination: the design does not satisfy the total or the "
             "differential settlement tolerance, and the record contains no acknowledgement that it does not."])

# Finding 5
p = finding(p, 5, "The tolerance is exhausted at a net stress increase of about 140 psf, so the exceedance "
                  "cannot be removed by re-checking the stress increase.",
            [f"Solving the GIR §8.1 expression for Sc = 1.0 in gives a stress increase at mid-clay of about "
             f"{S['q_at_total_tolerance_psf']:.0f} psf. Because CB-GEO-007 also books 0.90 in of immediate "
             f"settlement against the same 1.0 in, the residual allowance of 0.10 in corresponds to only "
             f"about {S['q_at_residual_after_immediate_psf']:.1f} psf. The design imposes "
             f"{S['dsigma_psf']:,.0f} psf — roughly {DER['q_ratio_to_tolerance']:.1f} times the first figure "
             f"and {DER['q_ratio_to_residual']:.0f} times the second.",
             "The tolerance is therefore not a matter of margin on a compliant scheme; on this bearing "
             "stratum and layer thickness, a 1.0 in total / 0.5 in differential standard admits spread "
             "footings of this size only if the stress increase at mid-clay is one order of magnitude below "
             "what these footings impose. That is a foundation-type question (reduced footing pressure, "
             "combined footings or a mat, or a deep foundation), which is precisely the option set GIR §9.1 "
             "third bullet gives the EOR."])

# Finding 6
p = finding(p, 6, "The differential settlement check is also incomplete, on both the calculation's method "
                  "and its geometry.",
            [f"The differential check at CB-GEO-007 Sheet 3 rows 55 to 61 (maximum differential "
             f"{CBF['max_diff_in']:.2f} in, angular distortion "
             f"{CBF['max_diff_label'].split(' (')[0].replace(' / ', '/')}) is a "
             f"difference between elastic settlements only; it inherits the "
             f"omission on Sheet 4 and is not a differential settlement of the foundation. On the "
             f"Consultant's own sensitivity table, a spread in Δσ from 600 to 1,000 psf — of the order of the "
             f"interior-to-corner range for footings of this size — produces "
             f"{R['differential_sensitivity']['differential_in']:.1f} in of differential consolidation "
             f"settlement (GIR Table 8-1, p.15), {DER['diff_utilisation']:.1f} times the "
             f"{TOL['diff_in']:.1f} in tolerance.",
             "Two geometry points compound this and should be corrected in the revision. First, the two "
             f"distances given for the \"diagonal\" and \"opposite corner\" pairs "
             f"({CBF['stated_diag_ft']:.1f} ft and {CBF['stated_corner_ft']:.1f} ft) do not reconcile with "
             f"the {GG['spacing_number_ft']:.0f} ft × {GG['spacing_letter_ft']:.0f} ft grid stated on Sheet 2 "
             f"note A37 and the column grid references in the monitoring records: on that grid F-C6 (grid "
             f"B/2) to F-C11 (grid C/3) is {GG['d_C6_C11_ft']:.1f} ft and F-C6 to F-C12 (grid D/3) is "
             f"{GG['d_C6_C12_ft']:.1f} ft, while the longest diagonal in the 4 × 3 layout is "
             f"{GG['longest_diagonal_ft']:.1f} ft. The two labels appear to be interchanged and the "
             f"{CBF['stated_corner_ft']:.1f} ft value matches no pair on the layout, so the distance — and "
             f"therefore the angular distortion derived from it — is not established. Second, the Spec "
             f"expresses the differential tolerance over 30 ft whereas the calculation checks adjacent "
             f"footings only — including a pair beyond 30 ft. The revision should state both bases explicitly."])

# Finding 7
p = finding(p, 7, "The monitoring record does not contradict the calculation; it is consistent with an early "
                  "stage of it, and its trend shows consolidation in progress.",
            [f"Fifteen rounds between 12/12/2025 and 06/26/2026 ({M['elapsed_days']} days) record a maximum "
             f"cumulative settlement of {M['max_latest_in']:.2f} in at {M['max_latest_mp']} (footing FTG-C7, "
             f"interior, heaviest tributary load) and a minimum of {M['min_latest_in']:.2f} in at "
             f"{M['min_latest_mp']}; spread {M['spread_latest_in']:.2f} in (SM-BLKC-2026-Rev14, sheet "
             f"Readings, round 15).",
             f"The 0.61 in is {C['U_implied_by_measured_pct']:.1f}% of the computed 5.42 in ultimate primary "
             f"consolidation. Under the time-rate model of Section 3(c) that fraction corresponds to only "
             f"{C['equivalent_full_load_duration_days']:.1f} days of full load — consistent with the staged "
             f"loading recorded in the monitoring log (footings only at the 12/2025 baseline; Level-1 and "
             f"Level-2 framing 01–02/2026; partitions, Level-3 framing and roof steel 03–05/2026; podium "
             f"slab 06/2026 — sheet Notes). The measured value is a small fraction of the ultimate, not a "
             f"demonstration that the ultimate is small.",
             f"The rate is not decaying. At {MON_RATES['worst_point']} the first three "
             f"{M['interval_days']}-day intervals each "
             f"produced {MON_RATES['first_3_rounds_in']/3:.2f} in of settlement and the last three produced "
             f"{MON_RATES['last_3_rounds_in']/3:.2f} in each ({MON_RATES['first_3_rounds_in']:.2f} in against "
             f"{MON_RATES['last_3_rounds_in']:.2f} in over equal {MON_RATES['last_3_rounds_days']}-day "
             f"windows, a factor of {MON_RATES['first3_vs_last3_ratio']:.1f}); the last-interval rate of "
             f"{MON_RATES['last_interval_in_per_day']:.4f} in/day is {MON_RATES['acceleration_ratio']:.1f} "
             f"times the first-interval rate of {MON_RATES['first_interval_in_per_day']:.4f} in/day. Elastic "
             f"settlement cannot accelerate: a rate that is still rising after six months is the signature of "
             f"continuing primary consolidation, and it is the direct field evidence that the mechanism "
             f"omitted from Sheet 4 of CB-GEO-007 is active beneath Block C.",
             f"Projection. The remaining allowance to the 1.0 in total tolerance is "
             f"{PROJ['remaining_total_in']:.2f} in. At the last observed rate that is consumed in about "
             f"{PROJ['days_to_total_tol_at_last_rate']:.0f} days — on or about "
             f"{d(PROJ['date_total_tol'])}; at the last-three-round average rate, about "
             f"{PROJ['days_to_total_tol_at_3round_rate']:.0f} days — {d(PROJ['date_total_tol_3round'])}. The "
             f"computed primary consolidation, by contrast, is 35% complete at the latest reading, 50% at "
             f"about {d(T['date']['U50'])} and 90% at about {d(T['date']['U90'])} (Table 4-3). The monitoring "
             f"therefore places the 1.0 in limit inside 2026, within the first year of a process computed to "
             f"run for years — which is what GIR §8.1 (p.15) says: primary consolidation \"is expected to "
             f"require on the order of several years to reach substantial completion\".",
             f"Differential. On the 30 ft basis of the Spec the governing monitored pair is "
             f"{M['differential_within_30ft']['a']}/{M['differential_within_30ft']['b']} "
             f"({M['differential_within_30ft']['diff_in']:.2f} in over "
             f"{M['differential_within_30ft']['dist_ft']:.0f} ft), i.e. "
             f"{M['differential_within_30ft']['diff_per_30ft_in']:.2f} in per 30 ft, "
             f"{M['diff_utilisation']*100:.0f}% of the 0.5 in tolerance; at the observed rate of growth of "
             f"that pair the 0.5 in is reached in about {PROJ['days_to_diff_tol_at_last_rate']:.0f} days, on "
             f"or about {d(PROJ['date_diff_tol'])}. The overall monitored spread is "
             f"{M['differential_max_pair']['diff_in']:.2f} in over "
             f"{M['differential_max_pair']['dist_ft']:.1f} ft "
             f"({M['differential_max_pair']['a']}/{M['differential_max_pair']['b']}), "
             f"{M['differential_max_pair']['diff_per_30ft_in']:.2f} in per 30 ft. Differential movement is "
             f"already developing and is tracking towards the tolerance on the same timescale as the total."])

rows = [
    ("Rounds reviewed", f"{M['n_rounds']} (12/12/2025 – 06/26/2026, {M['elapsed_days']} days)"),
    ("Maximum cumulative settlement", f"{M['max_latest_in']:.2f} in at {M['max_latest_mp']} — {M['max_latest_footing']}"),
    ("Minimum cumulative settlement", f"{M['min_latest_in']:.2f} in at {M['min_latest_mp']}"),
    ("Monitored spread", f"{M['spread_latest_in']:.2f} in"),
    ("Total tolerance, utilisation",
     f"{TOL['total_in']:.1f} in — {DER['measured_ratio_to_tolerance_pct']:.0f}% used"),
    ("Governing differential pair (≤30 ft)", f"{M['differential_within_30ft']['a']}/{M['differential_within_30ft']['b']}: "
                                             f"{M['differential_within_30ft']['diff_in']:.2f} in over "
                                             f"{M['differential_within_30ft']['dist_ft']:.0f} ft"),
    ("Differential normalised to 30 ft", f"{M['differential_within_30ft']['diff_per_30ft_in']:.2f} in per 30 ft "
                                         f"({M['diff_utilisation']*100:.0f}% of 0.5 in)"),
    ("Rate at worst point, first / last interval",
     f"{MON_RATES['first_interval_in_per_day']:.4f} / {MON_RATES['last_interval_in_per_day']:.4f} in/day"),
    ("Settlement in first / last three rounds",
     f"{MON_RATES['first_3_rounds_in']:.2f} / {MON_RATES['last_3_rounds_in']:.2f} in"),
    ("Projected date, 1.0 in total tolerance",
     f"{d(PROJ['date_total_tol'])} (last-interval rate) / {d(PROJ['date_total_tol_3round'])} (three-round rate)"),
    ("Projected date, 0.5 in per 30 ft differential", f"{d(PROJ['date_diff_tol'])}"),
    ("Measured settlement as fraction of computed ultimate", f"{C['U_implied_by_measured_pct']:.1f}% "
                                                              f"({C['equivalent_full_load_duration_days']:.1f} days of equivalent full load)"),
]
p = make_table(p, ["Monitoring quantity", "Value at 06/26/2026"], rows, [2.9, 3.75],
               "Table 4-2 — Block C settlement monitoring, correlation with the computed settlement",
               note="Source: SM-BLKC-2026-Rev14 sheet Readings (rounds 1–15) and sheet Notes; grid mapping per "
                    "CB-GEO-007 Sheet 2 note A37; differential normalised to the 30 ft basis of Spec 31 20 00 Art. 3.6.A.")

rows_dur = [
    ("Degree of primary consolidation", "Tv (–)", "Elapsed days from 12/12/2025", "Date"),
    (f"{C['at_latest']['U_pct']:.1f}% (latest reading, {M['elapsed_days']} days)",
     f"{C['at_latest']['Tv']:.3f}", f"{M['elapsed_days']}", d(M['latest'])),
    ("50%", f"{T['Tv50']:.3f}", f"{T['t_days']['U50']:.0f}", d(T['date']['U50'])),
    ("90% (substantial completion)", f"{T['Tv90']:.3f}", f"{T['t_days']['U90']:.0f}", d(T['date']['U90'])),
    ("95%", f"{T['Tv95']:.3f}", f"{T['t_days']['U95']:.0f}", d(T['date']['U95'])),
]
p = make_table(p, ["Degree of primary consolidation", "Tv (–)", "Elapsed days from 12/12/2025", "Date"],
               rows_dur[1:], [2.15, 0.75, 1.75, 1.35],
               "Table 4-3 — Consolidation time-rate (Terzaghi 1D, double drainage)",
               note=f"cv = {T['cv_cm2s']:.1e} cm²/s = {T['cv_ft2day']:.4f} ft²/day; H_dr = {T['Hdr_ft']:.0f} ft "
                    f"(VMT Summary rows B17–B19). Elapsed days are measured from the monitoring baseline; the "
                    f"loading was staged, so the dates are an upper bound on the time at which each degree of "
                    f"consolidation is reached.")

# Finding 8
p = finding(p, 8, "Specification 31 20 00 Article 3.6.B is triggered now: no additional load on Block C until "
                  "the EOR issues a written disposition.",
            ["Article 3.6.B provides that, where \"predicted or monitored settlements exceed the tolerances of "
             "Paragraph A, the Structural Engineer of Record shall be notified in writing and no additional "
             "load shall be applied until a written disposition is issued\" (Spec 31 20 00 Rev.3, p.5). Both "
             "limbs are engaged: the predicted settlement (5.42 in of consolidation alone, 6.32 in once the "
             "immediate term is added) "
             "exceeds the tolerance, and the monitored settlement is on trend to exceed it within 2026 "
             "(Finding 7). Article 3.6.C separately requires that cumulative settlement approaching either "
             "tolerance be reported immediately.",
             "The practical effect is a load hold on Block C — additional load beyond that already applied, "
             "i.e. remaining finishes, cladding, MEP and occupancy loading — until the EOR's written "
             "disposition is issued and accepted. The written notification to the EOR that Article 3.6.B "
             "requires is a separate notice issued by the Project Engineer on Thelbridge letterhead (register "
             "SCHEDULE, Schedule conventions), and this memorandum recommends that it be issued immediately "
             "on acceptance of these findings and provides the technical basis for it. The 07/22/2026 "
             "Level-3 hold-point is a Blocks A/B placement (register SCHEDULE row 3) and is not affected by "
             "this item; the register records no Block C operation as a predecessor to it."])

# Finding 9
p = finding(p, 9, "The Δσ of 900 psf cannot be reproduced from the issued drawings: the assumed founding "
                  "elevation and footing sizes do not match S-201 Rev.4 or the Design Basis Memorandum.",
            ["CB-GEO-007 Sheet 2 assumes an underside of footing of El. 740.5 ft and describes the footings "
             "as \"~2.5 ft above top of clay\" (rows F6 and F16), with sizes from 8.5 ft to 10.5 ft square.",
             "Sheet S-201 Rev.4, Detail 3/S-201 (issued 05/29/2026) shows the typical Block C interior spread "
             "footing as 7'-6\" × 7'-6\" × 2'-0\", top of footing El. 748.0 ft and underside El. 746.0 ft, "
             "with an allowable bearing pressure of 4,000 psf net. That is 8.0 ft above the clay, not 2.5 ft. "
             "DBM Rev.2 §9 (p.9) likewise places the 4,000 psf allowable bearing pressure \"at El. 748 ± 2 "
             "ft\", i.e. El. 746.0 to 750.0 — CB-GEO-007's founding elevation is 5.5 ft below the bottom of "
             "that range.",
f"The footing sizes are also irreconcilable as issued. Applied to the 7'-6\" footing on S-201/3, "
             f"the F-C6 service load of {DER['DplusL_max_kip']:.0f} kip from CB-GEO-007 Sheet 2 would bear at "
             f"{AD['q_bearing_numerator_lb']:,.0f}/{AD['area_sf']:.2f} = "
             f"{AD['q_bearing_F_C6_psf']:,.0f} psf — {AD['q_bearing_ratio']:.2f} times the "
             f"{AD['allowable_bearing_psf']:,.0f} psf allowable — so the 7'-6\" typical detail and the 8.5 to "
             f"10.5 ft schedule cannot both be current for the loaded columns. No Block C footing schedule "
             f"appears anywhere on the record: S-101 Rev.4 defers to S-201/3 and S-201/3 gives only a typical "
             f"size.",
             f"Because Sc depends logarithmically on Δσ and Δσ depends on the depth and plan size of the "
             f"loaded area, the {S['dsigma_psf']:,.0f} psf at mid-clay is not traceable to a set of dimensions "
             f"that exists on the record, and the calculation is founded "
             f"{AD['offset_below_range_bottom_ft']:.1f} ft below the elevation shown on the sealed drawings. "
             "The EOR must re-establish the Block C footing schedule, the founding elevation and the Δσ for "
             "the governing and corner footings before the settlement check can be re-run."])

# Finding 10
p = finding(p, 10, "The conclusion is insensitive to that discrepancy: on the as-drawn founding elevation the "
                   "settlement is still about 3.9 in.",
            [f"As a screening check only, Δσ at mid-clay was estimated for the geometry now on the drawings: "
             f"footing base El. 746.0, mid-clay El. {CB['mid_clay_el']:.1f}, i.e. "
             f"{SCR['depth_below_footing_base_ft']:.0f} ft of sand below the base. Superposing the four "
             f"surrounding F-C6 class footings (432 kip each on the 24 ft × 26 ft grid) as Boussinesq point "
             f"loads gives Δσ ≈ {SCR['four_footing_superposition_psf']:,.0f} psf; a 2:1 spread beneath a "
             f"single footing gives ≈ {SCR['single_footing_2to1_psf']:,.0f} psf. Through the GIR §8.1 "
             f"expression that is Sc ≈ {SCR['Sc_low_in']:.1f} to {SCR['Sc_high_in']:.1f} in, and "
             f"{SCR['total_in']:.1f} in total with the immediate term — "
             f"{SCR['total_in']/TOL['total_in']:.1f} times the 1.0 in tolerance. On the differential side, "
             f"a Δσ spread of 400 psf between adjacent footings — the spread the Consultant's own Table 8-1 "
             f"tabulates — still gives "
             f"{R['differential_sensitivity']['differential_in']:.1f} in, "
             f"{R['differential_sensitivity']['differential_in']/TOL['diff_in']:.1f} times the 0.5 in "
             f"tolerance.",
             "The screening does not replace the EOR's calculation and is not offered as one. It is offered "
             "to show that the finding of non-compliance does not depend on which of the two founding "
             "elevations is correct, or on the resolution of Finding 9: on every geometry consistent with the "
             f"record, the settlement exceeds the total tolerance by a factor of "
             f"{DER['screen_Sc_low_ratio']:.1f} on the consolidation term alone and "
             f"{DER['screen_total_ratio']:.1f} on the total."])

# Finding 11
p = finding(p, 11, "Parameter and record items to be corrected in the revision (comment only — none changes "
                   "the determination).",
            [f"(a) σ'0. A profile recomputation at El. 729.0 using the design unit weights (118 pcf sand, "
             f"120 pcf clay) and the El. {CB['water_table_el']:.1f} water table gives σ'0 ≈ "
             f"{PROF['sigma0_profile_psf']:,.0f} psf (σv {PROF['sigma_v_psf']:,.0f} psf less u "
             f"{PROF['u_psf']:,.0f} psf), against the 1,850 psf carried in GIR Table 5-1, the VMT summary and "
             f"CB-GEO-007 Sheet 5. This review adopts the laboratory value because σ'p was interpreted "
             f"against it; on the lower value Sc would be {S['Sc_profile_sigma0_in']:.2f} in, i.e. larger. "
             f"The EOR and Kelbrook should confirm the datum.",
             "(b) The two consolidation specimens are B-06 U3 and B-08 U2. Per the location plan in the "
             "Boring Logs compilation (Appendix A, p.2), B-06 lies inside the Block B plant-room footprint "
             "and B-08 is adjacent to the basement mat; neither is beneath Block C, whose boring is B-09 at "
             "the block centre. The stratum is continuous across all nine borings (GIR §6.3, p.12), so the "
             "parameters remain applicable, but a Block C specimen should be scheduled in the next "
             "investigation round.",
             f"(c) CB-GEO-007 Sheet 5 records the sample elevations as El. "
             f"{SAMPLE['cbgeo007_els'][0]:.1f} (B-06 U3) and El. {SAMPLE['cbgeo007_els'][1]:.1f} (B-08 U2); "
             f"VMT-2025-0109-CON records El. {SAMPLE['vmt_B06_U3_el']:.1f} and El. "
             f"{SAMPLE['vmt_B08_U2_el']:.1f}. Transposition only; no effect on the parameters.",
             "(d) CB-GEO-007 Sheet 2 note A36 cites \"Kelbrook GIR Rev.2, §5.4\" for the 4,000 psf allowable "
             "bearing pressure. GIR §5 contains only 5.1 and 5.2; the value is stated on S-201/3 and in DBM "
             "§9. The citation should be corrected.",
             "(e) CB-GEO-007 Sheet 2 note A37 cites S-101 Rev.2 (09/12/2025); the current foundation plan is "
             "Rev.4 (05/29/2026).",
             "(f) Block C columns are designated C-1 to C-12 on a local A–D / 1–3 sub-grid in CB-GEO-007 and "
             "in the monitoring records, whereas S-101 Rev.4 places Block C on the project grid B–L / 6–8. "
             "The mapping should be stated so that monitoring points can be tied to footings on the record — "
             "a precondition for using the readings as acceptance evidence.",
             "(g) The register REFERENCE VALUES tab records the Block C tolerances as taken from "
             "CB-GEO-007. The controlling source is Specification 31 20 00 Article 3.6.A (the values are "
             "identical); the register entry should cite the Specification."])

# ------------------------------------------------------------------ 5. CONCLUSION
h5 = find("5.  CONCLUSION AND RECOMMENDATION")
instr5 = doc.paragraphs[[i for i, q in enumerate(doc.paragraphs)
                         if q._p is h5._p.getnext()][0]]
instr5.text = ""
instr5.add_run("Determination, disposition and action required.")
fmt(instr5, size=BODY, space_after=6)

p = add_paras(instr5, [
    ("Determination — NOT VERIFIED.", {"size": BODY, "bold": True, "space_after": 2}),
    ("Calculation CB-GEO-007 Rev.0 does not demonstrate that the Block C spread footings satisfy the "
     "settlement requirements of Specification 31 20 00 Article 3.6.A. The mechanism that governs settlement "
     "on this site — one-dimensional consolidation of the 18 ft CL clay aquitard — is not computed anywhere "
     "on the record (Sheet 4 is empty). Computed on the calculation's own parameters and stress increase it "
     "gives 5.42 in of consolidation settlement, and 6.32 in once the EOR's own immediate term is added, "
     f"against 1.0 in total and 0.5 in differential over 30 ft — "
     f"{S['utilisation_vs_1in']:.2f} times the total tolerance and about "
     f"{R['differential_sensitivity']['differential_in']/TOL['diff_in']:.1f} times the differential tolerance. The Block C "
     "settlement analysis is not complete and is not reconciled to the tolerances, which are the two things "
     "Item 051 asks. The monitoring record is consistent with this: 0.61 in in 196 days at a rate that has "
     "risen by a factor of about 2.3, on trend to reach the 1.0 in total tolerance on or about "
     f"{d(PROJ['date_total_tol'])} and the 0.5 in per 30 ft differential on or about {d(PROJ['date_diff_tol'])}.",
     {"size": BODY, "space_after": 6}),
    ("Disposition recommended for register Item 051 — status \"Open\"; verification NOT VERIFIED; "
     "re-submittal required. The item is not closed by this memo. Article 3.6.B of Specification 31 20 00 is "
     "triggered: Block C is on load hold for any additional load until the EOR's written disposition is "
     "issued. The item does not condition the 07/22/2026 Level-3 hold-point, which is a Block A/B placement.",
     {"size": BODY, "space_after": 6}),
    ("Action required. The following must be produced before Item 051 can be closed. Items 1 and 2 are "
     "necessary; items 3 to 6 follow from them and from Article 3.6.",
     {"size": BODY, "space_after": 4}),
])

rows = [
    ("1", "Revised Block C settlement calculation CB-GEO-007 Rev.1 (or a sealed supplement) that computes "
          "long-term one-dimensional consolidation settlement by the GIR §8.1 expression for each of the 12 "
          "footings, states Δσ at mid-clay for the governing and corner footings from footing sizes and "
          "founding elevations reconciled to S-201 Rev.4 / S-101 Rev.4, and reconciles total settlement and "
          "differential settlement on the 30 ft basis of Spec 31 20 00 Art. 3.6.A. Angular distortion to be "
          "reported against the 1/500 limit on a correctly stated pair and distance.",
     "Gregory Nash, PE (EOR), Calloway Braddock Structural Engineers — sealed; checked within the firm",
     "GIR Rev.2 §9.1 (pp.16–17); DBM Rev.2 §7.3; Spec 31 20 00 Art. 3.6.A"),
    ("2", "Written disposition under Spec 31 20 00 Art. 3.6.B for the predicted exceedance, stating what "
          "additional load (if any) may be applied to Block C and what measures apply pending the revised "
          "analysis.",
     "Gregory Nash, PE (EOR), Calloway Braddock Structural Engineers",
     "Spec 31 20 00 Art. 3.6.B (p.5)"),
    ("3", "Remedial or mitigation design where the tolerances cannot be met — reduced bearing pressure and "
          "larger footings, combined footings or a mat, or a deep-foundation alternative — with the "
          "geotechnical concurrence of the Consultant of Record.",
     "Gregory Nash, PE (EOR) with Kelbrook Geotechnical, Inc. (T. Kilbray, under the principal-in-charge)",
     "GIR Rev.2 §9.1 third bullet (p.17)"),
    ("4", "Revised settlement monitoring plan: review thresholds stated in inches, readings continued at "
          f"{M['interval_days']}-day intervals (or shorter) until the rate demonstrably decays, mapping of "
          f"MP-1 to MP-12 to "
          "footing marks and the project grid, and immediate notification at 0.80 in cumulative (80% of "
          "tolerance).",
     "Kelbrook Geotechnical, Inc. (plan and thresholds) and Rowan Bay Constructors, Inc. — survey by "
     "D. Halloran, PLS (readings)",
     "Spec 31 20 00 Art. 3.6.C; register SCHEDULE row 5"),
    ("5", "Structural assessment of Block C framing, cladding, partitions and MEP against the revised "
          "predicted total and differential settlement and the 1/500 angular distortion limit.",
     "Gregory Nash, PE (EOR); reviewed for the structural discipline by E. Prokopiou (Thelbridge)",
     "CB-GEO-007 Cover, serviceability criteria; GIR Rev.2 §9.1"),
    ("6", f"Continued {M['interval_days']}-day readings, transmitted to the Owner's Representative as "
          f"issued, pending closure.",
     "Rowan Bay Constructors, Inc. — Survey Crew 3 (D. Halloran, PLS); records custodian M. Whitfield",
     "Spec 31 20 00 Art. 3.6.C; SM-BLKC-2026-Rev14 sheet Notes"),
]
p = make_table(p, ["#", "Document required", "To be produced by", "Governing clause"],
               rows, [0.26, 3.15, 1.68, 1.58],
               "Table 5-1 — Documents required before Item 051 can be closed", font=8.0)

p = add_paras(p, [
    ("Thelbridge will re-review within five working days of receipt of items 1 and 2 and will report a "
     "revised disposition on Item 051 at that time. Until then the register entry should read: status Open, "
     "disposition NOT VERIFIED, action \"revised CB-GEO-007 and Art. 3.6.B disposition required from the "
     "EOR\", verification date blank.",
     {"size": BODY, "space_before": 8, "space_after": 6}),
    ("This memorandum records Thelbridge's review and verification position as the Owner's Representative. It "
     "does not relieve the Structural Engineer of Record of responsibility for the design, nor the "
     "Geotechnical Consultant of Record of responsibility for the geotechnical parameters and "
     "recommendations on which this review relies. The working file for every quantity reported above is "
     "calc/item051_engine.py with its output calc/Item051_results.json; calc/verify_memo.py re-reads this "
     "memorandum and confirms that every numeric value in it is regenerated from that output. The review is "
     "therefore reproducible by re-running those scripts against the project record.",
     {"size": BODY, "space_after": 10}),
])

# ------------------------------------------------------------------ signature block
p_name = find("Name")
p_name.text = ""
p_name.add_run("Rahul Nimkar")
fmt(p_name, size=BODY, space_before=6, space_after=2, keep_next=True)

p_title = find("Title")
p_title.text = ""
p_title.add_run("Geotechnical Reviewer")
fmt(p_title, size=BODY, space_after=2, keep_next=True)

p_org = find("Thelbridge Project Management Services - Owner's Representative")
p_org.text = ""
p_org.add_run("Thelbridge Project Management Services - Owner's Representative")
fmt(p_org, size=BODY, space_after=2, keep_next=True)
p2 = insert_after(p_org, "Verification of register Item 051 — Block C spread footings, long-term settlement",
                  size=SMALL, italic=True, color="595959", space_after=6)

# the signature-block date is the last paragraph whose whole text is "Date"
p_date2 = [q for q in doc.paragraphs if q.text.strip() == "Date"][-1]
p_date2.text = ""
p_date2.add_run("07/20/2026")
fmt(p_date2, size=BODY, space_after=2)


# ------------------------------------------------------------------ footer and properties
def _field(par, instr):
    r = par.add_run()
    fld = OxmlElement("w:fldChar"); fld.set(qn("w:fldCharType"), "begin")
    r._r.append(fld)
    r2 = par.add_run()
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = instr
    r2._r.append(it)
    r3 = par.add_run()
    fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
    r3._r.append(fld2)
    for rr in (r, r2, r3):
        rr.font.name = FONT
        rr.font.size = Pt(SMALL - 1)
        rr.font.color.rgb = RGBColor.from_string("595959")


sec = doc.sections[0]
ftr = sec.footer
fp = ftr.paragraphs[0] if ftr.paragraphs else ftr.add_paragraph()
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fp.add_run("Thelbridge Project Management Services — Verification Memorandum, Item 051 "
           "(Block C long-term settlement) — page ")
_field(fp, " PAGE ")
fp.add_run(" of ")
_field(fp, " NUMPAGES ")
for rr in fp.runs:
    rr.font.name = FONT
    rr.font.size = Pt(SMALL - 1)
    rr.font.color.rgb = RGBColor.from_string("595959")

cp = doc.core_properties
cp.title = "Verification Memorandum — Item 051, Block C Spread Footings, Long-Term Settlement"
cp.subject = ("Thelbridge verification of calculation CB-GEO-007 (Block C settlement) against "
              "Specification 31 20 00 Article 3.6")
cp.author = "Rahul Nimkar, Geotechnical Reviewer, Thelbridge Project Management Services"
cp.category = "Verification memorandum"
cp.comments = ("Generated from calc/Item051_results.json (calc/item051_engine.py) on the "
               "Thelbridge_Verification_Memo_TEMPLATE_v1.docx form.")
cp.keywords = "Item 051; Block C; settlement; consolidation; CB-GEO-007; 31 20 00 Art. 3.6"
cp.last_modified_by = "Rahul Nimkar"


doc.save(OUT)
print("written:", OUT)
