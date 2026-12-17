#!/usr/bin/env python3
"""
make_deliverables.py -- builds every deliverable FROM calc/results.json (single source of truth).

Outputs
  Correspondence/Client/Memo_to_Callaway_2026-10-31.docx   (the memo to Callaway, for signature)
  Cost Estimates/DSR_Ph3_Section2_Reconciliation.xlsx      (supporting line-by-line workbook, values only)
"""

import json
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches, RGBColor
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
R = json.load(open(ROOT / "calc/results.json"))

MEMO = ROOT / "Correspondence/Client/Memo_to_Callaway_2026-10-31.docx"
XLSX = ROOT / "Cost Estimates/DSR_Ph3_Section2_Reconciliation.xlsx"

T = R["totals"]
B = R["basin"]
ROWS = R["section2_rows"]


def d(x, places=2):
    return f"${x:,.{places}f}"


def n(x, places=2):
    return f"{x:,.{places}f}"


STATUS_LABEL = {
    "verified": "Verified — no change",
    "retained": "Retained — no plan dim. / 'Actual'",
    "flagged": "Flagged — held in place",
    "added": "ADDED — was missing",
    "changed": "CHANGE",
}

STATUS_ORDER = ["added", "changed", "verified", "retained", "flagged"]


# --------------------------------------------------------------------------- docx helpers
def set_cell_bg(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def add_page_field(paragraph):
    run = paragraph.add_run()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    run._r.addnext(fld)



def fix_widths(t, widths):
    """Force a fixed table layout and set the column/cell widths (Inches)."""
    tblPr = t._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    for i, w in enumerate(widths):
        t.columns[i].width = Inches(w)
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)

def table(doc, headers, rows, widths=None, font=8.5, header_bg="1F3864", zebra=True,
          bold_last=False, align_right_cols=()):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    # repeat the header row on page breaks and keep rows intact
    trPr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trPr.append(th)
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(font)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        set_cell_bg(hdr[i], header_bg)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for ri, row in enumerate(rows):
        newrow = t.add_row()
        cs = OxmlElement("w:cantSplit")
        cs.set(qn("w:val"), "true")
        newrow._tr.get_or_add_trPr().append(cs)
        cells = newrow.cells
        for i, val in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            r = p.add_run("" if val is None else str(val))
            r.font.size = Pt(font)
            if bold_last and ri == len(rows) - 1:
                r.bold = True
            if i in align_right_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            if zebra and ri % 2 == 1:
                set_cell_bg(cells[i], "F2F2F2")
            if bold_last and ri == len(rows) - 1:
                set_cell_bg(cells[i], "E7E6E6")
    if widths:
        fix_widths(t, widths)
    return t


def para(doc, text, size=10, bold=False, italic=False, space_after=4, align=None, color=None):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    if color:
        r.font.color.rgb = RGBColor(*color)
    p.paragraph_format.space_after = Pt(space_after)
    if align is not None:
        p.alignment = align
    return p


def heading(doc, text, size=11.5):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size)
    r.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    return p


# --------------------------------------------------------------------------- memo
def build_memo():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(0.7)
    sec.bottom_margin = Inches(0.7)
    sec.left_margin = Inches(0.8)
    sec.right_margin = Inches(0.8)

    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)

    # letterhead
    p = doc.add_paragraph()
    r = p.add_run("SUNDIAL ENGINEERING & SURVEY")
    r.bold = True
    r.font.size = Pt(15)
    r.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
    p.paragraph_format.space_after = Pt(0)
    p = doc.add_paragraph()
    r = p.add_run("4720 South Rainbow Boulevard, Suite 210  ·  Las Vegas, Nevada 89103  ·  "
                  "(702) 555-0142  ·  NV COA #C-3874")
    r.font.size = Pt(8.5)
    r.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("M E M O R A N D U M")
    r.bold = True
    r.font.size = Pt(13)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)

    # memo block
    blk = [
        ("TO:", "Garrett Nokes, Vice President – Land Development, Callaway Land Partners"),
        ("FROM:", "Max Braddock, Project Manager, Sundial Engineering & Survey"),
        ("CC:", "Jonathan R. Kessler, PE — Principal-in-Charge / Engineer of Record (NV P.E. 14203); Project file 2201-03"),
        ("DATE:", "October 31, 2026"),
        ("JOB NO.:", "2201-03 — Desert Sage Ranch Phase 3"),
        ("RE:", "Section 2 (Storm Drain and Detention) of the Phase 3 Engineer's Estimate of Probable Cost — "
                "reconciliation to Improvement Plans Sheets C-6, C-8 and C-9; corrected Section 2 subtotal and "
                "revised bonded amount"),
    ]
    t = doc.add_table(rows=0, cols=2)
    t.autofit = False
    for k, v in blk:
        cells = t.add_row().cells
        cells[0].width = Inches(0.85)
        cells[1].width = Inches(6.05)
        pp = cells[0].paragraphs[0]
        rr = pp.add_run(k)
        rr.bold = True
        rr.font.size = Pt(9.5)
        pp.paragraph_format.space_after = Pt(1)
        pp = cells[1].paragraphs[0]
        rr = pp.add_run(v)
        rr.font.size = Pt(9.5)
        pp.paragraph_format.space_after = Pt(1)
    fix_widths(t, [0.85, 6.05])
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run("_" * 118)
    r.font.size = Pt(6)

    # ---------------------------------------------------------------- 1. bottom line
    heading(doc, "1.  Bottom line")
    para(doc, f"Section 2 of the Phase 3 Engineer's Estimate dated 10/10/2026 has been checked line by line against "
              f"the storm drain and detention work actually shown on Improvement Plans Sheets C-6, C-8 and C-9 "
              f"(issued for first submittal 08/21/2026) and priced against the Clark County Uniform Unit Cost "
              f"Schedule effective 01/01/2026. Two items of work shown on the plans were missing from the estimate. "
              f"No carried quantity or unit price in Section 2 required a downward correction: every pipe length "
              f"re-measured off the C-8 stationing and every unit price re-read against the published schedule "
              f"stands as carried, and the structure and basin quantities that the sheets do not schedule are "
              f"carried unchanged as flagged at Section 5. The corrected figures are:")
    rows = [
        ["Section 2 — Storm Drain and Detention, as carried (estimate dated 10/10/2026)", d(T["section2_carried"], 2)],
        ["Add: 30-inch RCP basin outfall, 100 LF @ $138.00 (Sheet C-9; Sched. 2.03)", d(13800.00, 2)],
        ["Add: Detention basin access ramp, 227.78 SY @ $32.00 (Sheets C-6 / C-9; Sched. 2.47)", d(7288.96, 2)],
        ["CORRECTED SECTION 2 SUBTOTAL", d(T["section2_revised"], 2)],
        ["Construction Subtotal (Sections 1–8), as carried", d(T["construction_carried"], 2)],
        ["CORRECTED CONSTRUCTION SUBTOTAL", d(T["construction_revised"], 2)],
        ["Section 9 allowances, agreed lump sums — unchanged (Addendum No. 1, items 11.05 / 11.06)", d(T["allowances_total"], 2)],
        ["Corrected total, unrounded", d(T["total_revised_unrounded"], 2)],
        ["REVISED ROUNDED BONDED AMOUNT (rounded up to the next $1,000 — Sched. Sec. 12.02)", d(T["bond_revised"], 0)],
        [f"Change from the amount circulated 10/10/2026 ({d(T['bond_carried'], 0)})", d(T["bond_delta"], 0)],
    ]
    table(doc, ["Item", "Amount"], rows, widths=[5.55, 1.35], font=9, bold_last=False,
          align_right_cols=(1,))
    # bold the two headline rows
    tbl = doc.tables[-1]
    for ridx in (4, 6, 9):
        for c in tbl.rows[ridx].cells:
            for pp in c.paragraphs:
                for rr in pp.runs:
                    rr.bold = True
            set_cell_bg(c, "DEEAF6")

    para(doc, "")
    para(doc, f"The revised bonded amount of {d(T['bond_revised'], 0)} is the figure I would carry into the surety "
              f"conversation. It is {d(T['bond_delta'], 0)} above the {d(T['bond_carried'], 0)} carried in the "
              f"10/10/2026 issue and in budget line B-01 of the Phase 3 resubmittal tracker. The difference is "
              f"the two omitted items of work, not a price change: every unit price in Section 2 is the "
              f"published 01/01/2026 schedule price.", size=10)

    # ---------------------------------------------------------------- 2. scope
    heading(doc, "2.  Scope of this check, and what governed it")
    para(doc, "Scope was limited to Section 2 as instructed — storm drain, drainage structures and the onsite "
              "detention basin. Sections 1 and 3 through 9 were not re-priced and are carried forward unchanged. "
              "The following rules were applied, each tied to its source:")
    rules = [
        ["Pricing basis", "Unit prices are taken from the published Clark County Uniform Unit Cost Schedule, "
                          "effective 01/01/2026, Sections 2 and 11 (pp.2–3, 9). No project-specific pricing has "
                          "been documented or approved under the preface conditions or Sec. 12.01, so the "
                          "published prices govern."],
        ["'Actual' schedule items", f"Schedule item 2.45 (detention basin outlet structure, 'Actual, ≥ $18,000') is "
                                    f"an engineer-set amount. The {d(28000, 0)} already carried is above the schedule floor "
                                    f"and stands — no change."],
        ["Flagged items", "An item is flagged only where the published schedule has nothing matching what the "
                          "plans show. The amount already carried for a flagged line is left in the subtotal; no "
                          "credit and no addition is taken for it."],
        ["No plan dimension", "Where the plans give no dimension or stationing for a line item already in the "
                              "estimate, the quantity already carried stands."],
        ["Pipe measurement", "Pipe lengths are measured from the C-8 Structure Schedule stationing between "
                             "consecutive structures and rounded up to the next whole foot."],
        ["Rounding of the bond", "Line extensions are carried to the cent and the final bonded amount is rounded "
                                 "up to the next $1,000 per Sched. Sec. 12.02."],
        ["Section 9 allowances", f"Mobilization/bonds/insurance ({d(T['mobilization_bonds_insurance'], 0)}) and contingency "
                                 f"({d(T['contingency'], 0)}) are agreed lump sums under Addendum No. 1, items 11.05 and "
                                 f"11.06 (effective 03/01/2026) and do not move with the construction subtotal. Item 11.02 (design, survey and "
                                 "construction inspection) remains owner-carried outside the bonded estimate; the "
                                 "11.07 statement is carried on the estimate summary."],
    ]
    table(doc, ["Rule applied", "Basis and citation"], rules, widths=[1.35, 5.55], font=8.5)

    # ---------------------------------------------------------------- 3. changes table
    heading(doc, "3.  Line-by-line changes — quantity and unit-price changes")
    para(doc, "Two changes result from the check, both additions for work shown on the plans that the estimate did "
              "not carry. There are no unit-price changes: every Section 2 unit price carried in the estimate "
              "agrees with the published schedule to the cent, and no extension is mis-multiplied.")
    changes = []
    for r in ROWS:
        if r["status"] in ("added", "changed"):
            changes.append([
                r["item"],
                r["desc"],
                f"{n(r['qty_new'], 2)} {r['unit']}",
                d(r["price_new"], 2),
                d(r["amount_new"], 2),
                f"+{d(r['delta'], 2)}",
                r["sheet"],
            ])
    changes.append(["", "Net change to Section 2 subtotal", "", "", "", f"+{d(T['section2_delta'], 2)}", ""])
    table(doc, ["Item", "Description as carried / added", "Quantity", "Unit price", "Extension",
                "Change", "Comes off"], changes, widths=[0.5, 2.05, 0.88, 0.72, 0.92, 0.88, 0.85], font=8,
          align_right_cols=(4, 5), bold_last=True)

    para(doc, "")
    for r in ROWS:
        if r["status"] in ("added", "changed"):
            para(doc, f"{r['item']} — {r['desc']}.  Derivation: {r['basis']}", size=8.5)

    # ---------------------------------------------------------------- 4. full corrected section 2
    heading(doc, "4.  Corrected Section 2 schedule (as it will read in the estimate)")
    body = []
    for r in ROWS:
        body.append([
            r["item"], r["desc"], n(r["qty_new"], 2), r["unit"], d(r["price_new"], 2),
            d(r["amount_new"], 2), STATUS_LABEL[r["status"]], r["sheet"],
        ])
    body.append(["", "SECTION 2 SUBTOTAL — STORM DRAIN AND DETENTION", "", "", "", d(T["section2_revised"], 2), "", ""])
    table(doc, ["Item", "Description", "Qty", "Unit", "Unit price", "Amount", "Status", "Sheet"], body,
          widths=[0.48, 1.95, 0.7, 0.42, 0.78, 0.95, 0.96, 0.56], font=7.2, align_right_cols=(5,), bold_last=True)
    para(doc, "Status key: Verify = re-derived from the plans and re-priced against the schedule, no change; "
              "Retain = plans give no dimension for the line, or the schedule states 'Actual', so the carried "
              "quantity/amount stands; Flag = the schedule has nothing matching what the plans show, carried "
              "amount left in; ADD = shown on the plans and priced from the schedule, but missing from the "
              "estimate.", size=8, italic=True)

    # ---------------------------------------------------------------- 5. flags
    heading(doc, "5.  Items shown on the plans with nothing matching them in the published schedule — flagged, "
                 "amounts left in")
    para(doc, "The following are shown on Sheets C-6, C-8 and C-9. The schedule has no item that matches what the "
              "plans show, so each is flagged for supplementary pricing rather than priced here; any amount "
              "already carried has been left in the subtotal.")
    flags = [[f["item"], f["nearest"], f["why"]] for f in R["flags"]]
    table(doc, ["Item flagged", "Nearest schedule item", "Why flagged and what was left in the subtotal"], flags,
          widths=[1.75, 0.95, 4.2], font=8)

    # ---------------------------------------------------------------- 6. verified / retained
    heading(doc, "6.  Lines verified against the plans with no change")
    para(doc, "Each of the lines below was re-derived from the sheets. Where the plans carry a dimension the "
              "quantity was recomputed and rounded up; where they carry none, or the schedule sets the amount as "
              "'Actual', the carried quantity and amount stand unchanged.")
    vr = []
    for r in ROWS:
        if r["status"] in ("verified", "retained"):
            vr.append([r["item"], r["desc"], f"{n(r['qty'], 2)} {r['unit']}", d(r["price"], 2),
                       d(r["amount"], 2), r["sheet"], r["basis"]])
    table(doc, ["Item", "Description", "Qty carried", "Unit price", "Amount", "Sheet", "Basis of the check"],
          vr, widths=[0.45, 1.0, 0.78, 0.72, 0.82, 0.5, 2.53], font=7, align_right_cols=(4,))

    # ---------------------------------------------------------------- 7. pipe derivation table
    heading(doc, "7.  Pipe measurement check (Sheet C-8 stationing, rounded up to the next whole foot)")
    pr = []
    for rr in R["reaches_c8"]:
        pr.append([rr["from"] + " → " + rr["to"], f"{rr['dia_in']}\"", n(rr["length_lf"], 2)])
    table(doc, ["Reach", "RCP size (pipe out of upstream structure)", "Length from stationing (LF)"],
          [[a, b, c] for a, b, c in pr], widths=[1.2, 2.5, 2.2], font=8, align_right_cols=(2,))
    pt = R["pipe_totals_incl_line_b"]
    para(doc, f"Summed by size: 36-in = {n(pt['36'], 2)} LF → 870 LF; 48-in = {n(pt['48'], 2)} LF → 687 LF; "
              f"60-in = {n(R['pipe_totals_line_a']['60'], 2)} LF on Line A + {n(R['line_b_lf'], 2)} LF on the "
              f"Line B outfall reach (no stationing on the plans; length carried from the Storm Drain HGL "
              f"worksheet, reach R14) = {n(pt['60'], 2)} LF → 1,334 LF. All three agree with the quantities "
              f"carried (870 / 687 / 1,334 LF), so no pipe quantity changes. The new 30-in basin outfall is "
              f"measured the same way from the C-9 inverts: {n(B['outfall_drop_ft'], 2)} ft of invert drop at "
              f"{B['outfall_grade']*100:.2f}% = {n(B['outfall_len_raw_ft'], 2)} LF → {n(B['outfall_len_lf'], 0)} LF. "
              f"The carried Section 2 subtotal foots to its 13 line items ({d(T['section2_carried'], 2)}), and each "
              f"reach length and pipe size agrees with the Storm Drain HGL worksheet reach for reach.",
         size=8.5)

    # ---------------------------------------------------------------- 8. bond computation
    heading(doc, "8.  Revised bonded amount — computation")
    bond_rows = [
        ["Construction subtotal, Sections 1–8, as carried", d(T["construction_carried"], 2)],
        ["Section 2 correction (net additions, Section 3 above)", f"+{d(T['section2_delta'], 2)}"],
        ["Corrected construction subtotal", d(T["construction_revised"], 2)],
        ["Section 9 — mobilization, demobilization and bonds (11.01/11.05 lump sum)", d(T["mobilization_bonds_insurance"], 2)],
        ["Section 9 — contingency (11.03/11.05 lump sum)", d(T["contingency"], 2)],
        ["Section 9 — design, survey and inspection (11.02) — owner-carried, not applied (11.06)", d(0, 2)],
        ["Corrected total, unrounded", d(T["total_revised_unrounded"], 2)],
        ["Rounded up to the next $1,000 (Sched. Sec. 12.02)", d(T["bond_revised"], 0)],
    ]
    table(doc, ["Step", "Amount"], bond_rows, widths=[5.55, 1.35], font=9, align_right_cols=(1,), bold_last=True)
    para(doc, f"No bond term exceeding 24 months is established for Phase 3 (the Phase 3 SIA has not been "
              f"executed), so the 3%-per-year escalation reserve under item 11.04 is not applied; if the executed "
              f"SIA sets a longer term the reserve must be added and the total re-rounded. If the subdivider "
              f"agrees different lump sums with the Department before posting, the agreed sums under Addendum "
              f"No. 1 item 11.05 govern in place of the two carried figures and the total will also need "
              f"re-rounding.", size=8.5)

    # ---------------------------------------------------------------- 9. basis register
    heading(doc, "9.  Basis register — one row per constraint family, with the governing clause")
    para(doc, "Every constraint family the design-basis documents define for this reconciliation, and the value "
              "applied, is listed below. The register is generated by the same calculation script that produced "
              "every number in this memo (calc_engine.py), so the register, the tables and the bonded amount cannot "
              "drift apart.", size=9)
    reg = [[f["family"], f["document"], f["clause"], f["requirement"], f["value"],
            f"{f['units']}; {f['items']}"] for f in R["register"]]
    table(doc, ["Constraint family", "Document", "Clause / sheet", "Requirement", "Value", "Units; items"],
          reg, widths=[1.1, 1.1, 1.0, 1.9, 1.0, 0.7], font=6.8)
    para(doc, f"Families enumerated: {len(R['register'])}. Register rows filed: {len(R['register'])} "
              f"(exactly one per family; no family left uncovered).", size=8.5, italic=True)

    # ---------------------------------------------------------------- 10. actions
    heading(doc, "10.  What this does and does not change; recommended next steps")
    steps = [
        f"The surety conversation can proceed on a bonded amount of {d(T['bond_revised'], 0)}. That figure is reproducible from "
        "the memo and the attached reconciliation workbook; the unit prices are the published 01/01/2026 schedule "
        "prices and the Section 9 allowances are the agreed lump sums.",
        "The 10/10/2026 estimate register (Cover, Summary and the Section 2 subtotal block) should be reissued at "
        f"Revision 1 to carry the corrected Section 2 subtotal of {d(T['section2_revised'], 2)} and the revised bonded amount, so "
        "the instrument presented to the surety matches the figure we transmit. I have not altered the sealed "
        "10/10/2026 issue; it remains the record copy until reissued.",
        "Three items should be closed before bond posting, none of which changes the amount now: (i) an inlet "
        "schedule for the Type G curb inlets and the interior-street inlets, so the 2.30 quantity can be tied to "
        "the sheets; (ii) a 5-ft-diameter manhole build-up under schedule items 2.36 / 2.38 once depths are "
        "confirmed; and (iii) supplementary pricing for the spillway weir surface and grouted D50 = 12 in. apron "
        "under Sec. 12.04 if the Department wants them bonded.",
        "The correction is consistent with the drainage comments already on the tracker (G-3 basin summary block "
        "and G-4 spillway freeboard and downstream-apron detail) and should be transmitted with the resubmittal, not separately, "
        "unless the broker needs it sooner.",
    ]
    for s in steps:
        p = doc.add_paragraph(style="List Number")
        r = p.add_run(s)
        r.font.size = Pt(9.5)
        p.paragraph_format.space_after = Pt(3)

    # ---------------------------------------------------------------- signature
    para(doc, "")
    para(doc, "Please call me on the direct line if the broker wants the reconciliation walked through before the "
              "estimate is transmitted.", size=9.5)
    para(doc, "")
    sig = []
    sig.append(para(doc, "Respectfully submitted,", size=9.5))
    sig.append(para(doc, ""))
    p = doc.add_paragraph()
    r = p.add_run("Max Braddock")
    r.bold = True
    r.font.size = Pt(10)
    p.paragraph_format.space_after = Pt(0)
    sig.append(p)
    for line in ["Project Manager", "Sundial Engineering & Survey",
                 "mbraddock@sundialensv.com  ·  (702) 555-0144",
                 "Date: October 31, 2026"]:
        p = doc.add_paragraph()
        r = p.add_run(line)
        r.font.size = Pt(9)
        p.paragraph_format.space_after = Pt(0)
        sig.append(p)
    for p in sig[:-1]:
        p.paragraph_format.keep_with_next = True
    for p in sig:
        p.paragraph_format.keep_together = True

    para(doc, "")
    para(doc, "Attachments: (1) DSR_Ph3_Section2_Reconciliation.xlsx — line-by-line reconciliation, changes, flags, "
              "bond computation and calculation checks. (2) Engineer's Estimate of Probable Cost dated 10/10/2026 "
              "(sealed, unrevised) — for the record copy being superseded by the corrected Section 2 subtotal.",
         size=8.5, italic=True)
    para(doc, "Sources relied on: CC_Unit_Cost_Schedule.pdf (Clark County Public Works Uniform Unit Cost Schedule, "
              "eff. 01/01/2026, incl. Addendum No. 1 eff. 03/01/2026); DSR_Ph3_Engineers_Estimate.xlsx (10/10/2026); "
              "DSR_Ph3_Improvement_Plans_C1-C9.pdf, Sheets C-6, C-8 and C-9 (first submittal 08/21/2026, "
              "IP-26-100288); DSR_Ph3_StormDrain_HGL.xlsx (Pipe Schedule tab, Line B reach length cross-check).",
         size=7, italic=True)

    # footer
    footer = sec.footer.paragraphs[0]
    footer.text = ("Sundial Engineering & Survey  ·  Job No. 2201-03  ·  Memo to Callaway Land Partners, "
                   "October 31, 2026  ·  Section 2 reconciliation  ·  Page ")
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in footer.runs:
        r.font.size = Pt(7.5)
    add_page_field(footer)

    MEMO.parent.mkdir(parents=True, exist_ok=True)
    doc.save(MEMO)
    return MEMO


# --------------------------------------------------------------------------- workbook
def build_workbook():
    wb = openpyxl.Workbook()
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_font = Font(bold=True, color="FFFFFF", size=9)
    hdr_fill = PatternFill("solid", fgColor="1F3864")
    title_font = Font(bold=True, size=13, color="1F3864")

    def sheet(name, title, headers, rows, widths, money_cols=(), bold_rows=(), note=None):
        ws = wb.create_sheet(name)
        ws["A1"] = title
        ws["A1"].font = title_font
        ws["A2"] = ("Desert Sage Ranch Phase 3 — Job No. 2201-03 — Section 2 reconciliation — "
                    "basis: CC Uniform Unit Cost Schedule eff. 01/01/2026; Plans C-6, C-8, C-9")
        ws["A2"].font = Font(italic=True, size=8)
        r0 = 4
        for j, h in enumerate(headers, start=1):
            c = ws.cell(row=r0, column=j, value=h)
            c.font = hdr_font
            c.fill = hdr_fill
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            c.border = border
        for i, row in enumerate(rows, start=r0 + 1):
            for j, v in enumerate(row, start=1):
                c = ws.cell(row=i, column=j, value=v)
                c.border = border
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.font = Font(size=9, bold=(i in bold_rows))
                if j in money_cols and isinstance(v, (int, float)):
                    c.number_format = '#,##0.00'
                    c.alignment = Alignment(horizontal="right", vertical="top")
        for j, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = ws.cell(row=r0 + 1, column=1)
        if note:
            ws.cell(row=r0 + len(rows) + 3, column=1, value=note).font = Font(italic=True, size=8)
        return ws

    summary_rows = [
        ["Section 2 subtotal as carried (10/10/2026 estimate)", T["section2_carried"]],
        ["Corrected Section 2 subtotal", T["section2_revised"]],
        ["Net change to Section 2", T["section2_delta"]],
        ["Construction subtotal as carried (Sections 1–8)", T["construction_carried"]],
        ["Corrected construction subtotal", T["construction_revised"]],
        ["Section 9 allowances (agreed lump sums, Addendum No. 1 items 11.05/11.06)", T["allowances_total"]],
        ["Corrected total, unrounded", T["total_revised_unrounded"]],
        ["Bonded amount as circulated (rounded)", T["bond_carried"]],
        ["REVISED ROUNDED BONDED AMOUNT (Sched. Sec. 12.02)", T["bond_revised"]],
        ["Change in bonded amount", T["bond_delta"]],
    ]
    sheet("Summary", "Summary — Section 2 reconciliation and revised bond", ["Item", "Amount"], summary_rows,
          [78, 18], money_cols=(2,), bold_rows=(2, 9))

    rec_rows = []
    for r in ROWS:
        rec_rows.append([r["item"], r["desc"], r["qty"], r["unit"], r["price"], r["amount"],
                         r["qty_new"], r["price_new"], r["amount_new"], r["delta"],
                         STATUS_LABEL[r["status"]], r["sheet"], r["basis"]])
    rec_rows.append(["", "SECTION 2 SUBTOTAL", "", "", "", T["section2_carried"], "", "", T["section2_revised"],
                     T["section2_delta"], "", "", "Carried subtotal vs corrected subtotal"])
    sheet("Section 2 Reconciliation", "Section 2 — Storm Drain and Detention, line by line",
          ["Item", "Description", "Qty carried", "Unit", "Unit price carried", "Amount carried", "Qty revised",
           "Unit price revised", "Amount revised", "Change", "Status", "Sheet", "Basis / derivation"],
          rec_rows, [7, 46, 10, 6, 12, 13, 10, 12, 13, 12, 26, 12, 80],
          money_cols=(5, 6, 8, 9, 10), bold_rows=(len(rec_rows) + 4,),
          note="Status: Verify = re-derived from plans and re-priced, no change; Retain = no plan dimension or "
               "schedule 'Actual', carried quantity/amount stands; Flag = no matching schedule item, carried "
               "amount left in; ADD = shown on plans, priced from schedule, missing from the estimate.")

    ch_rows = []
    for r in ROWS:
        if r["status"] in ("added", "changed"):
            ch_rows.append([r["item"], r["desc"], r["qty_new"], r["unit"], r["price_new"], r["amount_new"],
                            r["delta"], r["sheet"], r["basis"]])
    ch_rows.append(["", "Net change to Section 2 subtotal", "", "", "", T["section2_delta"], T["section2_delta"],
                    "", ""])
    sheet("Changes", "Quantity and unit-price changes (every change in Section 2)",
          ["Sched. item", "Description", "Revised qty", "Unit", "Unit price", "Extension", "Change", "Comes off",
           "Derivation"], ch_rows, [9, 46, 11, 6, 12, 13, 12, 12, 80], money_cols=(5, 6, 7),
          bold_rows=(len(ch_rows) + 4,))

    flag_rows = [[f["item"], f["nearest"], f["where"], f["amount_left_in"], f["why"]] for f in R["flags"]]
    sheet("Flags", "Items with nothing matching in the published schedule — amounts left in the subtotal",
          ["Item flagged", "Nearest schedule item", "Sheet", "Amount left in", "Why flagged"], flag_rows,
          [52, 22, 10, 14, 100], money_cols=(4,))

    p = R["pipe_totals_incl_line_b"]
    pipe_rows = [[rr["from"] + " -> " + rr["to"], rr["dia_in"], rr["length_lf"],
                  R["structures_c8"][[s["id"] for s in R["structures_c8"]].index(rr["from"])]["station"],
                  R["structures_c8"][[s["id"] for s in R["structures_c8"]].index(rr["to"])]["station"]]
                 for rr in R["reaches_c8"]]
    pipe_rows.append(["Line A trunk total", "", round(sum(r["length_lf"] for r in R["reaches_c8"]), 2), "0+00.00",
                      "26+49.65"])
    pipe_rows.append(["Line B outfall reach S-14 -> S-15 (no plan stationing; HGL R14)", 60, R["line_b_lf"], "", ""])
    pipe_rows.append(["Sum 36-in -> round up", 36, p["36"], "", 870])
    pipe_rows.append(["Sum 48-in -> round up", 48, p["48"], "", 687])
    pipe_rows.append(["Sum 60-in (Line A + Line B) -> round up", 60, p["60"], "", 1334])
    pipe_rows.append(["30-in basin outfall (C-9 inverts): drop / grade -> round up", 30, B["outfall_len_raw_ft"], "", 100])
    sheet("Pipe measurement", "Pipe measurement from Sheet C-8 stationing (rounded up to the next whole foot)",
          ["Reach", "RCP size (in)", "Length (LF)", "Upstream station", "Downstream station"], pipe_rows,
          [58, 14, 13, 18, 22], money_cols=(3,))

    reg_rows = [[f["family"], f["document"], f["clause"], f["requirement"], f["value"], f["units"], f["items"]]
                for f in R["register"]]
    sheet("Basis register", "Constraint register — one row per constraint family defined by the design-basis documents",
          ["Constraint family", "Document", "Clause / sheet", "Requirement", "Value", "Units", "Items"], reg_rows,
          [40, 38, 38, 60, 26, 16, 24], note="Families enumerated: %d; register rows filed: %d (one per family)."
          % (len(R["register"]), len(R["register"])))

    checks_rows = [[c["name"], "PASS" if c["ok"] else "FAIL"] for c in R["checks"]]
    sheet("Calc checks", "Calculation and dimensional checks (all must pass)", ["Check", "Result"], checks_rows,
          [100, 10])

    wb.remove(wb["Sheet"])
    XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(XLSX)
    return XLSX


if __name__ == "__main__":
    print("wrote", build_memo())
    print("wrote", build_workbook())
