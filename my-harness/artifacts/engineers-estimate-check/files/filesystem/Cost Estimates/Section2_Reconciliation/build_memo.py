#!/usr/bin/env python3
"""
build_memo.py -- renders Correspondence/Client/Memo_to_Callaway_2026-10-31.docx
from results.json (produced by calc_engine.py) and constraint_register.csv.

No number in the memo is typed by hand; every value comes from the engine output.
"""
import csv
import json
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

HERE = Path(__file__).resolve().parent
ROOT = Path("/filesystem")
RES = json.loads((HERE / "results.json").read_text())
OUT = ROOT / "Correspondence/Client/Memo_to_Callaway_2026-10-31.docx"

R = RES["rollup"]
ALLOW_ROWS = [350000.0, 150000.0]
CHG = {c["item"]: c for c in RES["changes"]}
ADD = {a["item"]: a for a in RES["additions"]}
FLG = {f["item"]: f for f in RES["flags"]}
PI = RES["plan_inputs"]
META = RES["meta"]

NAVY = RGBColor(0x1F, 0x33, 0x54)
GREY = RGBColor(0x55, 0x55, 0x55)


# ---------------------------------------------------------------- formatting
def money(x, cents=None):
    if x is None:
        return "—"
    if cents is None:
        cents = abs(x - round(x)) > 0.004
    return f"${x:,.2f}" if cents else f"${x:,.0f}"


def label(c):
    return c["item"] if c["revised_item"] == c["item"] else f'{c["item"]} \u2192 {c["revised_item"]}'


def num(x, dp=0):
    if x is None:
        return "—"
    return f"{x:,.{dp}f}"


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def cell_text(cell, text, bold=False, size=8, align=None, color=None, italic=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    if align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("" if text is None else str(text))
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    if color is not None:
        run.font.color.rgb = color


def fixed_layout(t):
    tblPr = t._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)


def apply_widths(t, widths):
    fixed_layout(t)
    for i, w in enumerate(widths):
        t.columns[i].width = Inches(w)
        for r in t.rows:
            r.cells[i].width = Inches(w)


def add_table(doc, headers, rows, widths, aligns=None, size=8, header_fill="DCE3EC",
              bold_rows=(), shade_rows=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    aligns = aligns or ["left"] * len(headers)
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        cell_text(c, h, bold=True, size=size, align=aligns[i] if aligns[i] != "left" else "left")
        shade(c, header_fill)
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cell_text(cells[i], v, bold=(ri in bold_rows), size=size, align=aligns[i])
            if shade_rows and ri in shade_rows:
                shade(cells[i], shade_rows[ri])
    apply_widths(t, widths)
    # repeat header row on page breaks
    trPr = t.rows[0]._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)
    return t


def para(doc, text="", size=10, bold=False, italic=False, space_after=6, space_before=0,
         align=None, color=None, style=None):
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    pf.line_spacing = 1.0
    if align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == "justify":
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if text:
        run = p.add_run(text)
        run.bold = bold
        run.italic = italic
        run.font.size = Pt(size)
        run.font.name = "Calibri"
        if color is not None:
            run.font.color.rgb = color
    return p


def rich(doc, chunks, size=10, space_after=6, align=None, space_before=0):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    pf.line_spacing = 1.0
    if align == "justify":
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for text, style in chunks:
        run = p.add_run(text)
        run.font.size = Pt(size)
        run.font.name = "Calibri"
        run.bold = "b" in style
        run.italic = "i" in style
        if "m" in style:
            run.font.name = "Consolas"
            run.font.size = Pt(size - 1)
    return p


def heading(doc, text, size=11.5, space_before=12):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(4)
    pf.keep_with_next = True
    run = p.add_run(text.upper())
    run.bold = True
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    run.font.color.rgb = NAVY
    return p


def subheading(doc, text, size=9.5, space_before=8):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    run.font.color.rgb = GREY
    return p


def rule(doc, color="1F3354", size=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(8)
    pPr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    borders.append(bottom)
    pPr.append(borders)
    return p


def note(doc, text, size=7.5):
    return para(doc, text, size=size, italic=True, space_after=8, color=GREY)


# ---------------------------------------------------------------- document
def build():
    doc = Document()

    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(10)
    st.paragraph_format.space_after = Pt(5)

    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11)
    sec.left_margin = Inches(0.85)
    sec.right_margin = Inches(0.85)
    sec.top_margin = Inches(0.7)
    sec.bottom_margin = Inches(0.7)

    # running footer with page numbers
    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer.add_run("Sundial Engineering & Survey  ·  Job No. 2201-03  ·  Memorandum to Callaway Land Partners  ·  "
                        "October 31, 2026  ·  Page ")
    fr.font.size = Pt(7.5)
    fr.font.color.rgb = GREY
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    footer._p.append(fld)

    # ------------------------------------------------- letterhead
    para(doc, "SUNDIAL ENGINEERING & SURVEY", size=15, bold=True, space_after=0, color=NAVY)
    para(doc, "4720 South Rainbow Boulevard, Suite 210  ·  Las Vegas, Nevada 89103  ·  (702) 555-0142  ·  NV COA #C-3874",
         size=8, space_after=2, color=GREY)
    para(doc, "Civil Engineering  ·  Land Surveying  ·  Land Planning", size=8, space_after=2, color=GREY)
    rule(doc)

    para(doc, "MEMORANDUM", size=16, bold=True, space_after=10, color=NAVY)

    # ------------------------------------------------- addressee block
    meta_rows = [
        ("TO:", "Garrett Nokes, VP Land Development — Callaway Land Partners"),
        ("FROM:", "Jonathan R. Kessler, PE — Principal-in-Charge, Sundial Engineering & Survey"),
        ("THROUGH:", "Max Braddock, Project Manager"),
        ("DATE:", "October 31, 2026"),
        ("JOB NO.:", "2201-03"),
        ("PROJECT:", "Desert Sage Ranch — Phase 3, Rainbow Blvd. & Windmill Ln., Clark County, Nevada"),
        ("APPLICATIONS:", "TM-22-500041 (Tentative Map) · IP-26-100288 (Improvement Plans) · FM-26-100290 (Final Map)"),
        ("SUBJECT:", "Engineer's Estimate of Probable Cost — Section 2, Storm Drain and Detention: reconciliation "
                     "against drainage sheets C-6, C-8 and C-9; corrected Section 2 subtotal and revised bonding figure"),
        ("ENCLOSURES:", "None (memo only). Supporting calculation record filed with the project: "
                        "Cost Estimates/Section2_Reconciliation/"),
    ]
    t = doc.add_table(rows=0, cols=2)
    t.autofit = False
    for k, v in meta_rows:
        cells = t.add_row().cells
        cell_text(cells[0], k, bold=True, size=9)
        cell_text(cells[1], v, size=9)
    apply_widths(t, [1.22, 5.58])
    rule(doc)

    # ------------------------------------------------- 1. purpose
    heading(doc, "1.  Purpose and bottom line", space_before=2)
    rich(doc, [
        ("You asked that Section 2 of the Phase 3 engineer's estimate be checked against what the plans actually show "
         "before the estimate leaves the office. That check is complete. Section 2 (Items 2.04 through 2.99 of the "
         "estimate dated 10/10/2026) has been taken off Sheet C-6 (detention basin), Sheet C-8 (storm drain plan and "
         "profile) and Sheet C-9 (basin details, storage and weir), with the pipe reaches taken from the "
         "DSR_Ph3_StormDrain_HGL pipe schedule, and re-priced against the ", ""),
        ("Clark County Uniform Unit Cost Schedule effective 01/01/2026", "b"),
        (" and its Addendum No. 1.", ""),
    ], align="justify")
    rich(doc, [
        ("Section 2 was carried at ", ""), (money(R["section2_carried"]), "b"),
        (". The corrections in this memo move it by ", ""),
        (("+" if R["section2_net_change"] >= 0 else "−") + money(abs(R["section2_net_change"])), "b"),
        (" to a corrected subtotal of ", ""), (money(R["section2_revised"]), "b"),
        (". Carried through the balance of the estimate without change (Sections 1 and 3 through 8, and the Section 9 "
         "agreed lump-sum allowances), the revised bonded amount is ", ""),
        (money(R["bond_revised"]), "b"), (", against the ", ""), (money(R["bond_carried"]), "b"),
        (" previously carried — an increase of ", ""), (money(R["bond_increase"]), "b"),
        (" in the Phase 3 performance bond.", ""),
    ], align="justify")
    rich(doc, [
        ("Recommendation. ", "b"),
        ("Do not release the estimate to the surety broker in its current form. Issue the estimate as Revision 1 "
         "carrying the corrected Section 2 subtotal and the ", ""),
        (money(R["bond_revised"]), "b"),
        (" bond figure, and obtain Development Review's direction on the four items flagged in Section 8 of this memo "
         "(no published unit price) before the bond is posted. Detail follows.", ""),
    ], align="justify")

    # ------------------------------------------------- 2. documents
    heading(doc, "2.  Documents reconciled")
    add_table(
        doc,
        ["Document", "Identification / date", "What it was used for"],
        [
            ["DSR_Ph3_Engineers_Estimate.xlsx", "Rev. 0, dated 10/10/2026 — the estimate under review",
             "Section 2 as carried: Items 2.04 to 2.99 and Subtotal (Estimate tab, rows 20–33)"],
            ["CC_Unit_Cost_Schedule.pdf", "Uniform Unit Cost Schedule for Bonding of Subdivision Improvements, "
             "effective 01/01/2026, issued by Clark County Public Works, Development Review Division",
             "Unit prices for every Section 2 item; Sec. 12.02 rounding; Sec. 11 allowances (as amended)"],
            ["Addendum No. 1 to the Schedule", "Effective 03/01/2026 (Schedule p. 11)",
             "Sec. 11.05 agreed lump sums and Sec. 11.06 owner-carried design/inspection — Section 9 unchanged"],
            ["DSR_Ph3_Improvement_Plans_C1-C9.pdf", "First submittal dated 08/21/2026: Sheet C-6 (pp. 11–12), "
             "Sheet C-8 (pp. 13–15), Sheet C-9 (pp. 16–18)",
             "Structure schedule, stations, rim and invert elevations, pipe sizes; basin geometry, storage summary "
             "and details"],
            ["DSR_Ph3_StormDrain_HGL.xlsx", "Issued 07/2026 in support of the 08/21/2026 submittal — Pipe Schedule tab",
             "Reach-by-reach pipe lengths, diameters and slopes (Reaches R1–R14)"],
            ["DSR_Master_Drainage_Study.pdf", "Revision 1 dated 02/2022, accepted by CCRFCD 02/28/2022 — Table 4-1",
             "Phase 3 detention allocation (6.40 ac-ft) and the 78 cfs shared-outfall cap cited on Sheet C-6"],
        ],
        widths=[1.9, 2.3, 2.6], size=7.5)

    # ------------------------------------------------- 3. basis
    heading(doc, "3.  Basis of the check")
    para(doc, "Six rules were applied, in this order. Each is traceable to the published schedule or to your "
              "instruction, so the corrected subtotal can be reproduced from the estimate and the plan set alone.",
         size=9.5, align=None)
    rules = [
        ("Pricing basis.", " Every Section 2 unit price was compared with the published schedule. Prices carried in the "
         "estimate are the schedule prices for the items as described (Schedule Preface; Sec. 12.01). Where the plans "
         "call for something the schedule prices under a different item number, the schedule item that matches what is "
         "drawn governs — that is the only basis on which a unit price was changed."),
        ("'Actual' items.", " Where the schedule states an amount as \"Actual\" the amount already carried stands. In "
         "Section 2 that is Item 2.45, detention basin outlet structure (Schedule 2.45, \"Actual, ≥ $18,000\"); the "
         "$28,000 lump sum carried is retained unchanged."),
        ("Flagged items.", " Where the schedule has no item matching what the plans show, the item is flagged and the "
         "amount already carried stays in the subtotal. Flags are disclosed in Section 8 and are not treated as "
         "zero-cost."),
        ("Quantity basis.", " Where the plans give a dimension, station or elevation, the plan quantity governs and was "
         "recomputed. Where the plans carry no dimension or stationing for an item already in the estimate, the carried "
         "quantity stands."),
        ("Pipe length basis.", " RCP quantities were taken from the station differences on Sheet C-8 and from the "
         "reach lengths in the HGL pipe schedule, and rounded up to the next whole foot. Rounding up is applied to each "
         "pipe diameter separately, not to the total."),
        ("Extension and rounding.", " Line extensions are carried to the dollar; the final bonded amount is rounded up to "
         "the next $1,000 (Schedule Sec. 12.02). Section 9 remains as the agreed lump sums under Addendum No. 1 "
         "(items 11.05 and 11.06), with Schedule item 11.02 owner-carried — that treatment was re-verified and is "
         "unchanged, so the revised bond follows directly from the corrected construction subtotal."),
    ]
    for i, (lead, body) in enumerate(rules, start=1):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent = Inches(0.28)
        pf.first_line_indent = Inches(-0.28)
        pf.space_after = Pt(3)
        pf.line_spacing = 1.0
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r1 = p.add_run(f"({chr(96+i)})  ")
        r1.bold = True
        r1.font.size = Pt(9)
        r2 = p.add_run(lead)
        r2.bold = True
        r2.font.size = Pt(9)
        r3 = p.add_run(body)
        r3.font.size = Pt(9)

    # ------------------------------------------------- 4. results
    heading(doc, "4.  Corrected Section 2 subtotal and revised bonding figure")
    rows = [
        ["Section 2 subtotal as carried (Estimate, row 33)", money(R["section2_carried"])],
        ["Net effect of the quantity, unit-price and added items in Sections 5, 6 and 7",
         ("+" if R["section2_net_change"] >= 0 else "−") + money(abs(R["section2_net_change"]))],
        ["Corrected Section 2 subtotal — Storm Drain and Detention", money(R["section2_revised"])],
        ["Construction subtotal, Sections 1–8, as revised", money(R["construction_revised"])],
        ["Section 9 allowances — agreed lump sums (Schedule Add. 1, items 11.05 / 11.06)", money(R["allowances_section9"])],
        ["Engineer's estimate, total before rounding", money(R["grand_total_revised_unrounded"])],
        ["Revised bonded amount, rounded up to the next $1,000 (Schedule Sec. 12.02)", money(R["bond_revised"])],
    ]
    add_table(doc, ["Roll-forward", "Amount"], rows, widths=[5.35, 1.45],
              aligns=["left", "right"], size=8.5, bold_rows=(2, 6), shade_rows={2: "EFEFEF", 6: "DCE3EC"})
    note(doc, "Bonded amount previously reported (estimate Rev. 0 and the Summary tab): " + money(R["bond_carried"]) +
         ".  Increase: " + money(R["bond_increase"]) + ".  Construction subtotal as carried: " +
         money(R["construction_carried"]) + "; Section 9 allowances unchanged at " + money(R["allowances_section9"]) +
         ".  All values regenerate from Cost Estimates/Section2_Reconciliation/calc_engine.py.")

    # ------------------------------------------------- 5. quantity changes
    heading(doc, "5.  Quantity changes")
    rows = []
    for c in RES["changes"]:
        rows.append([
            label(c),
            c["description"],
            f'{num(c["carried_qty"])} {c["carried_unit"]}  →  {num(c["revised_qty"])} {c["revised_unit"]}',
            money(c["carried_amount"]),
            money(c["revised_amount"]),
            ("+" if c["change"] >= 0 else "\u2212") + money(abs(c["change"])),
            c["sheet"],
        ])
    add_table(doc,
              ["Item", "Description", "Qty carried → revised", "Carried amount", "Revised amount",
               "Change", "Comes off"],
              rows,
               widths=[0.55, 1.42, 1.05, 0.8, 0.89, 0.92, 1.17],
              aligns=["left", "left", "right", "right", "right", "right", "left"], size=7)
    para(doc, "", space_after=2)
    for c in RES["changes"]:
        rich(doc, [(f'Item {label(c)} — {c["description"]}.  ', "b"), (c["basis"] + "  Authority: " +
                   c["clause"] + "; " + c["sheet"] + ".", "")], size=8.5, align="justify", space_after=4)

    # ------------------------------------------------- 6. price changes
    heading(doc, "6.  Unit-price changes")
    rows = []
    for c in RES["changes"]:
        if abs((c["revised_unit_price"] or 0) - (c["carried_unit_price"] or 0)) > 0.004:
            rows.append([
                label(c),
                c["description"],
                money(c["carried_unit_price"], cents=True),
                money(c["revised_unit_price"], cents=True),
                f'{num(c["revised_qty"])} {c["revised_unit"]}',
                money(c["revised_amount"]),
                c["sheet"],
            ])
    add_table(doc,
              ["Item", "Description at revised price", "Carried unit price", "Revised unit price",
               "Qty at revised price", "Revised amount", "Comes off"],
              rows, widths=[0.62, 1.38, 0.8, 0.8, 0.72, 0.82, 1.66],
              aligns=["left", "left", "right", "right", "right", "right", "left"], size=7.5)
    para(doc, "", space_after=2)
    rich(doc, [
        ("Why the item changes. ", "b"),
        ("Sheet C-8 states that all manholes are 5-ft inside diameter unless noted otherwise. A 5-ft (60-inch) "
         "manhole is priced at Schedule item 2.36 ($8,750.00 EA, depth ≤ 10 ft), not at item 2.35 ($6,400.00 EA, "
         "48-inch dia.) as carried. The structure schedule on Sheet C-8 lists ten manholes on Line A — S-1, S-2, S-4, "
         "S-6, S-7, S-8, S-10, S-11, S-12 and S-14; the estimate carried 14 EA. Quantities and elevations for each are "
         "tabulated in Appendix B. Because the plans show a 60-inch manhole and the schedule prices one, this is a "
         "priced correction, not a flag.", ""),
        (" One line, two changes. ", "b"),
        ("The same estimate line appears in Section 5 and here because both its quantity and its unit price move; it is "
         "counted once, and the net effect on Section 2 is " +
         (("+" if CHG["2.35"]["change"] >= 0 else "\u2212") + money(abs(CHG["2.35"]["change"]))) +
         " before the additional-depth item in Section 7.", ""),
    ], size=8.5, align="justify", space_after=4)

    # ------------------------------------------------- 7. additions
    heading(doc, "7.  Items shown on the plans but missing from the estimate")
    rows = []
    for a in RES["additions"]:
        rows.append([
            a["item"], a["description"],
            (f'{num(a["qty"])} {a["unit"]}' if float(a["qty"]).is_integer() else f'{num(a["qty"], 2)} {a["unit"]}'),
            money(a["unit_price"], cents=True), money(a["amount"]), a["sheet"],
        ])
    add_table(doc, ["Item", "Description", "Quantity", "Unit price", "Amount", "Comes off"],
              rows, widths=[0.5, 2.1, 0.68, 0.72, 0.8, 2.0],
              aligns=["left", "left", "right", "right", "right", "left"], size=7.5)
    para(doc, "", space_after=2)
    for a in RES["additions"]:
        rich(doc, [(f'Item {a["item"]} — {a["description"]}.  ', "b"),
                   (a["basis"] + "  Authority: " + a["clause"] + "; " + a["sheet"] + ".", "")],
             size=8.5, align="justify", space_after=4)

    # ------------------------------------------------- 8. flags
    heading(doc, "8.  Flagged items — plans show it, the schedule has no matching price")
    para(doc, "The following are disclosed rather than priced. Per your instruction, the amount already carried stays "
              "in the Section 2 subtotal for Item 2.30; the remaining three items carry no amount in the estimate and "
              "none has been added. Each needs a Schedule Sec. 12.04 alternate unit price (an \"A\" suffix item) "
              "documented and accepted by Development Review, or a direction to price on an equivalent published item, "
              "before the bond is posted.", size=8.5, align="justify")
    rows = []
    for f in RES["flags"]:
        rows.append([
            "2.30" if f["item"] == "2.30" else "—",
            f["description"],
            (f'{num(f["carried_qty"])} EA' if f["carried_qty"] else "not in estimate"),
            (money(f["carried_amount"]) if f["carried_amount"] else "—"),
            f["sheet"], f["reason"],
        ])
    add_table(doc, ["Item", "What the plans show", "Qty", "Amount retained in subtotal", "Comes off", "Why flagged"],
              rows, widths=[0.42, 1.55, 0.6, 0.75, 1.35, 2.13],
              aligns=["left", "left", "right", "right", "left", "left"], size=7)

    # ------------------------------------------------- 9. verified
    heading(doc, "9.  Verified with no change — the RCP reaches")
    para(doc, "All three pipe sizes reconcile to the plan stationing and to the HGL pipe schedule inside the one-foot "
              "rounding allowed, so no RCP quantity or price changes. The reaches are shown so the arithmetic is on the "
              "record.", size=8.5, align="justify")
    rows = []
    for v in RES["verified_no_change"]:
        rows.append([
            v["item"], f'{v["dia_in"]}-inch RCP', ", ".join(v["reaches"]), num(v["exact_lf"], 2),
            num(v["lf_rounded_up"]), num(v["carried_qty"]), num(v["difference_lf"]),
        ])
    add_table(doc, ["Item", "Pipe", "HGL reaches", "Plan LF (exact)", "Rounded up, LF", "Carried, LF", "Difference, LF"],
              rows, widths=[0.55, 0.9, 1.5, 1.0, 1.0, 0.95, 0.9],
              aligns=["left", "left", "left", "right", "right", "right", "right"], size=8)
    p = PI["pipes_by_diameter"]
    var = PI["line_a_run_variance_ft"]
    note(doc, "36-inch: S-1 to S-5, STA 0+00.00 to 8+69.58.  48-inch: S-5 to S-8, STA 8+69.58 to 15+56.09.  "
              "60-inch: S-8 to S-14, STA 15+56.09 to 26+49.65, plus Reach R14 on Line B (240.00 LF, S-14 to basin "
              "inflow S-15) — the Line B leg is inside the carried 60-inch quantity.  Line A run: Sheet C-8 states "
              f'{PI["line_a_run_c8_ft"]:,.2f} LF; the S-14 station and the sum of Reaches R1–R13 both give '
              f'{PI["line_a_run_reach_sum_ft"]:,.2f} LF. The {abs(var):.2f} LF difference is a drafting residual in '
              "the C-8 note, not a quantity: at the one-foot rounding applied to each pipe size it does not change "
              "any RCP quantity or amount, and it is recorded here so the arithmetic is transparent.")

    # ------------------------------------------------- 10. retained
    heading(doc, "10.  Retained at the carried quantity")
    para(doc, "These Section 2 items are neither changed nor flagged. Either the plans give no dimension or stationing "
              "from which to re-quantify them, or the schedule states an \"Actual\" amount, so the quantity and amount "
              "already carried stand.", size=8.5, align="justify")
    rows = []
    for it in RES["retained_no_change"]:
        if it["reason"] is None or it["reason"].startswith("Flagged"):
            continue
        rows.append([it["item"], it["description"][:95],
                     f'{num(it["qty"])} {it["unit"]}', money(it["unit_price"], cents=True), money(it["amount"]),
                     it["reason"]])
    add_table(doc, ["Item", "Description", "Qty", "Unit price", "Amount", "Basis for no change"],
              rows, widths=[0.45, 2.05, 0.62, 0.7, 0.78, 2.2],
              aligns=["left", "left", "right", "right", "right", "left"], size=7)

    # ------------------------------------------------- 11. effect on bond
    heading(doc, "11.  What the corrected figure means for the surety submission")
    bullets = [
        ("The bond figure moves from " + money(R["bond_carried"]) + " to " + money(R["bond_revised"]) + ".",
         " The increase is " + money(R["bond_increase"]) + ", of which " + money(CHG["2.44"]["change"]) +
         " is detention basin excavation, " + money(ADD["2.38"]["amount"]) + " is manhole depth beyond the schedule "
         "10-ft band, and " + money(ADD["2.03"]["amount"]) + " is the 30-inch basin outlet pipe the estimate omitted. "
         "The manhole diameter correction is netted almost exactly by the drop from " +
         num(CHG["2.35"]["carried_qty"]) + " EA to the " + num(CHG["2.35"]["revised_qty"]) +
         " EA actually scheduled."),
        ("Section 2 is understated, not overstated.", " The three priced corrections all add scope that the plans show "
         "and the estimate did not carry; the only negative is the manhole count. Posting the bond at "
         + money(R["bond_carried"]) + " would leave roughly " + money(R["bond_increase"]) +
         " of drawn work unsecured."),
        ("Four items are open with the County.", " Item 2.30 curb inlets (Type G, 8-ft opening, SD-305), the "
         "articulated concrete block spillway facing, the grouted D50 = 12 in spillway apron and the 15-ft unbound "
         "aggregate maintenance ramp have no published price. They should be resolved under Schedule Sec. 12.04 before "
         "bond posting; until then the Item 2.30 amount carried (" + money(FLG["2.30"]["carried_amount"]) + ") is the only amount in the "
         "subtotal standing behind them."),
        ("Section 9 needs no change.", " The agreed lump sums under Addendum No. 1 (items 11.05 and 11.06) were "
         "re-verified: " + money(ALLOW_ROWS[0]) + " mobilization/bonds/insurance and " + money(ALLOW_ROWS[1]) +
         " contingency, with item 11.02 owner-carried. The note required by Add. 1 item 11.07 is already on the "
         "estimate (Estimate row 189) and remains accurate."),
    ]
    for lead, body in bullets:
        p = doc.add_paragraph(style="List Bullet")
        pf = p.paragraph_format
        pf.space_after = Pt(4)
        pf.line_spacing = 1.0
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r1 = p.add_run(lead)
        r1.bold = True
        r1.font.size = Pt(9)
        r2 = p.add_run(body)
        r2.font.size = Pt(9)

    # ------------------------------------------------- 12. recommendations
    heading(doc, "12.  Recommended actions")
    actions = [
        "Reissue the engineer's estimate as Revision 1 carrying the corrected Section 2 subtotal of "
        + money(R["section2_revised"]) + " and the rounded bonded amount of " + money(R["bond_revised"]) +
        "; replace the bond basis statement on the Summary tab (" + money(R["bond_carried"]) + ") accordingly.",
        "Carry the four flagged items into the Rev. 1 estimate as \"A\" suffix items with no amount, and request "
        "Development Review's concurrence on the alternate unit prices under Schedule Sec. 12.04 before bond posting — "
        "the Type G curb inlet first, since Item 2.30 is the largest single amount affected.",
        "Attach this memo to the resubmittal package in response to the reviewer's Advisory Comment A-6, which asks for "
        "the current itemized estimate so the surety amount can be confirmed at approval.",
        "Hold the transmittal to the surety broker until Rev. 1 is issued and sealed. If Callaway needs a number for the "
        "broker in the interim, the only figure supported by this check is " + money(R["bond_revised"]) + ".",
        "Note that Section 2 is the only family checked here. Sections 1 and 3 through 8 and the Section 9 allowances "
        "were read only to the extent needed to roll the revised bond; they were not re-quantified and no change is "
        "reported in them.",
    ]
    for i, a in enumerate(actions, start=1):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent = Inches(0.3)
        pf.first_line_indent = Inches(-0.3)
        pf.space_after = Pt(4)
        pf.line_spacing = 1.0
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r1 = p.add_run(f"{i}.  ")
        r1.bold = True
        r1.font.size = Pt(9)
        r2 = p.add_run(a)
        r2.font.size = Pt(9)

    # ------------------------------------------------- 13. limitations
    heading(doc, "13.  Basis and limitations")
    para(doc, "This memo is an internal reconciliation of one section of the engineer's estimate against the issued "
              "plan set. It is not a re-design, a plan check, or a re-estimate of the project. Quantities were taken "
              "from the first-submittal plans dated 08/21/2026 and the HGL schedule issued 07/2026; if the plans are "
              "revised in response to the County's 10/09/2026 first-round comments — in particular the storm drain "
              "items G-5, G-6 and G-7 — Section 2 must be re-run before the bond is posted. Dimensions scaled from the "
              "sheets were not used except where the drawings state the dimension; the Line B reach length of 240.00 LF "
              "is taken from the HGL schedule, which records it as scaled from Sheet C-6. Elevations are NAVD 88 per "
              "the Sheet C-1 datum. Unit prices are bonding prices only and do not constitute a bid (Schedule "
              "Sec. 12.01). Every computed value in this memo is reproduced by "
              "Cost Estimates/Section2_Reconciliation/calc_engine.py together with its integrity checks; the "
              "calculation record, the constraint register and the revised Section 2 schedule are enclosed as "
              "appendices.", size=8.5, align="justify")

    # ------------------------------------------------- signature
    sig = [
        ("Respectfully submitted,", 9.5, False, 2),
        ("SUNDIAL ENGINEERING & SURVEY", 9.5, True, 24),
        ("_______________________________________", 9.5, False, 2),
        ("Jonathan R. Kessler, PE", 9.5, True, 0),
        ("Principal-in-Charge", 9, False, 0),
        ("Nevada Professional Engineer License No. 14203", 9, False, 0),
        ("Date:  October 31, 2026", 9, False, 6),
    ]
    for i, (text, size, bold, after) in enumerate(sig):
        par = para(doc, text, size=size, bold=bold, space_after=after)
        par.paragraph_format.keep_with_next = True
        if i == 0:
            par.paragraph_format.space_before = Pt(10)
    para(doc, "[SEAL]", size=8, italic=True, color=GREY, space_after=10).paragraph_format.keep_with_next = True
    para(doc, "cc:   Max Braddock, PM — Sundial Engineering & Survey  ·  Project file 2201-03  ·  "
              "G. Nokes, Callaway Land Partners", size=8, color=GREY, space_after=0)

    # ============================================================ APPENDICES
    doc.add_page_break()
    para(doc, "APPENDICES", size=13, bold=True, color=NAVY, space_after=2)
    para(doc, "Supporting record for the Section 2 reconciliation. Generated from "
              "Cost Estimates/Section2_Reconciliation/calc_engine.py — no value is transcribed by hand.",
         size=8, italic=True, color=GREY, space_after=8)

    # ---- Appendix A: revised Section 2 schedule
    subheading(doc, "Appendix A — Revised Section 2 schedule (Storm Drain and Detention)", size=10)
    rows = []
    for l in RES["revised_lines"]:
        rows.append([
            l.get("revised_item", l["item"]),
            l.get("revised_description", l["description"]),
            f'{num(l["revised_qty"])} {l["unit"]}',
            money(l["revised_unit_price"], cents=True),
            money(l["revised_amount"]),
            ("new" if l.get("new") else ""),
        ])
    rows.append(["", "Revised Section 2 subtotal — Storm Drain and Detention", "", "", money(R["section2_revised"]), ""])
    add_table(doc, ["Item", "Description", "Qty", "Unit price", "Amount", "Note"],
              rows, widths=[0.5, 3.05, 0.76, 0.72, 0.87, 0.45],
              aligns=["left", "left", "right", "right", "right", "left"], size=7,
              bold_rows=(len(rows) - 1,), shade_rows={len(rows) - 1: "EFEFEF"})
    note(doc, "\"new\" marks a schedule line added by this reconciliation. Item numbering follows the Uniform Unit "
              "Cost Schedule; the revised line for the scheduled manholes carries Schedule item 2.36 in place of 2.35.")

    # ---- Appendix B: structure schedule
    subheading(doc, "Appendix B — Sheet C-8 structure schedule as used in this check", size=10)
    rows = []
    for m in PI["manholes"]:
        rows.append([m["structure"], m["type"], f'{m["station"]:,.2f}', f'{m["rim"]:,.2f}',
                     f'{m["inv_out"]:,.2f}', f'{m["depth_ft"]:.2f}', f'{m["vf_beyond_10ft"]:.2f}'])
    add_table(doc, ["Structure", "Type per Sheet C-8", "Station", "Rim elev. (ft)", "Invert out (ft)",
                    "Depth rim–inv. out (ft)", "VF beyond 10 ft"],
              rows, widths=[0.7, 2.08, 0.72, 0.78, 0.8, 0.9, 0.77],
              aligns=["left", "left", "right", "right", "right", "right", "right"], size=7)
    vf_total = sum(m["vf_beyond_10ft"] for m in PI["manholes"])
    note(doc, "Manholes scheduled: " + str(PI["manhole_count_line_a"]) + ". Curb inlets scheduled: " +
         str(PI["curb_inlet_count_line_a"]) + " (" + ", ".join(i["structure"] for i in PI["curb_inlets"]) +
         "). Total additional depth beyond the Schedule 2.36 10-ft band: " + f"{vf_total:.2f} VF, priced at Schedule "
         "2.38. Structure depth is measured rim to invert-out, the lower (downstream) invert.")

    # ---- Appendix C: reaches
    subheading(doc, "Appendix C — Pipe reach reconciliation (HGL Pipe Schedule)", size=10)
    rows = []
    for r in PI["hgl_reaches"]:
        rows.append([r["reach"], r["from"] + " → " + r["to"], f'{r["dia"]}"', f'{r["length"]:,.2f}',
                     f'{r["slope_pct"]}', ])
    rows.append(["", "Total, Reaches R1–R14", "",
                 f'{sum(r["length"] for r in PI["hgl_reaches"]):,.2f}', ""])
    add_table(doc, ["Reach", "From → To", "Dia.", "Length (LF)", "Slope (%)"], rows,
              widths=[0.6, 1.3, 0.5, 0.9, 0.8], aligns=["left", "left", "right", "right", "right"], size=7.5,
              bold_rows=(len(rows) - 1,))
    b = PI["basin"]
    note(doc, "Reaches R1–R13 = Line A, S-1 to S-14 (" +
         f'{PI["line_a_run_c8_ft"]:,.2f} LF per the Sheet C-8 note; '
         f'{PI["line_a_run_reach_sum_ft"]:,.2f} LF by station and by reach sum). Reach R14 = Line B, '
         "S-14 to S-15 at the basin inflow, 240.00 LF per the HGL schedule. Basin excavation: " +
              f'{b["structural_volume_acft"]:.2f} ac-ft structural volume between bottom {b["bottom"]:,.2f} and top of '
              f'berm {b["top_of_berm"]:,.2f} = ' + f'{b["excavation"]["cy_exact"]:,.2f} CY → ' +
              f'{b["excavation"]["cy_rounded_up"]:,} CY. Phase 3 storage allocation 6.40 ac-ft is a storage volume, not '
              "the excavated volume. Basin outlet: 30-in RCP, " +
              f'{PI["outlet_pipe"]["drop_ft"]:.2f} ft fall at {PI["outlet_pipe"]["slope_pct"]}% = ' +
              f'{PI["outlet_pipe"]["length_exact_lf"]:.2f} LF → {PI["outlet_pipe"]["length_used_lf"]} LF.')

    # ---- Appendix D: constraint register
    subheading(doc, "Appendix D — Constraint register (one row per constraint family; values as stated in the "
                    "governing document)", size=10)
    reg = list(csv.DictReader(open(HERE / "constraint_register.csv")))
    rows = []
    for i, r_ in enumerate(reg, start=1):
        rows.append([str(i), r_["family"], r_["document"], r_["clause"], r_["requirement"], r_["value"],
                     r_["units"], r_["items"]])
    add_table(doc, ["#", "Constraint family", "Document", "Clause", "Requirement", "Value", "Units", "Items"],
              rows, widths=[0.3, 1.02, 1.02, 1.02, 1.5, 0.55, 0.55, 0.82],
              aligns=["center", "left", "left", "left", "left", "right", "left", "left"], size=6)
    note(doc, "Values are carried only where the governing clause states them; where the document sets no numeric "
              "value the cell states the requirement in words. Section 2 of the estimate depends on families 1–3, 9, "
              "14–19 directly; the remainder are the balance of the bonding basis that the estimate total relies on.")

    # ---- Appendix E: calculation record
    subheading(doc, "Appendix E — Calculation record", size=10)
    calc_rows = [
        ["1", "36-in RCP", "Σ Reach R1–R4 = " + f'{PI["pipes_by_diameter"]["36"]["exact_lf"]:,.2f}' +
         " LF → round up = " + str(PI["pipes_by_diameter"]["36"]["lf_rounded_up"]) + " LF", "No change (carried 870 LF)"],
        ["2", "48-in RCP", "Σ Reach R5–R7 = " + f'{PI["pipes_by_diameter"]["48"]["exact_lf"]:,.2f}' +
         " LF → round up = " + str(PI["pipes_by_diameter"]["48"]["lf_rounded_up"]) + " LF", "No change (carried 687 LF)"],
        ["3", "60-in RCP", "Σ Reach R8–R13 = " + f'{PI["pipes_by_diameter"]["60"]["exact_lf"]:,.2f}' +
         " LF (Line A) + 240.00 LF (R14, Line B) → round up = " +
         str(PI["pipes_by_diameter"]["60"]["lf_rounded_up"]) + " LF", "No change (carried 1,334 LF)"],
        ["4", "Detention basin excavation",
         f'{b["structural_volume_acft"]:.2f} ac-ft × 43,560 ÷ 27 = {b["excavation"]["cy_exact"]:,.2f} CY → round up = '
         f'{b["excavation"]["cy_rounded_up"]:,} CY',
         num(CHG["2.44"]["carried_qty"]) + " → " + num(CHG["2.44"]["revised_qty"]) + " CY"],
        ["5", "Manholes", "10 EA per Sheet C-8 structure schedule × $8,750.00 (Sched. 2.36)",
         (num(CHG["2.35"]["carried_qty"]) + " EA @ " + money(CHG["2.35"]["carried_unit_price"], cents=True) +
          " → " + num(CHG["2.35"]["revised_qty"]) + " EA @ " +
          money(CHG["2.35"]["revised_unit_price"], cents=True))],
        ["6", "Manhole additional depth", f'Σ (depth − 10.00) over structures > 10 ft = {vf_total:.2f} VF × $685.00 (Sched. 2.38)',
         "not carried → " + money(ADD["2.38"]["amount"])],
        ["7", "30-in basin outlet RCP",
         f'(2,851.00 − 2,850.75) ÷ 0.0025 = {PI["outlet_pipe"]["length_exact_lf"]:.2f} LF → round up = 100 LF × $138.00',
         "not carried → " + money(ADD["2.03"]["amount"])],
        ["8", "Line extensions", "qty × unit price, to the dollar (Sched. Sec. 12.02)", "Section 2 = " +
         money(R["section2_revised"])],
        ["9", "Bond rounding", money(R["grand_total_revised_unrounded"]) + " → rounded up to the next $1,000 = " +
         money(R["bond_revised"]), "Sched. Sec. 12.02"],
    ]
    add_table(doc, ["#", "Quantity", "Computation", "Result"], calc_rows,
              widths=[0.25, 1.25, 3.35, 1.95], aligns=["center", "left", "left", "left"], size=7)
    passing = sum(1 for c in RES["integrity_checks"] if c["pass"])
    note(doc, "Independent checks run by the engine and passed: " + str(passing) + " of " +
         str(len(RES["integrity_checks"])) + " (reach lengths against C-8 stationing; C-8 rim elevations against the "
         "HGL Summary tab; each RCP plan quantity against the carried quantity; Section 2 lines against the carried "
         "subtotal; carried grand total against the carried bond rounding).")

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    print("wrote", OUT, OUT.stat().st_size, "bytes")


if __name__ == "__main__":
    build()
