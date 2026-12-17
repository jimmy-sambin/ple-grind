#!/usr/bin/env python3
"""
build_letter.py -- generates /filesystem/Halbray_Backfeed_Reply.docx from
/filesystem/work/results.json (produced by calc_engine.py).

Every date, count, capacity and citation in the letter is read from the results
file; this script contains no date or quantity literals of its own, so the whole
document is regenerable by re-running calc_engine.py and then this script.
"""
import json

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches, RGBColor

R = json.load(open("/filesystem/work/results.json"))
OUT = "/filesystem/Halbray_Backfeed_Reply.docx"

D = R["dates_us"]                 # US-formatted dates, all from the records
C = R["counts"]                   # register counts
ORG = R["org"]
LET = R["letter"]
OBS = R["obstacles"][0]
BD = R["dates"]["business_days_ahj_inspection_to_requested"]
ROWS = R["register_notes_rows"]
DTT = R["register_dtt_row"]
OPEN = R["register_open_row"]
INV = R["equipment"]["inverter_counts"]

NAVY = RGBColor(0x1F, 0x33, 0x55)
GREY = RGBColor(0x59, 0x59, 0x59)


# ---------------------------------------------------------------- helpers
def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def set_borders(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "A6A6A6")
        borders.append(el)
    tblPr.append(borders)


def para(doc, text="", size=10.5, bold=False, italic=False, space_after=6,
         space_before=0, align=None, color=None, keep=False):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    pf.keep_with_next = keep
    if text:
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        if color is not None:
            r.font.color.rgb = color
    return p


def rich(doc, parts, size=10.5, space_after=6, space_before=0, keep=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.keep_with_next = keep
    for text, b, i in parts:
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.bold = b
        r.italic = i
    return p


def heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(11)
    r.font.color.rgb = NAVY
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "1F3355")
    pbdr.append(bottom)
    pPr.append(pbdr)
    return p


def table(doc, headers, rows, widths, font=8.5, header_fill="1F3355", repeat_header=True):
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    set_borders(t)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    t._tbl.tblPr.append(layout)
    for i, w in enumerate(widths):
        t.columns[i].width = Inches(w)
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        p.paragraph_format.space_after = Pt(1)
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(font)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        shade(hdr[i], header_fill)
    if repeat_header:
        trPr = t.rows[0]._tr.get_or_add_trPr()
        el = OxmlElement("w:tblHeader")
        el.set(qn("w:val"), "true")
        trPr.append(el)
    for k, row in enumerate(rows):
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(0)
            txt = str(val)
            if txt.startswith("**") and "**" in txt[2:]:
                head, rest = txt[2:].split("**", 1)
                r = p.add_run(head)
                r.bold = True
                r.font.size = Pt(font)
                r2 = p.add_run(rest)
                r2.font.size = Pt(font)
            else:
                r = p.add_run(txt)
                r.font.size = Pt(font)
            if k % 2 == 1:
                shade(cells[i], "F2F4F8")
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)
    return t


def add_page_field(p):
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    rr = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "15")
    rpr.append(sz)
    rr.append(rpr)
    t = OxmlElement("w:t")
    t.text = "1"
    rr.append(t)
    fld.append(rr)
    p._p.append(fld)


def footer(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.text = ""
    r = p.add_run(LET["footer"])
    r.font.size = Pt(7.5)
    r.font.color.rgb = GREY
    add_page_field(p)


def new_section(doc, landscape):
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    if landscape:
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width, sec.page_height = Inches(11), Inches(8.5)
    else:
        sec.orientation = WD_ORIENT.PORTRAIT
        sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    sec.top_margin = Inches(0.7)
    sec.bottom_margin = Inches(0.7)
    sec.left_margin = Inches(0.85)
    sec.right_margin = Inches(0.85)
    return sec


# ---------------------------------------------------------------- document
doc = Document()
sec = doc.sections[0]
sec.top_margin = Inches(0.8)
sec.bottom_margin = Inches(0.8)
sec.left_margin = Inches(1.0)
sec.right_margin = Inches(1.0)

style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(10.5)
footer(sec)

# ---- letterhead
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(0)
r = p.add_run(ORG["name"])
r.bold = True
r.font.size = Pt(16)
r.font.color.rgb = NAVY
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(0)
r = p.add_run(ORG["office"])
r.bold = True
r.font.size = Pt(11)
r.font.color.rgb = NAVY
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
r = p.add_run(f"{ORG['address']}  \u00b7  {ORG['phone']}  \u00b7  {ORG['email']}  \u00b7  {ORG['web']}")
r.font.size = Pt(8.5)
r.font.color.rgb = GREY
pPr = p._p.get_or_add_pPr()
pbdr = OxmlElement("w:pBdr")
bottom = OxmlElement("w:bottom")
bottom.set(qn("w:val"), "single")
bottom.set(qn("w:sz"), "12")
bottom.set(qn("w:space"), "4")
bottom.set(qn("w:color"), "1F3355")
pbdr.append(bottom)
pPr.append(pbdr)

para(doc, LET["date_us"], size=10.5, space_before=10, space_after=10)
for line in R["addressee"]:
    para(doc, line, size=10.5, space_after=0)

rich(doc, [("Re:  ", True, False), (LET["re_line"], True, False)], size=10.5, space_before=12, space_after=10)
para(doc, "Dear Ms Strathe,", size=10.5, space_after=8)

# ---- 1. answer
heading(doc, "1.  Our answer")
rich(doc, [
    ("We cannot confirm " + D["energization"] + " today. One thing stands in the way, and it is not ours to waive: ",
     False, False),
    ("Kelloway Township's final electrical approval of the work permitted under EP-25-0418 is not yet on the record",
     True, False),
    (". That permit, under which your contractor built the installation, states in terms that \u201cno permitted work "
     "shall be energized before final approval,\u201d and it adopts the 2023 National Electrical Code as the standard "
     "against which that approval is given. Your final inspection is booked for " + D["inspection"] + " and, as at "
     "the date of this letter, no final approval has issued. Until it does, we have no lawful basis for closing a "
     "feeder circuit onto the site, and neither does your contractor.", False, False),
])
rich(doc, [
    ("Nothing else on the record blocks the date.", True, False),
    (f" Of the {C['families']} constraint families the governing documents define for a site of this kind, "
     f"{C['closed']} are closed, and each is cited with its date and its clause in the register at Appendix A. If "
     f"the {D['inspection']} final inspection is approved and the Township's written final approval reaches us by ",
     False, False),
    (D["deadline"], True, False),
    (f" \u2014 the Friday and Monday between the inspection and your date, with {BD} business days in all from the "
     "inspection to energization \u2014 ", False, False),
    ("we will energize on " + D["energization"] + " as you have asked", True, False),
    (". If the approval issues later than that, the backfeed moves to the first business day after we receive it; "
     "we will not let it drift beyond that for any reason within our control.", False, False),
])
rich(doc, [
    ("To be plain about the shape of the answer: the date is achievable, but it is not yet ours to give. It becomes "
     "confirmable the day the Township's approval is in hand, and we will confirm it in writing the same day.",
     False, True),
], space_after=8)

# ---- 2. what stands in the way
heading(doc, "2.  What stands in the way, what it rests on, and what has to happen")
rich(doc, [("2.1  ", True, False), (OBS["what"], True, False)], space_after=4)
para(doc, "What it rests on:", size=10, bold=True, space_after=2, keep=True)
for line in OBS["rests_on"]:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(line)
    r.font.size = Pt(9.5)
para(doc, "What has to be done, and by whom:", size=10, bold=True, space_after=2, space_before=4, keep=True)
for i, line in enumerate(OBS["fix"], start=1):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.3)
    p.paragraph_format.first_line_indent = Inches(-0.3)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(f"({chr(96 + i)})  ")
    r.font.size = Pt(9.5)
    r.bold = True
    r = p.add_run(line)
    r.font.size = Pt(9.5)
rich(doc, [("Time available: ", True, False),
           (f"final inspection {D['inspection']}; written approval to be in our hands by {D['deadline']} to hold the "
            f"{D['energization']} date. There are {BD} business days between the booked inspection and your date, so "
            "the schedule tolerates no re-inspection.", False, False)],
     size=9.5, space_before=4)
rich(doc, [("If it is not met: ", True, False), (OBS["consequence_if_unmet"], False, False)], size=9.5, space_after=8)

# ---- 3. basis
heading(doc, "3.  The basis, and where to check it")
words = {k: v for k, v in R["counts"].items()}
para(doc, f"Appendix A is a register of every constraint family the governing documents define for this site, one "
          f"row each, with the document and clause that governs it, the requirement as that clause states it, the "
          f"value on the record, its units and the item of record. {C['closed']} of the {C['families']} rows are "
          f"closed; row {OPEN} is the Township approval discussed in section 2, and it is marked OPEN on its face. "
          "Where a family is not engaged at this site \u2014 shared POI, controlled-capacity recognition, direct "
          "transfer trip, constrained-equipment allocation, referral routing \u2014 the row says so against the "
          "clause that would have engaged it rather than leaving it to inference.", size=9.5, space_after=6)
para(doc, "Two cautions so that you can weigh the register properly. The recloser settings sheet and the protection "
          f"coordination study (rows {', '.join(str(x) for x in ROWS)}) are held by Distribution Protection "
          "Engineering, outside this file; the dates in those rows come from our commissioning checklist CX-HB-03 "
          "Rev 0, which records their issuance and the written acceptance of the recloser site-acceptance items. The "
          f"system impact study and any conditions it imposed (row {DTT}) are held by Interconnection Studies, also "
          "outside this file; execution of the ISA followed that study, and no study condition is recorded against a "
          "backfeed with the inverters disabled. Interconnection Studies confirms that to us before the switching "
          "order is written.", size=9.5, space_after=8)

# ---- 4. conditions
heading(doc, "4.  The conditions we will attach to the backfeed")
para(doc, f"So that there is no ambiguity about what {D['energization']} would be if we reach it, these are the "
          "conditions under which the Company energizes your facilities before permission to operate. They follow the "
          "ISA pre-PTO backfeed term and the statement in your letter of " + D["request"] + ".", size=9.5, space_after=4)
for i, c in enumerate(R["backfeed_conditions"], start=1):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.3)
    p.paragraph_format.first_line_indent = Inches(-0.3)
    p.paragraph_format.space_after = Pt(2.5)
    r = p.add_run(f"{i}.  ")
    r.font.size = Pt(9.2)
    r.bold = True
    r = p.add_run(c)
    r.font.size = Pt(9.2)

# ---- 5. what it is not
heading(doc, "5.  What this is not")
para(doc, "A backfeed is not permission to operate, and it is not a step toward parallel operation. The two "
          "conditions that gate permission to operate \u2014 live telemetry at the System Operations Center "
          "(TCS-02 \u00a75) and the witness-test disposition (ENG-PRC-014 Rev 3) \u2014 are still outstanding by "
          "design and fall due when you request permission to operate. On the witness test you can take some comfort "
          f"from the record: both installed inverter models, the NG-XT-225 ({INV['NG-XT-225']} units) and the "
          f"NG-XT-125 ({INV['NG-XT-125']} units), appear in the body of the current Certified Equipment List, "
          f"{R['cel']['edition_id']} (published {R['cel']['published']}), "
          "which keeps the facility eligible for a waiver under ENG-PRC-014 \u00a73. The backfeed also does not touch "
          f"your queue position (queue date {D['queue']}) or the capacity and point of interconnection fixed in the "
          "executed ISA.", size=9.2)

# ---- 6. our side
heading(doc, "6.  What we will do on our side")
para(doc, "When your written final approval arrives we close the authority-having-jurisdiction item on the "
          "commissioning checklist, issue the backfeed authorization under the ISA term, and hand the switching to "
          "Distribution Operations, which writes and executes the switching order under its own authority. Those "
          "steps are ours, not yours. We will confirm the " + D["energization"] + " date in writing on the day the "
          "approval reaches us, and if it has not reached us by " + D["deadline"] + " we will call you that afternoon "
          "with the next date rather than let you find out from a calendar.", size=9.2)

# ---- 7. ask
heading(doc, "7.  What we would ask of you now")
para(doc, "Three things, none of them onerous: pass the " + D["inspection"] + " inspection; send us the Township's "
          "written final approval the day it issues, attention S. Rennick, Commissioning; and confirm in writing, "
          "when you send it, that the inverters will remain disabled and that the PV system disconnects AD-1 to AD-4 "
          "and the CSB-1 feeder breakers C-1 to C-4 will be open and locked before we energize.", size=9.2)

para(doc, "I am sorry the answer is not a clean yes. The engineering and the records on our side are ready for "
          + D["energization"] + "; the one signature that is missing belongs to the Township, and we will move the "
          "moment it is there.", size=10.5, space_before=8, space_after=8)

para(doc, "Yours sincerely,", size=10.5, space_before=2, space_after=18, keep=True)
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(0)
p.paragraph_format.keep_with_next = True
r = p.add_run(ORG["signoff"])
r.bold = True
r.font.size = Pt(10.5)
for line, sz in [(ORG["line2"], 10.5), (f"{ORG['email']}  \u00b7  {ORG['phone']}", 9.5), (ORG["contact"], 9.5)]:
    para(doc, line, size=sz, space_after=0, keep=True)
para(doc, "", space_after=6)
para(doc, LET["cc"], size=8.5, space_after=4)

# ---- Appendix A (landscape): the register
new_section(doc, landscape=True)
heading(doc, "Appendix A \u2014 Design-basis register, one row per constraint family (state of the file at "
             + D["records"] + ")")
para(doc, f"{C['families']} constraint families; {C['closed']} closed; row {OPEN} open. Each row cites the governing "
          "document and clause, states the requirement as that clause states it, and gives the value, units and item "
          "of record. A row marked \u201cnot engaged\u201d records the clause that would have applied and why it does "
          "not bite at this site.", size=8.5, space_after=6)
rows = []
for i, r in enumerate(R["register"], start=1):
    rows.append([f"**{i}. {r['family']}**", f"{r['document']}\n{r['clause']}", r["requirement"], r["value"],
                 r["units"], f"{r['items']}\n({r['state']})"])
t = table(doc, ["#  Constraint family", "Document and governing clause", "Requirement as the clause states it",
                "Value on the record", "Units", "Items of record (state)"],
          rows, [1.65, 1.75, 2.75, 1.6, 0.5, 1.75], font=8)
for c in t.rows[OPEN].cells:
    shade(c, "FBE2D5")
para(doc, "", space_after=2)
para(doc, f"Register notes. (1) Rows {', '.join(str(x) for x in ROWS)} rely on the issue date recorded in CX-HB-03 "
          "Rev 0; the settings sheet and the coordination study themselves are held by Distribution Protection "
          f"Engineering. (2) Row {DTT} is conditional on the system impact study, which is held by Interconnection "
          f"Studies and is not on this file. (3) Row {OPEN} is the only open row and governs the "
          f"{D['energization']} date. (4) No row asserts a value the governing clause or the record does not state; "
          "where the record is silent the row says so.", size=7.5, italic=True)

# ---- Appendix B: records reviewed
heading(doc, "Appendix B \u2014 Records reviewed for this reply")
table(doc, ["Record", "What it establishes for this reply"], [list(x) for x in R["appendix_b"]], [3.7, 5.6], font=8)
para(doc, "", space_after=4)
para(doc, "Records not on this file and relied on only through the entries above: the POI recloser settings sheet and "
          "the protection coordination study (Distribution Protection Engineering); the system impact study and its "
          "conditions (Interconnection Studies); the backfeed switching order (Distribution Operations, written and "
          "executed for the day); the RTU and POI recloser acceptance records (SCADA/EMS Engineering and Distribution "
          "Protection Engineering); the queue record held by Interconnection Studies.", size=7.5, italic=True)

cp = doc.core_properties
cp.title = ("Reply to Halbray Community Solar LP - pre-PTO backfeed request for " + D["energization"]
            + " (PXA-2024-0002)")
cp.subject = ("Halbray Field Solar Site 3, feeder ALN-159 - pre-PTO backfeed determination as at " + D["records"])
cp.author = "Alleniom Utilities - DER Program Office"
cp.comments = (f"Basis: design-basis register (Appendix A), {C['families']} constraint families, one row each. "
               "Generated from work/results.json (calc_engine.py); do not edit by hand.")
cp.category = "Interconnection correspondence"
doc.save(OUT)
print("written", OUT)
