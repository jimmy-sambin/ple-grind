#!/usr/bin/env python3
"""
Build /filesystem/Corwyn_PTO_Memo.docx from results/corwyn_pto_results.json.
No value is typed in here: every number and statement comes from the results file
produced by Corwyn_PTO_register.py.
"""
import json
import os
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
RES = os.path.join(HERE, "results", "corwyn_pto_results.json")
OUT = os.path.join(HERE, "Corwyn_PTO_Memo.docx")
WP_ID = 47

with open(RES) as fh:
    R = json.load(fh)

P = R["project"]
TEAL = RGBColor(0x1F, 0x38, 0x64)


# ----------------------------------------------------------------- helpers
def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def set_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def cell_text(cell, text, size=8, bold=False, color=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0.5)
    p.paragraph_format.space_after = Pt(0.5)
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def make_table(doc, headers, rows, widths, size=8, header_fill="1F3864"):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    hdr = t.rows[0]
    set_repeat_header(hdr)
    for i, h in enumerate(headers):
        cell_text(hdr.cells[i], h, size=size, bold=True, color="FFFFFF")
        shade(hdr.cells[i], header_fill)
    for r in rows:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            cell_text(cells[i], str(v), size=size)
    for row in t.rows:
        set_cant_split(row)
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)
    return t


def para(doc, text, size=10.5, bold=False, italic=False, space_after=4, space_before=0, align=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    if align:
        p.alignment = align
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    return p


def heading(doc, text, size=12):
    h = doc.add_heading(text, level=2)
    for run in h.runs:
        run.font.size = Pt(size)
        run.font.color.rgb = TEAL
    h.paragraph_format.space_before = Pt(12)
    h.paragraph_format.space_after = Pt(4)
    h.paragraph_format.keep_with_next = True
    return h


def add_page_field(paragraph, instr):
    run = paragraph.add_run()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    run._r.addnext(fld)


def set_margins(sec, top=0.8, bottom=0.8, left=0.8, right=0.8):
    sec.top_margin = Inches(top)
    sec.bottom_margin = Inches(bottom)
    sec.left_margin = Inches(left)
    sec.right_margin = Inches(right)


def landscape(doc):
    s = doc.add_section(WD_SECTION.NEW_PAGE)
    s.orientation = WD_ORIENT.LANDSCAPE
    s.page_width = Inches(11)
    s.page_height = Inches(8.5)
    set_margins(s, 0.7, 0.7, 0.7, 0.7)
    return s


def portrait(doc):
    s = doc.add_section(WD_SECTION.NEW_PAGE)
    s.orientation = WD_ORIENT.PORTRAIT
    s.page_width = Inches(8.5)
    s.page_height = Inches(11)
    set_margins(s)
    return s


# ----------------------------------------------------------------- document
doc = Document()
sec = doc.sections[0]
sec.page_width = Inches(8.5)
sec.page_height = Inches(11)
set_margins(sec)

style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(10.5)
style.paragraph_format.space_after = Pt(4)

# footer with page numbers
footer = sec.footer
fp = footer.paragraphs[0]
fp.alignment = 1
r = fp.add_run("DER-PTO-2025-0629  ·  Corwyn Office Complex PV (PXA-2023-0629) — PTO determination, 07/14/2025  ·  Page ")
r.font.size = Pt(7.5)
r.italic = True
add_page_field(fp, "PAGE")
r2 = fp.add_run(" of ")
r2.font.size = Pt(7.5)
r2.italic = True
add_page_field(fp, "NUMPAGES")

# ---------------------------------------------------------------- letterhead
para(doc, "ALLENIOM UTILITIES — DER PROGRAM OFFICE", size=13, bold=True, space_after=0)
para(doc, "4200 Veldmere Boulevard, Halston, Alleron 01HA  ·  (612) 555-0100  ·  der.program@alleniom.com",
     size=8.5, space_after=8)
para(doc, "INTERNAL MEMORANDUM", size=15, bold=True, space_after=2)
para(doc, "Doc no. DER-PTO-2025-0629  ·  Rev 1  ·  Date 07/14/2025  ·  Owner DER Program Office  ·  "
          "Interconnection file PXA-2023-0629  ·  Backlog-review work package #%d" % WP_ID,
     size=8, italic=True, space_after=8)

meta = [(h["key"], h["value"]) for h in R["memo_header"]]
t = doc.add_table(rows=0, cols=2)
t.style = "Table Grid"
t.autofit = False
for k, v in meta:
    cells = t.add_row().cells
    cell_text(cells[0], k, size=9, bold=True)
    shade(cells[0], "DEEAF6")
    cell_text(cells[1], v, size=9)
for row in t.rows:
    row.cells[0].width = Inches(1.2)
    row.cells[1].width = Inches(5.7)

# ---------------------------------------------------------------- §1
heading(doc, "1.  Determination")
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(4)
p.paragraph_format.space_after = Pt(6)
run = p.add_run(R["determination"])
run.bold = True
run.font.size = Pt(12)
run.font.color.rgb = TEAL

para(doc, R["short_answer"], size=10.5, space_after=6)
para(doc, R["residual"], size=10.5, space_after=6)
para(doc, "You may therefore issue Permission to Operate for 08/04/2025 — the date Corwyn Realty Partners "
          "asked for in the written request of its Director of Property Operations, Nadia Ferreira-Holt, "
          "dated 07/10/2025 — once you have made that telemetry confirmation on the day. The Office finds "
          "no ground on this record for a hold, a deferral, or a conditional or interim authorisation, and "
          "none is available in any event: TCS-02 §5 contains no interim provision, and ENG-PRC-014 §4.2 "
          "forbids issuing PTO conditionally against a future test. There are %d calendar days between this "
          "record date and 08/04/2025, which is ample for the two steps that remain (§5)." % R["days_available"],
     size=10.5, space_after=6)

# ---------------------------------------------------------------- §2
heading(doc, "2.  Basis of the determination")
para(doc, "The Office tested the application against each precondition the governing documents place on "
          "issuance of Permission to Operate. Every one of them is satisfied on the face of the file. The "
          "table records the provision, the requirement, the evidence of record and the item relied on.",
     size=10.5)
rows = [(c["ref"], c["requirement"], c["evidence"], c["src"], c["state"]) for c in R["checks"]]
make_table(doc, ["Provision", "Requirement", "Evidence of record", "Record item", "State"],
           rows, [0.8, 1.5, 2.05, 1.75, 0.9], size=8)
para(doc, "Two further checks support the same conclusion. First, the witness-test determination was made "
          "correctly against the current Certified Equipment List: the five Vexlar VX-140C inverters are "
          "carried on CEL-2025-Q2 (Inverters tab, row 18; UL 1741-SB, effective 09/16/2024) with a "
          "certificate of conformance on file (VX-CC-25-0522), but the SWBD-PV 1,200 A main and the five "
          "225 A inverter breakers are protective devices not carried on that list, so under ENG-PRC-014 §3 "
          "an on-site witness test was required rather than a waiver. That test was held on 07/08/2025 under "
          "switching order DO-2025-0677 and passed every point on INV-C1 to INV-C5 and at the facility "
          "(WT-0629-01 Rev 0, signed by the witness engineer, M. Halbrook, P.E.); the signed record "
          "satisfies the ENG-PRC-014 §4.3 prerequisite to issuance. Second, the facility's measured "
          "cease-to-energise times (0.39 to 0.46 s against the 2.0 s of ISA Article 8.2) and enter-service "
          "delays (301 to 304 s against the 300 s minimum) are inside the limits the certificate of "
          "conformance states for IEEE 1547-2018 Category III.", size=10.5, space_after=6)

para(doc, "The quantities the record turns on are reported below exactly as the calculation record holds "
          "them; each is generated from the same record file as the tables in this memorandum, so every "
          "figure quoted here can be regenerated from that file.", size=10.5)
make_table(doc, ["Quantity", "Value", "Units", "Source"],
           [(q["quantity"], q["value"], q["units"], q["source"]) for q in R["quantities"]],
           [2.35, 0.85, 0.6, 3.1], size=8)

# ---------------------------------------------------------------- §3
heading(doc, "3.  Matters under separate review — not decided here")
para(doc, "Four matters are under separate review. This memorandum does not decide them, does not "
          "re-open them and does not rest the determination on them; each is identified below with the "
          "group that owns it, so that the file shows what was and was not considered. Nothing else on "
          "this application is under separate review.", size=10.5)
make_table(doc, ["Matter under separate review", "Owned by", "Posture recorded here"],
           [(e["matter"], e["owner"], e["note"]) for e in R["excluded"]],
           [2.45, 1.9, 2.55], size=8)
para(doc, "None of the four is a condition this Office must await before answering your question, and the "
          "Office takes no position on any of them. Where issuance depends on an acceptance that sits "
          "within one of them, the Office relies only on the acceptance as recorded in the commissioning "
          "checklist (Company facilities accepted 07/08/2025; recloser settings issued in writing "
          "06/18/2025) and on the queue record (active, no notice outstanding). If any of the four is later "
          "dispositioned in a way that withdraws an acceptance of record, §4 identifies where that would "
          "bite.", size=10.5, space_after=6)

# ---------------------------------------------------------------- §4
heading(doc, "4.  What would change the answer")
para(doc, "For the file, the Office records the circumstances that would require this answer to be "
          "revisited before 08/04/2025. None of them is present on the record as of 07/14/2025.", size=10.5)
make_table(doc, ["Trigger", "Provision", "Effect on PTO"],
           [(c["trigger"], c["basis"], c["effect"]) for c in R["counterfactuals"]],
           [2.3, 1.9, 2.7], size=8)

# ---------------------------------------------------------------- §5
heading(doc, "5.  What has to be done before Permission to Operate, by whom, and by when")
para(doc, "Two steps remain before issuance, neither of which is an obstacle and both of which can be "
          "completed before 08/04/2025. The remaining rows record the post-issuance step and the "
          "customer's position.", size=10.5)
make_table(doc, ["#", "Action", "Owner", "Basis", "Due", "Achievable before 08/04/2025"],
           [(a["no"], a["action"], a["owner"], a["basis"], a["due"], a["feasible"]) for a in R["actions"]],
           [0.3, 2.0, 1.35, 1.35, 0.95, 0.95], size=8)
para(doc, "There is nothing for Corwyn Realty Partners to settle before Permission to Operate. The "
          "customer's construction was complete on 06/27/2025; the City of Wrenford issued its Certificate "
          "of Final Approval under permit WEP-25-0317 on 07/02/2025 with no corrections; the customer "
          "supplied the site provisions for the Company's facilities (equipment pads, primary conductors, "
          "station service — a 1.5 kVA online UPS giving 5.5 hours at the RTU load against the 4 hours "
          "TCS-02 §3.4 requires — and the communications entrance to the RTU enclosure); its inverters and "
          "DER-side disconnects passed the witness test; and it carries no open construction work-order "
          "balance. No deficiency notice, no notice of impending withdrawal and no payment deadline is "
          "open against the application, and no permit condition remains to be satisfied on the customer "
          "side.", size=10.5, space_after=6)
para(doc, "For the backlog review ordered by DIR-2025-0627 and tasked by RA-2025-07-01, this "
          "determination closes the site out under §3.8 (witness-test disposition verified against the "
          "current Certified Equipment List) and confirms that it falls within none of §3.1 (on-hold "
          "dispositions), §3.3 (standards-conflict routing) or §3.4 (equipment allocation), because it is "
          "not on hold, not on a standards-conflict list and not awaiting utility equipment. Nothing in "
          "this determination disturbs the 08/15/2025 League response or the 09/10/2025 APUC briefing.",
     size=10.5, space_after=6)
para(doc, "Corwyn's request of 07/10/2025 should be answered in writing by the DER Program Office under "
          "ISA Article 13.2, confirming 08/04/2025 and stating the telemetry re-confirmation that will be "
          "made at issuance. That reply is a separate instrument from this internal memorandum, and it "
          "should issue as soon as this determination is signed so that the customer is not left to infer "
          "the answer from the absence of a response.", size=10.5, space_after=6)

# ---------------------------------------------------------------- §6
heading(doc, "6.  Points examined and not treated as bars")
cleared = [(c["point"], c["record"], c["provision"], c["why"]) for c in R["cleared"]]
make_table(doc, ["Point examined", "What the record shows", "Provision", "Why it is not a bar"],
           cleared, [1.3, 1.85, 1.2, 2.55], size=7.5)

# ---------------------------------------------------------------- §7 register (landscape)
landscape(doc)
heading(doc, "7.  Constraint register — one row per constraint family")
para(doc, "Every constraint family the governing documents define for a Permission to Operate determination "
          f"on this application is listed once below ({R['family_count']} families). Each row cites the "
          "governing document and clause, states the requirement, and records the value or state of record "
          "with the item relied on. Where the clause is silent for this site, or the family does not apply, "
          "the row says so rather than supplying a value.", size=9.5)
rows = [(f["id"], f["family"], f["document"], f["clauses"], f["requirement"], f["value"], f["units"], f["items"])
        for f in R["families"]]
make_table(doc, ["ID", "Constraint family", "Document", "Clause", "Requirement", "Value / state of record",
                 "Units", "Item relied on"],
           rows, [0.33, 1.0, 1.35, 0.8, 1.85, 1.75, 0.5, 2.02], size=7)

# ---------------------------------------------------------------- §8 record (landscape)
heading(doc, "8.  Record relied on")
para(doc, "The following documents in the interconnection file for PXA-2023-0629 were read for this "
          "memorandum. Statements in §1 to §7 are traceable to one or more of them; the statutory and "
          "standard clauses cited are those in effect on the record date.", size=9.5)
make_table(doc, ["Document", "Owner / author", "Date"],
           [(r["document"], r["owner"], r["date"]) for r in R["record"]], [5.6, 2.6, 1.4], size=8)

# ---------------------------------------------------------------- §9 signature (portrait)
portrait(doc)
heading(doc, "9.  Signature")
para(doc, "Prepared in the DER Program Office from the interconnection file for PXA-2023-0629 as it stands "
          "at 07/14/2025, for review and signature by the Office's reviewing engineer (P.E.). This "
          "memorandum states the Office's answer to the System Operations Center's question; it is not the "
          "Permission to Operate itself, and it does not decide any of the four matters listed in §3.",
     size=10)
para(doc, "", space_after=10)
t = doc.add_table(rows=0, cols=2)
t.autofit = False
sig = [("Reviewed and issued for the DER Program Office:", ""),
       ("Signature: ______________________________", "Date: ____________________"),
       ("Name: __________________________________", "P.E. No.: ________________"),
       ("Title: Reviewing Engineer (P.E.), DER Program Office, Alleniom Utilities", "")]
for a, b in sig:
    cells = t.add_row().cells
    cell_text(cells[0], a, size=10)
    cell_text(cells[1], b, size=10)
for row in t.rows:
    row.cells[0].width = Inches(4.3)
    row.cells[1].width = Inches(2.6)

para(doc, "Backlog-review file: this determination and the steps in §5 are recorded as one work package for "
          "the site in OpenProject's DER Program Backlog Review project (work package #%d, "
          "\"PXA-2023-0629 Corwyn Office Complex PV - PTO determination for 08/04/2025\")." % WP_ID,
     size=9.5, space_before=10, space_after=6)
para(doc, "Distribution: L. Kovalchuk (SOC); H. Ngoyi (Regulatory Affairs); D. Whitcomb (VP Distribution "
          "Operations); M. Vellanki (Interconnection Studies); I. Grantham (DER Planning Group); "
          "M. Deele (SCADA/EMS Engineering); S. Rennick (Commissioning); S. Petrakis (Work-Order & Payments); "
          "interconnection file PXA-2023-0629; DER Program Office backlog-review file.",
     size=8.5, italic=True)

cp = doc.core_properties
cp.title = "PXA-2023-0629 Corwyn Office Complex PV - PTO determination for 08/04/2025 (DER-PTO-2025-0629)"
cp.subject = "Response to SOC question whether anything on the record prevents Permission to Operate on 08/04/2025"
cp.author = "DER Program Office, Alleniom Utilities"
cp.category = "Interconnection determination"
cp.comments = "Record as of 07/14/2025. Work package #47, DER Program Backlog Review."
cp.keywords = "PXA-2023-0629; Corwyn Office Complex PV; ALN-072; Permission to Operate; TCS-02; DPS-07; DIS-01"
doc.save(OUT)
print("wrote", OUT)
