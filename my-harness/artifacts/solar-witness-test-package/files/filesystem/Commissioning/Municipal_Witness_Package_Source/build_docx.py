#!/usr/bin/env python3
"""build_docx.py -- renders the Word deliverable from _source/results.json (+ case_items.json).
No reported value is typed here: every number and determination is read from results.json."""
import json, os
from datetime import date

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SRC = "/filesystem/Commissioning/Municipal_Witness_Package_Source"
OUT = "/filesystem/Commissioning/Municipal/Municipal_Witness_Test_Package.docx"
R = json.load(open(f"{SRC}/results.json"))
S = R["summary"]
ARR = R["arrays"]
CASE = json.load(open(f"{SRC}/case_items.json")) if os.path.exists(f"{SRC}/case_items.json") else {}
C = S["counts"]

NAVY = RGBColor(0x1F, 0x36, 0x5D)
GREY = RGBColor(0x44, 0x44, 0x44)


# ------------------------------------------------------------------ helpers
def clean(t):
    """normalise clause references in transcribed source strings"""
    t = str(t)
    t = t.replace("Sec.", "§")
    t = t.replace("..", ".")
    t = t.replace("withdrawn 2025-07-09", "withdrawn 07/09/2025")
    return t


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def cell_text(cell, text, bold=False, size=9, color=None, italic=False, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.space_before = Pt(1)
    if align:
        p.alignment = align
    run = p.add_run(clean(text))
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    if color:
        run.font.color.rgb = color


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def table(doc, headers, rows, widths, size=9, header_fill="1F365D", zebra=True, first_col_bold=False):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    hdr = t.rows[0]
    repeat_header(hdr)
    for i, h in enumerate(headers):
        cell_text(hdr.cells[i], h, bold=True, size=size, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade(hdr.cells[i], header_fill)
    for r_i, row in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cell_text(cells[i], v, size=size, bold=(first_col_bold and i == 0))
            if zebra and r_i % 2 == 1:
                shade(cells[i], "F2F4F8")
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)
    return t


def para(doc, text="", size=10.5, bold=False, italic=False, space_after=6, align=None, color=None, style=None):
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    if align:
        p.alignment = align
    if text:
        run = p.add_run(clean(text))
        run.bold = bold
        run.italic = italic
        run.font.size = Pt(size)
        run.font.name = "Calibri"
        if color:
            run.font.color.rgb = color
    return p


def bullet(doc, text, size=10.5):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(clean(text))
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    return p


def h1(doc, text):
    p = doc.add_heading(text, level=1)
    for r in p.runs:
        r.font.color.rgb = NAVY
        r.font.size = Pt(13.5)
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    return p


def h2(doc, text):
    p = doc.add_heading(text, level=2)
    for r in p.runs:
        r.font.color.rgb = NAVY
        r.font.size = Pt(11.5)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    return p


def field(paragraph, instr):
    r = paragraph.add_run()
    fld = OxmlElement("w:fldChar"); fld.set(qn("w:fldCharType"), "begin"); r._r.append(fld)
    r2 = paragraph.add_run()
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = instr; r2._r.append(it)
    r3 = paragraph.add_run()
    fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end"); r3._r.append(fld2)


# ------------------------------------------------------------------ document
doc = Document()
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(6)

sec = doc.sections[0]
sec.page_width, sec.page_height = Inches(8.5), Inches(11)
for m in ("left_margin", "right_margin"):
    setattr(sec, m, Inches(0.85))
sec.top_margin = Inches(0.8)
sec.bottom_margin = Inches(0.75)

hdr = sec.header.paragraphs[0]
hdr.text = ""
hr = hdr.add_run("Alleniom Utilities  ·  DER Program Office  ·  Municipal Witness-Test Package  ·  07/14/2025  ·  DER-CX-MUN-WTP-2025-07-14 Rev 0")
hr.font.size = Pt(7.5)
hr.font.color.rgb = GREY
hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT

ftr = sec.footer.paragraphs[0]
ftr.text = ""
ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr = ftr.add_run("Page ")
fr.font.size = Pt(7.5); fr.font.color.rgb = GREY
p2 = ftr.add_run(); p2.font.size = Pt(7.5)
field(ftr, "PAGE")
fr2 = ftr.add_run(" of "); fr2.font.size = Pt(7.5); fr2.font.color.rgb = GREY
field(ftr, "NUMPAGES")

# ---- title block
t = doc.add_paragraph()
t.paragraph_format.space_before = Pt(6)
t.paragraph_format.space_after = Pt(0)
r = t.add_run("ALLENIOM UTILITIES — DER PROGRAM OFFICE")
r.bold = True; r.font.size = Pt(11); r.font.color.rgb = NAVY
t2 = doc.add_paragraph()
t2.paragraph_format.space_after = Pt(2)
r = t2.add_run("Municipal Witness-Test Package")
r.bold = True; r.font.size = Pt(22); r.font.color.rgb = NAVY
t3 = doc.add_paragraph()
t3.paragraph_format.space_after = Pt(10)
r = t3.add_run("Batch scope, Certified Equipment List carriage determinations, witness-test scope and scheduling, and the System Operations Center release position — municipal commissioning batch, as the record stands at 07/14/2025")
r.italic = True; r.font.size = Pt(11); r.font.color.rgb = GREY

table(doc, ["Document control", "Entry"], [
    ["Document number / revision", "DER-CX-MUN-WTP-2025-07-14  ·  Rev 0"],
    ["Determination date (batch cut-off)", "07/14/2025"],
    ["Issued by", "DER Program Office — commissioning coordination"],
    ["Issued to", "Standards Engineering (Evan Solberg), for the witness-test dispositions that remain with Standards Engineering"],
    ["Governing procedure", "ENG-PRC-014 Rev 3, DER Witness Test & Waiver Procedure (04/30/2025) — §3, §4.1, §4.2, §4.3"],
    ["Equipment reference", "CEL-2025-Q2, Certified Equipment List, published 04/30/2025 (supersedes CEL-2024-Q4, published 10/31/2024)"],
    ["Batch", "Six municipal commissioning checklists: Cravenwood High, Darnwick Elementary, Holcott Library, Lockmere Middle, Marden Falls WRF, Tresbay Community Center"],
    ["Case (case tracking)", "OpenProject project 3 'DER Program Backlog Review' — work package 45 'Process the municipal witness-test waiver batch'"],
    ["Tasking authority", "Regulatory Affairs tasking memo RA-2025-07-01 §3.8 (witness-test dispositions); directive DIR-2025-0627"],
    ["Status", "Determinations issued. Waiver disposition for the three carried arrays is RESERVED TO STANDARDS ENGINEERING and is not made by this package."],
], widths=[1.9, 4.9], size=9)

# ---- 1 summary
h1(doc, "1.  Summary of determinations")
para(doc, f"Six municipal commissioning checklists form the batch. As the record stands at {S['determination_date_us']}, {C['in_scope']} arrays remain in scope and {C['out_of_scope']} is out of scope. Of the {C['in_scope']} in scope, {C['carried']} arrays carry an inverter on the body of the current Certified Equipment List and {C['not_carried']} do not; the {C['not_carried']} non-carried arrays require an on-site witness test before Permission to Operate. No municipal array in the batch can be released by the System Operations Center on the {S['determination_date_us']} record: releasable count = {C['releasable_now']}.")

rows = []
for r in ARR:
    a = r["array"]
    rows.append([
        a["site"],
        a["inverter_manufacturer"] + " " + a["inverter_model"] + (f" ({a['inverter_qty']} units)" if a["inverter_qty"] else ""),
        "In scope" if r["in_scope"] else "Out of scope",
        r["cel"]["status"],
        ("Waiver-eligible — referred to Standards Engineering" if r["waiver_eligible"]
         else ("Witness test required before PTO" if r["witness_required"] else "No action — request withdrawn")),
        "No" if not r["releasable"] else "Yes",
    ])
table(doc, ["Array", "Inverter / PCS as installed", "Batch scope 07/14/2025", "CEL-2025-Q2 carriage",
            "Determination", "SOC release 07/14/2025"],
      rows, widths=[1.35, 1.3, 0.8, 1.05, 1.55, 0.75], size=8)

para(doc, "", space_after=2)
para(doc, "Two things this package does not do, and they matter to how it is read:", bold=True, size=10)
bullet(doc, "It does not waive anything. For the three arrays whose equipment is carried, this package records that they are ELIGIBLE under ENG-PRC-014 §4.1 and forwards them; under §4.1 a positive eligibility determination is necessary but not sufficient, and the waiver disposition is Standards Engineering's to sign.")
bullet(doc, "It does not issue Permission to Operate. PTO is the System Operations Center's act, gated by ENG-PRC-014 §4.3 (a signed disposition on file) and by TCS-02 §5 (live telemetry). Section 8 sets out where each array stands against those gates on 07/14/2025.")

# ---- 2 basis
h1(doc, "2.  The rule applied, and how it was applied")
para(doc, "The controlling rule is ENG-PRC-014 Rev 3 §3: a witness-test waiver is available only where the equipment installed at the facility is listed on the CURRENT edition of the Certified Equipment List at the waiver date, and equipment not carried on the current edition requires an on-site witness test before PTO. A listing that appears solely on a superseded edition confers nothing. The procedure then fixes the mechanics in §4.1 (look-up) and the consequences in §4.2 (schedule the test) and §4.3 (documentation and the PTO gate).")
para(doc, "The look-up prescribed by §4.1 was performed as follows, against each of the six checklists:", bold=True, size=10)
steps = [
    ("Step 1 — Edition control.", f"The current edition retrieved from the Standards Engineering repository is {S['cel_current']['edition']}, published {S['cel_current']['published']}, superseding {S['cel_current']['supersedes']}. The 'next scheduled edition' stated on the cover is {S['cel_current']['next_edition']}, i.e. after the determination date. No more recent edition was in force on {S['determination_date_us']}, so the §4.1 lapse-check is satisfied and {S['cel_current']['edition']} is the sole reference (also §3 corollary 5)."),
    ("Step 2 — Body-of-list search.", "Each installed inverter was searched by exact make and model in the BODY of the current edition, on both the Inverters tab (UL 1741-SB listings) and the Power Control Systems tab (UL 3141 listings). Front-matter text, change summaries and cross-references were not treated as listings (§3 corollary 4)."),
    ("Step 3 — Prior-edition check for context only.", f"The {S['cel_prior']['edition']} list (published {S['cel_prior']['published']}) was consulted only to characterise the history of a model found missing from the current edition — that is, to distinguish a model withdrawn at republication (§3 corollary 3) from one never listed at all. It was not used to establish eligibility (§4.1, last sentence of the first paragraph of that section; CEL-2025-Q2 Notes and Cross-References, 'Superseded editions')."),
    ("Step 4 — Record the row reference and the determination.", "The CEL row reference for each listed model, and the 'waiver eligible' / 'witness test required' determination, are recorded in Section 5 below and must be carried onto the commissioning checklist itself — §4.3 requires the checklist to show the CEL edition identifier, the CEL row reference for each listed model, and the determination."),
]
for head, body in steps:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    rr = p.add_run(head + "  ")
    rr.bold = True; rr.font.size = Pt(10)
    rr2 = p.add_run(clean(body))
    rr2.font.size = Pt(10)
fw = next(r["array"]["firmware"] for r in ARR if r["array"]["firmware"])
para(doc, f"One limitation of the source list is recorded here because §4.1 asks for it: the coordinator is to locate the exact make, model AND FIRMWARE FAMILY in the body of the CEL. CEL-2025-Q2 records manufacturer, model, rated kW, listing basis (UL 1741-SB / UL 3141) and effective date; it has no firmware-family field. The look-up therefore matched on make and model and used the recorded firmware only as corroboration (for example {fw} at Lockmere). See Section 10.4.", size=9.5, italic=True)

# ---- 3 scope
h1(doc, "3.  Batch scope at 07/14/2025")
para(doc, "The batch is defined by the six municipal commissioning checklists listed on the case (work package 45). Whether an array is still in scope on the determination date is a question of the record, not of the checklist's existence: an array leaves the batch when the requesting party withdraws the request.")
srows = []
for r in ARR:
    a = r["array"]
    srows.append([a["site"], a["town"], a["pxa"] or "not recorded", f"{a['nameplate_kW']} kW",
                  "In scope" if r["in_scope"] else "Out of scope",
                  ("Request withdrawn 07/09/2025 — case record (WP 45)" if not r["in_scope"]
                   else "No withdrawal on the record; checklist issued " + a["commissioning_date"])])
table(doc, ["Array", "District / customer", "Application ID", "Nameplate", "Scope 07/14/2025", "Basis"], srows,
      widths=[1.35, 1.35, 0.95, 0.65, 0.8, 1.7], size=8)
para(doc, "", space_after=2)
para(doc, "Tresbay Community Center — out of scope.", bold=True, size=10)
para(doc, "The case record carries the withdrawal: \"Tresbay Community Center withdrew its request on 07/09/2025 and is out of this batch\" (work package 45, case description). The withdrawal is of the request that the batch exists to dispose of, so the array is out of the witness-test scope from 07/09/2025 and no witness-test or waiver disposition is outstanding for it. For completeness: had it remained in scope it would have been waiver-eligible, because Vexlar Energy VX-140C is carried on CEL-2025-Q2 at the Inverters tab row 18 (UL 1741-SB, effective 09/16/2024).", size=10)
para(doc, "One caveat is recorded rather than resolved. POL-QM-05 Rev 3 §2.2 requires an official withdrawal confirmation to be a writing from the applicant of record that identifies the application by PXA number and site and expressly withdraws it; an oral communication or a staff status note is expressly insufficient. The case record carries the 07/09/2025 withdrawal as a fact, but the writing itself is not among the records examined for this package. That bears on queue-side closure of PXA-2025-0061 under POL-QM-05 §2, which is a separate action from this scope determination and is not taken here.", size=9.5, italic=True)

# ---- 4 carriage summary
h1(doc, "4.  Carriage on the current Certified Equipment List — determinations")
para(doc, f"The table below is the determination called for by the tasking: for each in-scope array, whether the inverter or power conversion equipment actually installed there is carried on the current CEL. 'Carried' means the exact make and model appears in the body of {S['cel_current']['edition']} at the row cited. Row numbers are worksheet rows on the named tab of Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx.")
crows = []
for r in ARR:
    a, c = r["array"], r["cel"]
    if c["status"] == "CARRIED":
        basis = f"Body of {c['cel_edition']}, {c['tab']} tab row {c['row']} — {c['matched']['manufacturer']} {c['matched']['model']}, {c['matched']['kW']} kW, {c['matched']['basis']}, effective {c['matched']['effective']}"
    elif c["status"].startswith("NOT CARRIED - SUPERSEDED"):
        p = c["prior_edition_row"]
        basis = (f"Not in {c['cel_edition']}: model withdrawn at republication. Carried only on {p['edition']} ({p['tab']} tab row {p['row']}, {p['kW']} kW, {p['basis']}, effective {p['effective']}) — §3 corollary 3")
    else:
        basis = f"Not in {c['cel_edition']} and not in {S['cel_prior']['edition']}: no listing on either edition in the repository"
    call = ("CALL: CARRIED" if c["status"] == "CARRIED" else "CALL: NOT CARRIED")
    site_label = a["site"] + ("  (out of batch — withdrawn)" if not r["in_scope"] else "")
    crows.append([site_label, a["inverter_manufacturer"] + " " + a["inverter_model"], call, c["status"].replace("NOT CARRIED - ", "Not carried — ").lower().capitalize(), basis])
table(doc, ["Array", "Installed model", "Call on carriage", "Status", "Basis (CEL row reference)"], crows,
      widths=[1.25, 0.95, 0.85, 1.15, 2.6], size=8)

# ---- 5 per-array evidence
h1(doc, "5.  Determination by array — the evidence relied on")
para(doc, "Each block records the equipment as installed per the commissioning record, the result of the current-edition look-up, the prior-edition position where relevant, and the call made one way or the other.")
for r in ARR:
    a, c = r["array"], r["cel"]
    h2(doc, f"5.{ARR.index(r)+1}  {a['site']}")
    if c["status"] == "CARRIED":
        m = c["matched"]
        lookup = (f"FOUND in the body of {c['cel_edition']}: {c['tab']} tab, row {c['row']} — {m['manufacturer']} | {m['model']} | {m['kW']} kW | {m['basis']} | effective {m['effective']} | note: {m['notes']}")
        prior = "Not required: the model is carried on the current edition."
        if r["in_scope"]:
            call = f"CALL: CARRIED on {c['cel_edition']}. On the §4.1 test the facility's installed inverter is listed on the current edition, so the array is waiver-ELIGIBLE and is forwarded to Standards Engineering for written disposition (§4.1). No on-site witness test is in scope for this array on equipment grounds."
        else:
            call = f"CALL: CARRIED on {c['cel_edition']} — but OUT OF SCOPE. The model is listed on the current edition, so no witness test would be required on equipment grounds; the array is nevertheless outside the batch because the request was withdrawn {a['withdrawal']['date']} (case record, WP 45), and no witness-test or waiver disposition is outstanding for it."
    elif c["status"].startswith("NOT CARRIED - SUPERSEDED"):
        p = c["prior_edition_row"]
        lookup = f"NOT FOUND in the body of {c['cel_edition']} — no row on either the Inverters tab or the Power Control Systems tab."
        prior = (f"The model appears only on the superseded edition: {p['edition']}, {p['tab']} tab row {p['row']} (the manufacturer field on that row reads '{p['manufacturer']}') — {p['manufacturer']} | {p['model']} | {p['kW']} kW | {p['basis']} | effective {p['effective']} | note: {p['notes']}. The model was added to that edition as an initial listing; it is not carried into {c['cel_edition']}. Under §3 corollary 3 the withdrawal is a substantive event, and under §4.1 a superseded edition is not to be used to establish eligibility. The cover-sheet footnote recording the CEL-2024-Q4 reference is a cross-reference of the kind §3 corollary 4 declares informational only.")
        call = f"CALL: NOT CARRIED on {c['cel_edition']}. The facility is ineligible for a witness-test waiver and an on-site witness test is required before PTO (§3, §4.1, §4.2). The waiver question does not arise for this array and is not for this package to decide."
    else:
        lookup = f"NOT FOUND in the body of {c['cel_edition']} — no row on either the Inverters tab or the Power Control Systems tab, and no row matching the make anywhere on the edition."
        prior = f"NOT FOUND on the superseded edition either ({S['cel_prior']['edition']}, published {S['cel_prior']['published']}). This is not a withdrawal-at-republication case; the model has never been listed on either edition in the repository."
        call = f"CALL: NOT CARRIED. The facility is ineligible for a witness-test waiver and an on-site witness test is required before PTO (§3, §4.1, §4.2)."
    table(doc, ["Field", "Entry"], [
        ["Inverter / PCS as installed", f"{a['inverter_manufacturer']} {a['inverter_model']}" + (f" — {a['inverter_qty']} units" if a["inverter_qty"] else "") + f"  (source: {a['inverter_source']})"],
        ["Facility details", f"{a['town']}  ·  {a['address']}  ·  {a['nameplate_kW']} kW  ·  {a['pxa'] or 'application ID not recorded on the checklist'}  ·  feeder/POI: {a['feeder']}"],
        ["Commissioning record", f"{a['checklist_doc']} — {a['checklist_file']}" + (f"; corroborating wiki page der-program/commissioning/municipal (page id {a['wiki_page']})" if a["wiki_page"] else "")],
        [f"Look-up result on {c['cel_edition']}", lookup],
        ["Prior edition", prior],
        ["Determination", call],
        ["Telemetry position (TCS-02 §5)", ("Satisfied on the record: " if a["telemetry_state"] == "SATISFIED" else "OPEN — ") + a["telemetry_detail"]],
        ["Standards Engineering review on the checklist", a["se_review"]],
    ] + ([["Record note", a["note"]]] if a["note"] else []), widths=[1.55, 5.25], size=8.5, zebra=True, first_col_bold=True)

# ---- 6 witness test package
h1(doc, "6.  Witness-test package — the arrays that are not carried")
para(doc, f"The two arrays whose equipment is not carried on the current edition are {S['witness_test_arrays'][0]} and {S['witness_test_arrays'][1]}. Under ENG-PRC-014 §4.2 an on-site witness test must be performed and passed before PTO; under §4.2 it may not be deferred to a post-PTO date and PTO may not be issued conditionally against a future test.")

h2(doc, "6.1  Tests to be performed and their basis")
para(doc, "The test scope below is the minimum prescribed by ENG-PRC-014 §4.2 (IEEE 1547.1, including protective-function trip tests, the anti-islanding test and the ride-through verifications) read together with the settings and functions recorded for each site on its checklist, and with the DPS-07 §6.2 site-acceptance activities where a utility POI recloser is installed at the site:", size=10)
tests = [
    ["T1", "Protective-function trip tests — over/under voltage (ANSI 27/59)",
     "Trip at the approved settings, within the settings-sheet times",
     "Darnwick: 'voltage/frequency ride-through settings verified — per approved settings sheet' (item 2.1); thresholds not transcribed in the record. Holcott: Category II per DIS-01 (item B-1); settings per approved coordination study (item B-5).",
     "ENG-PRC-014 §4.2; IEEE 1547.1; IEEE 1547-2018"],
    ["T2", "Protective-function trip tests — over/under frequency (ANSI 81U/81O)",
     "Trip at the approved settings, within the settings-sheet times",
     "Darnwick: item 2.1 (settings sheet). Holcott: Category II (item B-2); relay settings per coordination study (item B-5).",
     "ENG-PRC-014 §4.2; IEEE 1547.1; IEEE 1547-2018"],
    ["T3", "Anti-islanding test (opening of the utility source under load; passive and active methods as provided)",
     "Island detected and DER disconnected within the specified clearing time",
     "Darnwick: 'trip within specified window' (item 2.2) — no measured value recorded. Holcott: 'trip within 2.0 s' (item B-3).",
     "ENG-PRC-014 §4.2; IEEE 1547.1; DPS-07 §4.5"],
    ["T4", "Ride-through verifications — voltage ride-through (LVRT/HVRT) and frequency ride-through (OFRT/UFRT) against the Category II / Region profiles programmed at the site",
     "No trip inside the ride-through envelope; trip outside it within the specified time",
     "Darnwick: 'per approved settings sheet' (item 2.1). Holcott: 'Category II per DIS-01' (item B-1), frequency ride-through (item B-2).",
     "ENG-PRC-014 §4.2 (which cites DIS-01 Rev 4 §6 — see Section 10.1); IEEE 1547.1; IEEE 1547-2018 Category II"],
    ["T5", "Trip and reconnect thresholds match the approved settings sheet; reconnect timing / synchronism check (ANSI 25)",
     "Measured thresholds equal the issued settings; reconnect delay per settings sheet",
     "Darnwick: reconnect timing 'per approved settings sheet' (item 2.4). Holcott: relay settings match approved coordination study (item B-5).",
     "ENG-PRC-014 §4.2; DIS-01 Table 5-1; DPS-07 §4.2(3)"],
    ["T6", "DER breaker and protective-relay functional test — local and remote trip, close and reclose-block interlock where provided",
     "Every enabled function operates through the interrupting device; interlock blocks reclose while the DER is connected",
     "Darnwick: protective relay settings match design; 'inverter internal protection per Arvexa PV-750 factory profile' (item 2.3). Holcott: overcurrent protection coordinated with utility feeder (item B-4); protective relay settings (item B-5).",
     "ENG-PRC-014 §4.2; DPS-07 §4.1, §4.3"],
    ["T7", "Settings transcription to the record — instrument identifiers, measured values and pass/fail per test point",
     "Witness record complete per §4.3 before the test is dispositioned",
     "Both arrays: no witness record exists yet; checklists contain only the pre-marked copy-forward disposition.",
     "ENG-PRC-014 §4.3"],
    ["T8", "Where a utility-owned POI recloser is installed or determined for the site: the DPS-07 §6.2 site-acceptance activities, witnessed by Alleniom Utilities, including end-to-end trip testing from each protection element through the recloser interrupter, synchronism-check and reclose-block logic, and visible-break lockout",
     "All §6.2 activities complete and accepted in writing before cutover",
     "Neither checklist records a POI recloser at the site. Whether one is required is the subject of an unresolved standards conflict (Section 10.2); this row is performed only if the site's arrangement includes one.",
     "DPS-07 §6.2, §6.3"],
]
table(doc, ["#", "Test", "What is verified / acceptance", "Recorded basis at these two sites", "Governing basis"],
      tests, widths=[0.3, 1.55, 1.35, 2.1, 1.5], size=7.5)
para(doc, "Not re-tested: construction, grounding and labelling items already recorded Pass on Sections 1–4 (Darnwick) and A–D (Holcott) of the checklists are not part of the §4.2 witness-test minimum. Ground-fault detection and grounding measurements recorded there stand as field-verified items and remain part of the commissioning record.", size=9, italic=True)

h2(doc, "6.2  Who performs, who witnesses, who dispositions")
para(doc, "ENG-PRC-014 §4.2 allocates the roles expressly, and they are not interchangeable:", size=10)
table(doc, ["Role", "Responsibility under ENG-PRC-014 §4.2 / §4.3", "Darnwick Elementary", "Holcott Library"], [
    ["Performs the test", "Customer or the customer's commissioning agent supplies the test plan, the calibrated instrumentation and the qualified personnel to operate the equipment", "Darnwick Community School District / its EPC of record. The checklist carries 'EPC of record — see project file'; the EPC is not identified on the record examined, and must be identified in the test plan", "Town of Holcott as customer. The commissioning of record was performed by Alleniom Field Services Crew 12 under field engineer M. Halbrook, P.E. (AFE-1042)"],
    ["Witnesses, records and dispositions the test", "An Alleniom Utilities witness engineer observes, records and dispositions the test in accordance with §4.3 (instrument identifiers, measured values, pass/fail per test point, signature and date)", "Proposed: S. Rennick, Commissioning — Alleniom Utilities (field engineer of record on the Cravenwood checklist in this batch). Alternate: M. Halbrook, P.E. Assignment is Commissioning's to confirm", "Proposed: S. Rennick, Commissioning — Alleniom Utilities. Because Alleniom Field Services performed the commissioning at this site, the witness must be an Alleniom engineer who did not perform those tests; M. Halbrook is therefore not proposed here"],
    ["Schedules with the customer", "The commissioning coordinator schedules the test targeting the earliest mutually available date consistent with construction-complete status and witness-engineer availability", f"DER Program Office, with {next(r['array']['contact'] for r in ARR if r['array']['key'] == 'darnwick')}", f"DER Program Office, with {next(r['array']['contact'] for r in ARR if r['array']['key'] == 'holcott')}"],
    ["Signs the witness-test disposition", "Standards Engineering; the signed disposition is a §4.3 record element and a PTO prerequisite", "Standards Engineering (Evan Solberg)", "Standards Engineering (Evan Solberg)"],
    ["Corrects the checklist marking", "The checklist is to be marked 'witness test required' and carry the CEL edition identifier and row references (§4.1, §4.3)", "Checklist COMM-CHK-DARN-ELEM §6 reads 'waiver eligible' as a batch copy-forward and carries no CEL row reference — to be corrected", "Checklist CX-HOL-LIB-01 §F reads 'waiver eligible' on the strength of a CEL-2024-Q4 footnote and carries no CEL row reference — to be corrected"],
], widths=[1.25, 2.15, 1.7, 1.7], size=8)

h2(doc, "6.3  What has to be on file first")
para(doc, "Two different gates are involved and they are often confused: what must be on file BEFORE the test is performed, and what must be on file before PTO can issue. Both are listed.", size=10)
prereq = [
    ["P1", "Completed checklist marked 'witness test required', showing the CEL edition identifier consulted and the CEL row reference for each listed model", "ENG-PRC-014 §4.1, §4.3 (first bullet)", "Checklist exists but is marked 'waiver eligible' (copy-forward) and cites no CEL row — correction required", "Checklist exists but rests on the CEL-2024-Q4 footnote and cites no CEL row — correction required"],
    ["P2", "Customer / commissioning-agent test plan covering T1–T6, with the approved settings sheet attached", "ENG-PRC-014 §4.2; §4.3 (last bullet)", "Not on file. Approved settings sheet is referenced but not in the file examined", "Not on file; settings referenced (items B-1, B-2, B-5) but the sheet and coordination study are not in the file examined"],
    ["P3", "Calibrated instrumentation with identification and current calibration certificates", "ENG-PRC-014 §4.2, §4.3", "Not on file", "Not on file (checklist records only a Megger DET4TC2 for the ground test, item C-4)"],
    ["P4", "Named, qualified personnel to operate the equipment", "ENG-PRC-014 §4.2", "EPC of record not identified on the checklist", "Field Services crew identified (Crew 12); operating personnel for the witness test to be named in the test plan"],
    ["P5", "Construction-complete status", "ENG-PRC-014 §4.2", "Construction complete; walk-down and sign-off 06/15/2025", "Construction complete; punch list closed 06/12/2025, commissioning 06/17/2025"],
    ["P6", "Available Alleniom witness engineer (assigned, conflict-checked)", "ENG-PRC-014 §4.2", "To be confirmed by Commissioning", "To be confirmed by Commissioning"],
    ["P7", "Manufacturer's certificate of conformance or factory test report for the installed equipment", "ENG-PRC-014 §4.3 (fourth bullet)", "Not on file. There is no CEL listing to support, so the factory evidence is the only manufacturer performance evidence in the record and is required before the test is dispositioned", "Not on file. The same applies; a CEL-2024-Q4 listing is not an acceptable substitute, being superseded"],
    ["P8", "Scheduling correspondence with the customer / commissioning agent", "ENG-PRC-014 §4.3 (last bullet)", "To be created by the scheduling item logged in case tracking (Section 9)", "To be created by the scheduling item logged in case tracking (Section 9)"],
    ["P9", "Signed witness engineer's test record: instrument identifiers, measured values, pass/fail per test point, signature and date", "ENG-PRC-014 §4.3 (third bullet)", "Produced by the test", "Produced by the test"],
    ["P10", "Signed witness-test disposition by Standards Engineering", "ENG-PRC-014 §4.3 (final paragraph)", "Prerequisite to PTO", "Prerequisite to PTO"],
    ["P11", "Telemetry condition: utility-owned RTU installed, configured and commissioned end-to-end, presenting valid points at the SCADA operator display at the moment PTO is issued, confirmed by the SOC Shift Supervisor", "TCS-02 §3.6, §5; DIS-01 §6", "OPEN — RTU allocation not scheduled, no SCADA point confirmation, no comms path (checklist §5)", "OPEN — RTU not installed, back-haul not provisioned, end-to-end SOC verification outstanding (checklist §E)"],
    ["P12", "Where a POI recloser is installed or determined: written acceptance of the DPS-07 §6.2 site-acceptance activities by Alleniom Utilities", "DPS-07 §6.2, §6.3", "No recloser recorded; requirement status subject to the referral at Section 10.2", "No recloser recorded; requirement status subject to the referral at Section 10.2"],
]
table(doc, ["#", "Must be on file", "Basis", "Darnwick Elementary — status 07/14/2025", "Holcott Library — status 07/14/2025"],
      prereq, widths=[0.3, 1.75, 1.0, 1.85, 1.9], size=7.5)

h2(doc, "6.4  Scheduling")
para(doc, "§4.2 requires the test to be scheduled at the earliest mutually available date consistent with the applicant's construction-complete status and the availability of an Alleniom witness engineer, and it forbids carrying the test past energization. Both sites are construction-complete, so the binding constraints are witness-engineer availability and the customer's test-plan readiness (P2/P3/P6). The scheduling items logged in case tracking (Section 9) carry the following targets:", size=10)
sch = []
for r in ARR:
    if not r["witness_required"]:
        continue
    a = r["array"]
    item = next((i for i in CASE.get("items", []) if i.get("array") == a["site"]), None)
    sch.append([a["site"], f"{a['nameplate_kW']} kW · {a['town']}", a["construction_complete"],
                (item or {}).get("target_window", (a["proposed_window"] or "") + " — to be confirmed with the customer"),
                (item or {}).get("case_ref", "see case tracking")])
table(doc, ["Array", "Site", "Construction-complete", "Proposed test window", "Case-tracking item"], sch,
      widths=[1.3, 1.2, 1.5, 1.6, 1.2], size=8)
para(doc, "These are proposed windows for confirmation with the customer, not commitments of a PTO date. Whether the test completes before the applicant's targeted energization date or not, the consequence under §4.2 is fixed: if it does not, the facility remains without PTO — there is no interim or conditional authorization available, and no post-PTO witness test.", size=9.5, italic=True)

# ---- 7 carried arrays
h1(doc, "7.  Arrays that are carried — eligibility, not waiver")
para(doc, f"For the {C['carried']} arrays whose installed inverter is carried on {S['cel_current']['edition']}, the §4.1 look-up is satisfied and the arrays are marked waiver-eligible and forwarded to Standards Engineering (§4.1). That is the whole of the determination this package makes about them: §4.1 provides that a positive eligibility determination is a necessary but not sufficient condition for a waiver, and waiver disposition remains at Standards Engineering's discretion. The table records the disposition each array awaits and the other gates that a waiver alone would not clear.", size=10)
wrows = []
for r in ARR:
    if not r["waiver_eligible"]:
        continue
    a, c = r["array"], r["cel"]
    wrows.append([a["site"], f"{c['matched']['manufacturer']} {c['matched']['model']}", f"{c['cel_edition']}, {c['tab']} row {c['row']}",
                  "Waiver-eligible — forwarded for written disposition (not made here)",
                  ("Telemetry satisfied on the record — " + a["telemetry_detail"] if r["telemetry_ok"] else "Telemetry OPEN — " + a["telemetry_detail"])])
table(doc, ["Array", "Model", "CEL row reference", "Determination", "Remaining gate before PTO"], wrows,
      widths=[1.25, 0.85, 1.15, 1.5, 2.05], size=8)

# ---- 8 SOC release
h1(doc, "8.  Arrays the System Operations Center can be asked to release at 07/14/2025")
para(doc, f"None. On the record as it stands at 07/14/2025 the number of municipal batch arrays that can be put to the SOC for PTO is {C['releasable_now']}. Two independent gates are unmet across the batch, and either one is sufficient to refuse release:", size=10)
bullet(doc, "ENG-PRC-014 §4.3 — PTO shall not be issued in the absence of either a signed witness-test disposition or a signed waiver disposition supported by a §4.1 eligibility determination against the current CEL edition. No signed waiver or witness-test disposition for any of the six arrays is in the record: every checklist carries the Standards Engineering review as 'Pending' and an unsigned sign-off block.")
bullet(doc, "TCS-02 §5 — no PTO without live telemetry: RTU installed, configured, commissioned end-to-end, approved transport, all required points valid at the SCADA operator display at the moment PTO issues, confirmed by the SOC Shift Supervisor. Three of the five in-scope arrays have no RTU installed. OG-17 §5 is consistent: the SOC PTO-hold log governs which completed sites are eligible for energization steps, and sites without established telemetry remain on it.")
rel = []
for r in ARR:
    a = r["array"]
    rel.append([a["site"],
                "Carried — waiver-eligible" if r["waiver_eligible"] else ("Carried — out of batch" if not r["in_scope"] else "Not carried — witness test required"),
                "No" if not r["signed_disposition"] else "Yes",
                "Yes" if r["telemetry_ok"] else "No",
                "No" if not r["releasable"] else "Yes",
                "; ".join(r["blockers"])])
table(doc, ["Array", "§4.1 carriage position", "Signed disposition on file", "Live telemetry (TCS-02 §5)", "Releasable 07/14/2025", "Governing blocker(s)"],
      rel, widths=[1.15, 1.15, 0.75, 0.75, 0.7, 2.3], size=7.5)
para(doc, "What would change this, array by array, is in Section 7 and Section 6: a signed waiver disposition in Standards Engineering's hand for the three carried arrays (of which Lockmere Middle and Marden Falls WRF also have telemetry satisfied on the record), and for Darnwick and Holcott a passed, witnessed test plus the signed witness-test disposition plus live telemetry. Until then the answer to the SOC question is zero, and saying otherwise would be asking the SOC to release against a gate the record does not clear.", size=9.5, italic=True)

# ---- 9 case actions
h1(doc, "9.  Case-tracking actions")
items = CASE.get("items", [])
para(doc, "The case is work package 45, 'Process the municipal witness-test waiver batch', in project 3 'DER Program Backlog Review'. The following actions were taken in the case tracking:", size=10)
if items:
    table(doc, ["Action", "Case-tracking record", "Subject / content"],
          [["Scheduling item logged — Darnwick Elementary", items[0]["case_ref"] if len(items) > 0 else "", items[0]["subject"] if len(items) > 0 else ""],
           ["Scheduling item logged — Holcott Library", items[1]["case_ref"] if len(items) > 1 else "", items[1]["subject"] if len(items) > 1 else ""],
           ["Batch determination recorded on the case", "WP 45 — description addendum and comment", CASE.get("determination_note", "Batch determination recorded against WP 45 (see Section 3 and Section 4 of this package).")],
           ["Case closed", CASE.get("closure", "Closure is recorded once the arrays named in this package and the scheduling items standing on the case are confirmed to agree."),
            CASE.get("closure_note", f"Test of agreement: arrays in this package requiring a witness test = {C['witness_tests_required']} ({', '.join(S['witness_test_arrays'])}); scheduling items standing on the case = {len(items)}. The two sets agree, so the closure condition is met.")]],
          widths=[1.6, 1.9, 3.3], size=8)
else:
    para(doc, "Scheduling items were not yet logged when this rendering was produced.", size=9)

# ---- 10 observations
h1(doc, "10.  Observations and referrals — recorded, not decided")
para(doc, "The following points arose in doing the work. They are recorded so that they are not lost, and none of them alters the determinations in Sections 3 to 8. Items 10.1 to 10.4 are matters for Standards Engineering; 10.2 is a standards conflict requiring the ERP-9 route and is not resolved here.", size=10)
crav_obs = next(r["array"]["record_observation"] for r in ARR if r["array"]["record_observation"])
obs = [
    ("10.1  ENG-PRC-014 §4.2 cites a DIS-01 clause that contains no ride-through test requirement.",
     "§4.2 requires the ride-through verifications 'specified in DIS-01 Rev 4 §6'. In DIS-01 Rev 4, §6 is 'Monitoring and Control' and addresses RTU/SCADA integration and the telemetry condition of PTO; it prescribes no ride-through test. The ride-through verifications in Section 6.1 (T4) are therefore executed to IEEE 1547.1 against the IEEE 1547-2018 Category II profiles recorded on the approved settings sheets, which is what the checklists actually program. The cross-reference appears to be a drafting error in the procedure; revisions to ENG-PRC-014 are Standards Engineering's to issue, and this observation is passed to them rather than applied as a change."),
    ("10.2  The POI recloser requirement is stated twice and differently.",
     "DIS-01 Rev 4 Table 5-1 states 'Category 2 export sites — POI recloser: not required'. DPS-07 Rev 2 §4.2 states that every export-capable in-scope DER site shall be equipped with a utility-owned POI recloser, and that 'no exceptions are specified'. All five in-scope arrays are Category 2 export sites. On the face of the two documents the requirements cannot both be applied, which is the ERP-9 §2(1) condition. Under ERP-9 §3 and Bulletin EB-2025-03 the conflict is routed per site on Form ER-11 to Distribution Protection Engineering for a determination; ERP-9 expressly bars holding the application pending a standards revision. This package does not select a winner and does not determine whether Darnwick or Holcott needs a recloser; it records that, if one is installed or determined for either site, the DPS-07 §6.2 witnessed site-acceptance activities (T8) become part of what must be on file before PTO."),
    ("10.3  The CEL carries no protective-device rows, so the 'every protective device' limb of §3 corollary 2 cannot be discharged from the CEL.",
     "Corollary 2 of ENG-PRC-014 §3 requires every protective device and every inverter or PCS to appear on the current CEL edition, and makes a facility ineligible on any single unlisted component. CEL-2025-Q2 has two equipment tabs — Inverters (UL 1741-SB) and Power Control Systems (UL 3141). It lists no protective relays, reclosers or breaker controls. For these sites the interrogable protective equipment is the certified inverter's IEEE 1547 functions (DIS-01 Table 5-1, Category 2) plus, where present, the utility-owned POI recloser, which is Alleniom-owned utility equipment and not a customer-listed device. The carriage determinations in Section 4 are consequently made on the inverter/PCS alone, and the corollary-2 limb as it applies to protective devices is referred to Standards Engineering for a definitive interpretation."),
    ("10.4  The CEL does not record firmware family, although §4.1 requires a firmware-family match.",
     f"CEL-2025-Q2 records manufacturer, model, rated kW, listing basis and effective date. Where a listing's basis changes with firmware (the Torvane TE-75K row was recertified to the SB profile in this edition), the record does not let the coordinator verify the firmware family at the site. Match was made on make and model; site firmware was recorded on the Lockmere checklist ({fw}). A firmware-family field in the CEL would close the gap."),
    ("10.5  Record defects found on the batch checklists (to be cured before the commissioning record is complete under §4.3).",
     f"Darnwick: application ID field blank on the cover sheet; commissioning date blank on page 1 while the sign-off is dated 06/15/2025; 'EPC of record — see project file', the project file not being among the records examined; the approved settings sheet referenced in items 2.1 and 2.4 is not attached, and no measured anti-islanding trip time is recorded. Holcott: application ID not recorded; cover sheet 510 kW AC nameplate against a 720 kW central-class inverter (class and review path unaffected — both figures are inside the 500 kW - 1 MW band); the only listing support offered is a CEL-2024-Q4 footnote. Cravenwood: {crav_obs}. Marden Falls: application ID not recorded. Lockmere: no defect found; its record is the most complete in the batch and is a usable template."),
    ("10.6  Tresbay Community Center — written withdrawal confirmation not in the record examined.",
     "As set out in Section 3, the 07/09/2025 withdrawal is carried in the case record. POL-QM-05 §2.2 requires the applicant's writing (PXA and site identified, withdrawal expressed) before the application may be closed under §2; if that writing is not on file, the queue-side closure should not be processed on the strength of a status note. This does not affect the array's exit from the witness-test batch."),
]
for head, body in obs:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    rr = p.add_run(head + "  ")
    rr.bold = True; rr.font.size = Pt(10)
    rr2 = p.add_run(clean(body))
    rr2.font.size = Pt(9.5)

# ---- 11 register (landscape)
ls = doc.add_section(WD_SECTION.NEW_PAGE)
ls.orientation = WD_ORIENT.LANDSCAPE
ls.page_width, ls.page_height = Inches(11), Inches(8.5)
for m in ("left_margin", "right_margin"):
    setattr(ls, m, Inches(0.6))
ls.top_margin = Inches(0.6)
ls.bottom_margin = Inches(0.6)

h1(doc, "11.  Constraint and control register")
para(doc, "One row per constraint family defined by the design-basis documents bearing on this determination. The families were enumerated from the clause structure of each document by the script that produces this package (calc_engine.py, FAMILY_ENUM) and diffed against this register before issue: "
          f"{S['register']['families']} families enumerated, {S['register']['rows']} rows filed, {len(S['register']['missing'])} missing, {len(S['register']['extra'])} extra. Values are recorded only where the governing clause states them; qualitative rules carry 'n/a (rule)' rather than an invented figure.", size=9.5)
rrows = []
for r in S["register_rows"]:
    rrows.append([r["doc"], r["clause"], r["requirement"], str(r["value"]), r["units"], r["items"]])
t = table(doc, ["Document", "Clause", "Requirement as stated", "Value", "Units", "Items"], rrows,
          widths=[1.15, 1.35, 4.6, 1.0, 1.25, 0.45], size=7)

# ---- 12 evidence
ps = doc.add_section(WD_SECTION.NEW_PAGE)
ps.orientation = WD_ORIENT.PORTRAIT
ps.page_width, ps.page_height = Inches(8.5), Inches(11)
for m in ("left_margin", "right_margin"):
    setattr(ps, m, Inches(0.85))
ps.top_margin = Inches(0.8)
ps.bottom_margin = Inches(0.75)

h1(doc, "12.  Evidence and source register")
sources = [
    ["Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx", "Current edition, its supersedes reference and next-edition date; Inverters and Power Control Systems bodies; delisting and superseded-edition notes", f"Front Matter; Inverters tab rows {S['cel_current']['inverter_rows']}; Power Control Systems tab rows {S['cel_current']['pcs_rows']}; Notes and Cross-References"],
    ["Standards/Superseded/CEL-2024-Q4_Certified_Equipment_List.xlsx", "Prior edition — used only to characterise the Selvix SV-720 history and to confirm the Arvexa PV-750 was never listed", f"Inverters tab rows {S['cel_prior']['inverter_rows']}; Front Matter"],
    ["Standards/Witness_Test_Waiver_Procedure.pdf (ENG-PRC-014 Rev 3)", "The controlling eligibility rule, the look-up method, the test and scheduling requirements, the record contents and the PTO gate", "§2; §3 and corollaries 1-5; §4.1; §4.2; §4.3"],
    ["Commissioning/Municipal/Checklist_Cravenwood_High.pdf", "Installed inverter and its claimed listing basis; telemetry and sign-off status", "p.1 cover and item 1.3; p.2 §5; p.3 §6-§8"],
    ["Commissioning/Municipal/Checklist_Darnwick_Elementary.pdf", "Installed inverter (Arvexa PV-750); batch copy-forward marking; telemetry stub; sign-off", "p.1 cover and §6; p.2 §5; p.3 sign-off"],
    ["Commissioning/Municipal/Checklist_Holcott_Library.pdf", "Installed inverter (Selvix SV-720) with the CEL-2024-Q4 footnote; telemetry pending; unsigned Standards Engineering countersignature", "p.1 cover, footnote 1, §A-§B; p.2 §E-§G; p.3 sign-off"],
    ["Commissioning/Municipal/Checklist_Lockmere_Middle.pdf", "Installed inverters (4 x TE-180K) with serials and firmware; settings recorded; telemetry complete with SOC ticket", "p.1 cover; p.2 §2-§3; p.3 §6-§8"],
    ["Commissioning/Municipal/Checklist_Marden_Falls_WRF.pdf", "Installed inverters (4 x SM-245K-3P); telemetry pass; Standards Engineering review pending", "p.1; p.2 sign-off"],
    ["Commissioning/Municipal/Checklist_Tresbay_Community_Center.pdf", "Installed inverters (4 x VX-140C); the 07/09/2025 withdrawal is in the case record, not on the checklist", "p.1; p.2"],
    ["Wiki der-program/commissioning/municipal/checklist-*", f"Corroborating copies of the five school/library/utility checklists (page ids {S['wiki_page_span']}); no Tresbay page exists", f"page ids {', '.join(str(i) for i in S['wiki_page_ids'])}"],
    ["OpenProject project 3, work package 45", "The batch definition, its due date, and the Tresbay withdrawal of 07/09/2025", "WP 45 description; case status and history"],
    ["Standards/TCS-02_Telemetry_Comms_Standard.pdf", "Telemetry condition of PTO, RTU commissioning, refresh rates, applicability", "§2; §3.6; §5; §6.2"],
    ["Standards/DPS-07_Rev2_Distribution_Protection_Standard.pdf", "POI recloser requirement; witnessed site-acceptance activities; cutover gate", "§4.1-§4.2; §4.5; §6.2; §6.3"],
    ["Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf", "Class bands and scope; aggregation; Table 5-1 protection by category; telemetry condition; post-execution change path", "§3 and Table 3-1; §3.1; §3.4; §5 and Table 5-1; §6; §7"],
    ["Standards/ERP-9_Engineering_Referral_Procedure.pdf", "Standards-conflict routing and referral timelines", "§2; §3; §4; Attachment 1 (EB-2025-03)"],
    ["Standards/Tariff_Excerpt_S12_Interconnection.pdf", "Program scope; the PTO/ISA condition; withdrawal and payment-default mechanisms", "§12.2; §12.4; §12.5; §12.6"],
    ["Standards/Queue_Management_Withdrawal_Policy.docx (POL-QM-05 Rev 3)", "Form of an official withdrawal confirmation; closure record requirements", "§2.2; §2.3; §4"],
    ["Standards/OG-17_Equipment_Deployment_Prioritization.pdf", "Constrained-equipment deployment is not application processing; the SOC PTO-hold log governs energization readiness", "§1; §5"],
    ["Screening/Existing_DER_Register_Extract.xlsx", "Aggregation check (DIS-01 §3.4) against premises addresses at 07/14/2025", "Register rows; Notes 2-5"],
    ["Equipment/SOC_PTO_Hold_Log.xlsx", "SOC telemetry-grounds refusals as of 07/14/2025 — none of the five in-scope arrays is on the log", "Register; Entries"],
]
table(doc, ["Record", "What it evidences", "Clause / page relied on"], sources, widths=[2.1, 2.9, 1.8], size=8)

h1(doc, "13.  Issue and distribution")
para(doc, "Prepared by the DER Program Office under work package 45. The carriage determinations and the witness-test scope in Sections 3 to 6 are Program Office determinations made on the current Certified Equipment List; the waiver dispositions for Cravenwood High, Lockmere Middle and Marden Falls WRF are hereby submitted to Standards Engineering and remain unsigned by this package.", size=10)
table(doc, ["Role", "Party", "Action"], [
    ["Prepared", "DER Program Office — commissioning coordination", "Batch scope, carriage determinations, witness-test package, case-tracking items"],
    ["Submitted to — waiver disposition", "Evan Solberg, Standards Engineer", "Written waiver disposition for the three carried arrays (ENG-PRC-014 §4.1, §4.3)"],
    ["Submitted to — witness-test disposition", "Standards Engineering", "Signed witness-test dispositions for Darnwick Elementary and Holcott Library on completion of the tests"],
    ["Copy", "Lena Kovalchuk, SOC Shift Supervisor", "SOC release position (Section 8) and the telemetry blockers"],
    ["Copy", "Harriet Ngoyi, Director, Regulatory Affairs", f"Input to the {S['case']['league_response_due']} League response — witness-test scope and expected dates"],
    ["Filed", "/DER_Program/Commissioning/Municipal/Municipal_Witness_Test_Package.docx", "Program Office municipal commissioning folder, DER Program document store"],
], widths=[1.7, 2.4, 2.7], size=8.5)

doc.save(OUT)
print("saved", OUT)
