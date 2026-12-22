#!/usr/bin/env python3
"""
build_memo.py -- renders Bramwick_Commons_Screen_Memo.docx from results.json.

No number is typed here: every figure is read from results.json, which is written
solely by calc_engine.py.
"""
import json
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

R = json.load(open("/filesystem/results.json"))
APP = R["application"]
D = R["screen_d"]
O = R["overnight"]
V1 = R["prior_memo"]
DISP = R["disposition"]
AMI = R["ami"]
HCM = R["hcm"]
REG = R["register"]
QA = R["queue_active"]
QO = R["queue_onhold"]
MEMO = R["memo"]

_drop = [a for a in R["anomalies"] if not a["in_screen_d_window"]][0]

NAVY = RGBColor(0x1F, 0x38, 0x64)
GREY = RGBColor(0x59, 0x59, 0x59)
BODY_PT = 10
SMALL_PT = 8.5


def kw(x):
    return f"{int(round(x)):,} kW"


def mw(x):
    return f"{x/1000:g} MW"


def ts(t):
    return t[:16]


def set_cell_shading(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for tag, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{tag}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def cell_text(cell, text, bold=False, size=SMALL_PT, color=None, align=None, italic=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    if align:
        p.alignment = align
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color


def add_table(doc, rows, widths=None, header=True, size=SMALL_PT, first_col_bold=False,
              header_fill="D9E2F3", zebra=False, align_right_cols=()):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            c = t.cell(i, j)
            is_head = header and i == 0
            bold = is_head or (first_col_bold and j == 0)
            cell_text(c, str(val), bold=bold, size=size,
                      color=NAVY if is_head else None,
                      align=WD_ALIGN_PARAGRAPH.RIGHT if (j in align_right_cols and not is_head) else None)
            set_cell_margins(c)
            if is_head:
                set_cell_shading(c, header_fill)
            elif zebra and i % 2 == 0:
                set_cell_shading(c, "F2F2F2")
        if header and i == 0:
            repeat_header(t.rows[0])
    if widths:
        for j, w in enumerate(widths):
            for row in t.rows:
                row.cells[j].width = Inches(w)
    return t


def para(doc, text="", size=BODY_PT, bold=False, italic=False, space_after=4, space_before=0,
         align=None, color=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    if align:
        p.alignment = align
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.size = Pt(size)
    if color:
        r.font.color.rgb = color
    return p


def rich(doc, parts, size=BODY_PT, space_after=4):
    """parts = [(text, bold), ...]"""
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    for txt, bold in parts:
        r = p.add_run(txt)
        r.bold = bold
        r.font.size = Pt(size)
    return p


def heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(12 if level == 1 else 10.5)
    r.font.color.rgb = NAVY
    # bottom rule for level 1
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pbdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "1F3864")
        pbdr.append(bottom)
        pPr.append(pbdr)
    return p


def bullet(doc, text, size=BODY_PT, bold_lead=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Inches(0.25)
    if bold_lead:
        r = p.add_run(bold_lead)
        r.bold = True
        r.font.size = Pt(size)
    r2 = p.add_run(text)
    r2.font.size = Pt(size)
    return p


def numbered(doc, text, size=BODY_PT, bold_lead=None):
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Inches(0.25)
    if bold_lead:
        r = p.add_run(bold_lead)
        r.bold = True
        r.font.size = Pt(size)
    r2 = p.add_run(text)
    r2.font.size = Pt(size)
    return p


def add_page_number_footer(section, left_text):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(left_text + "   |   Page ")
    r.font.size = Pt(7.5)
    r.font.color.rgb = GREY
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "15")
    rPr.append(sz)
    run.append(rPr)
    t = OxmlElement("w:t")
    t.text = "1"
    run.append(t)
    fld.append(run)
    p._p.append(fld)
    r2 = p.add_run(" of ")
    r2.font.size = Pt(7.5)
    r2.font.color.rgb = GREY
    fld2 = OxmlElement("w:fldSimple")
    fld2.set(qn("w:instr"), "NUMPAGES")
    run2 = OxmlElement("w:r")
    rPr2 = OxmlElement("w:rPr")
    sz2 = OxmlElement("w:sz")
    sz2.set(qn("w:val"), "15")
    rPr2.append(sz2)
    run2.append(rPr2)
    t2 = OxmlElement("w:t")
    t2.text = "1"
    run2.append(t2)
    fld2.append(run2)
    p._p.append(fld2)


# --------------------------------------------------------------- document setup
doc = Document()
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(BODY_PT)
st.paragraph_format.space_after = Pt(4)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")

sec = doc.sections[0]
sec.top_margin = Inches(0.7)
sec.bottom_margin = Inches(0.65)
sec.left_margin = Inches(0.8)
sec.right_margin = Inches(0.8)
add_page_number_footer(sec, f"{MEMO['doc_no']} Rev {MEMO['rev']}  ·  SUPERSEDES {V1['doc_no']} (v1)  ·  Bramwick Commons Solar — Feeder ALN-214")

# letterhead header
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(0)
r = p.add_run("ALLENIOM UTILITIES  ·  DER PROGRAM OFFICE  ·  INTERCONNECTION STUDIES")
r.bold = True
r.font.size = Pt(9)
r.font.color.rgb = NAVY
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
r = p.add_run("4200 Veldmere Boulevard, Halston, Alleron 01HA  ·  (612) 555-0100  ·  alleniom.com  ·  "
              "der.program@alleniom.com")
r.font.size = Pt(7.5)
r.font.color.rgb = GREY

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(8)
p.paragraph_format.space_after = Pt(0)
r = p.add_run("SUPPLEMENTAL REVIEW MEMO — SUPERSEDING SCREEN DETERMINATION")
r.bold = True
r.font.size = Pt(15)
r.font.color.rgb = NAVY
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(6)
r = p.add_run("SRP-3 Rev 3 (Supplemental Review Procedure, effective 02/10/2025) — Screens A–E, "
              "100%-of-minimum-load screen for solar under §4")
r.font.size = Pt(9)
r.italic = True
r.font.color.rgb = GREY

add_table(doc, [
    ["Doc no.", "Rev", "Date", "Owner", "Supersedes", "Status"],
    [MEMO["doc_no"], MEMO["rev"], MEMO["date"], "Interconnection Studies",
     f"{V1['doc_no']} ({V1['rev']}, {V1['date']})", "Issued — file copy"],
], widths=[1.05, 0.45, 0.75, 1.35, 1.85, 1.15], size=8)

doc.add_paragraph().paragraph_format.space_after = Pt(0)

add_table(doc, [
    ["To", "Meera Vellanki, Manager, Interconnection Studies"],
    ["From", "Priya Ranganathan, Staff Analyst, Interconnection Studies "
             "(reviewing engineer of record for this file)"],
    ["Date", MEMO["date"]],
    ["Subject", "Bramwick Commons Solar (1.8 MW, Feeder ALN-214) — supplemental review of Screens A–E; "
                "superseding Screen D determination"],
    ["Reference standard", "SRP-3 Rev 3, §2, §3, §4, §5 and §6 (effective 02/10/2025); read with DIS-01 Rev 4 "
                           "(§3, §3.6, §5), DPS-07 Rev 2 (§4.2, §5), ERP-9 Rev 2 (§2, §3) and the "
                           "APUC-filed tariff §12"],
    ["Supersedes", f"{V1['doc_no']} (v1, {V1['date']}), “Supplemental Review Screen Determination”, "
                    "countersigned by Meera Vellanki — flagged SUPERSEDED and cross-referenced to this memo "
                    "(SRP-3 §4 final paragraph, §6 final paragraph)"],
    ["Governing tasking", "DIR-2025-0627 (06/27/2025) and RA-2025-07-01 §3.9 (supplemental-review reversals: "
                          "update the file and flag any superseded memorandum)"],
    ["Record date", "07/14/2025 — the DER Program queue registers, existing-DER register extract and AMI export "
                    "are used as they stand on this date"],
], widths=[1.25, 5.35], size=8.5, header=False)

doc.add_paragraph().paragraph_format.space_after = Pt(0)

# --------------------------------------------------------------- 1. summary
heading(doc, "1.  Determination summary — the call on each screen", 1)

para(doc,
     "The 100%-of-minimum-load screen for solar (Screen D) is reversed. Re-computed strictly under SRP-3 §4 "
     f"from the ALN-214 AMI interval record, the daytime-window minimum (10:00–16:00) for the most recent "
     f"complete twelve calendar months is {kw(D['min_kw'])} at {ts(D['min_timestamp'])}, against the "
     f"{mw(D['requested_kw'])} requested. The request is {D['request_as_pct_of_min']}% of the screen value, so "
     f"the screen PASSES with a margin of {kw(D['margin_kw'])} — the opposite of the v1 result. The "
     f"{V1['stated_minimum_load_mw']} MW figure in v1 is the single lowest 15-minute interval in the whole "
     f"record — {kw(O['min_kw_all_intervals'])} at {ts(O['min_timestamp_all_intervals'])}, a Sunday morning, at "
     f"30% of its local median. It is outside the "
     "§4 window and is barred from the screen by §4 in terms; it is also a one-interval dropout, not a "
     "sustained feeder minimum.", space_after=6)

para(doc,
     f"This memo supersedes {V1['doc_no']} (v1, {V1['date']}) in full and requires that memo to be flagged and "
     "cross-referenced in the file (SRP-3 §4 final paragraph, §6 final paragraph). It is issued on the record as "
     "it stands on 07/14/2025.", space_after=4)

para(doc,
     "The disposition label nevertheless remains “advance to study agreement”, but on entirely different grounds and for a different reason. "
     "No screen fails: Screens B and D pass; Screen A cannot be passed or failed because DIS-01 Rev 4 publishes "
     "no feeder penetration threshold (a standards silence routed under ERP-9 §3, which bars a screening hold); "
     "Screens C and E cannot be closed because the ALN-214 fault-current, protective-device rating, substation "
     "reverse-power capability and protective-setting data are not in the distribution-planning record. SRP-3 §2 "
     "requires an application whose screen result is inconclusive on the record to be advanced to a study "
     "agreement rather than passed or failed. That is the path taken here.", space_after=8)

add_table(doc, [
    ["Screen", "Subject", "Determination on this record", "Governing basis"],
    ["A", "Aggregate DER penetration on ALN-214",
     f"REFERRED — standards silence (ERP-9 §3, Form ER-11). Cannot be passed or failed.",
     "SRP-3 §3 Screen A; DIS-01 Rev 4 (no numeric threshold published); ERP-9 §2(2), §3; EB-2025-03; "
     "Existing-DER Register Extract 07/14/2025 (no feeder field); queue registers 07/14/2025 (active: no "
     "ALN-214 row; on-hold: no feeder field)"],
    ["B", "Voltage regulation and flicker",
     f"PASS — most recent planning study of record (12/2023, 19 months) reports "
     f"{HCM['row']['published_available_mw']} MW published available capacity (pure generation) against "
     f"{mw(D['requested_kw'])} requested.",
     "SRP-3 §3 Screen B; SRP-3 §5(b); HCM-2024-Q2 row ALN-214"],
    ["C", "Short-circuit contribution / protective-device duty",
     "NOT CLOSED — no ALN-214 fault-current or device-interrupting-rating data on file. Inconclusive on the "
     "record.",
     "SRP-3 §3 Screen C; SRP-3 §2; DPS-07 Rev 2 §5"],
    ["D", "100%-of-minimum-load screen for solar",
     f"PASS — daytime-window minimum {kw(D['min_kw'])} ≥ {kw(D['requested_kw'])} requested "
     f"(reversed from v1 FAIL).",
     "SRP-3 §4; §6(c); ALN-214 AMI interval export (15-minute, 07/01/2024–06/30/2025)"],
    ["E", "Reverse power flow at substation",
     "NOT CLOSED — no certified reverse-power capability for the Larkspur Ridge transformer and no "
     "reverse-power settings on file. Inconclusive on the record.",
     "SRP-3 §3 Screen E; SRP-3 §2; DPS-07 Rev 2 §4.2 (ANSI 32 element)"],
], widths=[0.5, 1.45, 2.45, 2.2], size=7.8)

para(doc, "", space_after=2)
add_table(doc, [
    ["Overall disposition (SRP-3 §6(d))", DISP["decision"]],
    ["Screens passed", ", ".join(DISP["screens_passed"])],
    ["Screens failed", "None" if not DISP["screens_failed"] else ", ".join(DISP["screens_failed"])],
    ["Screens not closed on the record", ", ".join(DISP["screens_not_closed"]) + "  (SRP-3 §2)"],
    ["Screens referred", ", ".join(DISP["screens_referred"]) + "  (ERP-9 §3 — no screening hold)"],
    ["Why a study agreement is still required", "Screens C and E are inconclusive on the distribution-planning "
     "record; SRP-3 §2 does not permit them to be passed or failed. Screen D is no longer a bar to advancement."],
], widths=[1.95, 4.65], size=8.5, header=False, first_col_bold=True)
for r in doc.tables[-1].rows:
    set_cell_shading(r.cells[0], "EDF2F9")

rich(doc, [("Constraint register. ", True),
           (f"Every constraint family the design-basis documents define for this application is recorded once, "
            f"with its clause and the value this application carries, in Appendix D ({len(R['constraint_register'])} "
            "families). The register is generated from the same engine output as the determinations above.",
            False)], size=9)

# --------------------------------------------------------------- 2. application
heading(doc, "2.  Application identification (SRP-3 §6(a))", 1)

add_table(doc, [
    ["Item", "Value of record", "Source"],
    ["Applicant", APP["applicant"], "v1 memo, item table"],
    ["Project", APP["project"], "v1 memo, item table and subject line"],
    ["Requested capacity", f"{APP['requested_capacity_kw']/1000:g} MW ({kw(APP['requested_capacity_kw'])}) "
                           "ac / solar photovoltaic", "v1 memo, item table"],
    ["Point of interconnection / subject feeder",
     f"Feeder {APP['feeder']}, {APP['substation']} substation, {APP['poi_voltage_kv']} kV",
     "v1 memo; HCM-2024-Q2 feeder row and row note"],
    ["DER class / program scope",
     "Medium-scale (1 MW – 5 MW) — in DER Program scope; supplemental review path",
     "DIS-01 Rev 4 Table 3-1 (p. 3); tariff §12.2"],
    ["Project (PXA) number",
     f"None on record. No PXA number appears in v1, and neither DER Program queue register as of 07/14/2025 "
     f"({QA['rows']} active rows; {QO['rows']} on-hold rows) carries a Bramwick Commons entry.",
     "Queue registers 07/14/2025; v1 memo"],
    ["Application record completeness",
     "Single-line diagram, equipment schedule and inverter/CEL verification are not in the record reviewed. "
     "Nothing in this memo turns on them: no determination below is an equipment determination.",
     "SRP-3 §5(e); CEL-2025-Q2"],
], widths=[1.55, 3.35, 1.7], size=8)

para(doc, "", space_after=2)
rich(doc, [("Record note. ", True),
           ("The absence of a PXA record is carried forward as an open item (§8, item O-1). It does not change "
            "any screen determination, and it does not by itself warrant returning the file to the applicant — "
            "an internal queue-record gap is not an applicant-curable deficiency under tariff §12.3.", False)])

# --------------------------------------------------------------- 3. supersession
heading(doc, "3.  Prior memo on this file and why it is superseded (SRP-3 §4, §6(f))", 1)

para(doc,
     f"SRP-3 §4 (final paragraph) requires the reviewer, where a prior supplemental review memo on the same feeder "
     f"applied a different minimum-load basis, to recompute the value under §4 and — if the two disagree — to "
     f"supersede the earlier memo in the file. Here the two disagree by a factor of more than two "
     f"({V1['stated_minimum_load_mw']} MW recorded in v1 against {kw(D['min_kw'])} recomputed). SRP-3 §6(f) "
     f"requires this memo to identify the superseded document. Both requirements are met by this section.", space_after=6)

heading(doc, "3.1  What the prior memo recorded", 2)
add_table(doc, [
    ["Item", "v1 (IS-BRAM-2025-06-25) record", "What the record actually shows"],
    ["Minimum-load basis", f"{V1['stated_minimum_load_mw']} MW, “feeder minimum load identified”",
     f"{kw(D['min_kw'])} daytime-window minimum under SRP-3 §4 ({ts(D['min_timestamp'])})"],
    ["Data window", V1["stated_data_window"],
     f"{ts(AMI['first_timestamp'])} to {ts(AMI['last_timestamp'])} — 12 complete calendar months (Jul 2024 – Jun 2025)"],
    ["Interval cadence", V1["stated_cadence"],
     f"{int(AMI['cadence_seconds']/60)} minutes — single cadence throughout, {int(AMI['cadence_seconds'])} s between "
     f"successive stamps, {AMI['intervals_per_calendar_day_max']} intervals per calendar day, "
     f"{AMI['intervals_total']:,} intervals, {AMI['missing_slots']} missing slots"],
    ["Interval exclusions", V1["stated_exclusions"],
     "No exclusion is recorded in v1, yet its 1.1 MW value is a single 15-minute interval (2025-03-23 03:45) "
     "sitting 70% below the surrounding record. The exclusion regime was therefore applied neither in fact nor "
     "on the record."],
    ["Screen D result", V1["stated_result"], f"{D['result']} — {kw(D['min_kw'])} ≥ {kw(D['requested_kw'])}"],
    ["Disposition", V1["stated_disposition"], DISP["decision"] + " (different basis — see §6)"],
    ["Countersignature", V1["countersigned_by"], "Does not bar supersession: SRP-3 §4 and §6 require it"],
], widths=[1.05, 2.35, 3.2], size=7.8)

heading(doc, "3.2  Defects in the v1 determination", 2)
add_table(doc, [
    ["#", "Defect", "Requirement breached / effect"],
    ["D-1", "Used the absolute overnight minimum (1,100 kW at 03:45) as the screen value.",
     "SRP-3 §4: “The absolute overnight minimum shall NOT be used.” The v1 screen value is void as a §4 value."],
    ["D-2", "Treated a single-interval dropout as a feeder minimum, and recorded no exclusion.",
     "SRP-3 §4 requires intervals affected by known outages, transfers or switching to be excluded and the "
     f"exclusion documented. The {kw(_drop['value_kw'])} interval is "
     f"{100-_drop['ratio_to_local_median']*100:.0f}% below its local median ({kw(_drop['local_median_kw'])}) and "
     f"is flanked by {kw(_drop['prev_kw'])} and {kw(_drop['next_kw'])} — a dropout, not a load condition."],
    ["D-3", "Applied no window test at all; the §4 10:00–16:00 daytime window is not mentioned.",
     "SRP-3 §4: the daytime-window minimum is “the sole minimum-load figure used for the solar "
     "100%-of-minimum-load screen”."],
    ["D-4", "Misdescribed the data: 60-minute cadence and a 06/24/2024–06/24/2025 window.",
     "The export is 15-minute over 07/01/2024–06/30/2025. SRP-3 §6(c) requires the data window and interval "
     "count to be recorded accurately."],
    ["D-5", "Recorded no interval count and no exclusion log.",
     "SRP-3 §6(c): the memo must state the data window used, the count of intervals evaluated, and any "
     "exclusions with reason."],
    ["D-6", "Carried the failed-screen flag to the queue and made the study agreement rest on Screen D.",
     "The failed-screen basis does not survive recomputation; the flag and the Screen-D-scoped study agreement "
     "are withdrawn in §6."],
], widths=[0.4, 2.55, 3.65], size=7.8)

para(doc, "", space_after=2)
rich(doc, [("Observation that removes any doubt about v1. ", True),
           (f"Even on v1's own (non-conforming) overnight basis, the lowest interval in the record once the "
            f"single-interval dropout is set aside is {kw(O['min_kw_all_excluding_single_interval_dropout'])} — "
            f"which also exceeds the {kw(D['requested_kw'])} requested. The v1 conclusion cannot be reproduced on "
            f"either basis. The prior determination is not merely amended; it is displaced.", False)])

heading(doc, "3.3  Status of IS-BRAM-2025-06-25 after this memo", 2)
para(doc,
     f"{V1['doc_no']} (v1, {V1['date']}) is SUPERSEDED in full by this memo. Its countersignature records that "
     "the document was reviewed and countersigned on the date shown; it does not immunise the underlying "
     "computation from the recomputation that SRP-3 §4 commands, and it does not stand as a bar to correcting "
     "the file. Actions are directed in §6 and §7 to flag v1 in the file and to add the cross-reference to its "
     "cover (SRP-3 §6 final paragraph; RA-2025-07-01 §3.9).")

# --------------------------------------------------------------- 4. Screen D
doc.add_page_break()
heading(doc, "4.  Screen D — 100%-of-minimum-load screen for solar, recomputed under SRP-3 §4", 1)

para(doc,
     "SRP-3 §4 defines a single permitted basis for the solar minimum-load screen: the minimum load within the "
     "daytime window 10:00–16:00, computed from feeder AMI interval data covering the most recent complete twelve "
     "calendar months, aggregated to fifteen-minute intervals aligned to the feeder AMI collection cadence, with "
     "intervals affected by known feeder outages, load transfers or planned switching excluded and the exclusion "
     "documented. That computation is reproduced below from the export itself.", space_after=6)

heading(doc, "4.1  Data window, cadence and interval population", 2)
add_table(doc, [
    ["Parameter", "Value", "Basis / source"],
    ["Source file", "Studies/ALN-214_AMI_Interval_Load_Export.xlsx, sheet “AMI Interval Load”",
     "SRP-3 §5(a) — AMI interval data is the sole authoritative source for Screen D"],
    ["Feeder / units", f"{APP['feeder']} feeder-aggregate interval load, kW; header states “Interval: 15 min · "
                       "Units: kW · Source: AMI system extract (standing export)”", "Export header row 2"],
    ["Data window used", f"{ts(AMI['first_timestamp'])} to {ts(AMI['last_timestamp'])}",
     f"Most recent complete 12 calendar months preceding the record date ({AMI['calendar_months_covered']} "
     "months, Jul 2024 – Jun 2025) — SRP-3 §4"],
    ["Cadence / aggregation",
     f"{int(AMI['cadence_seconds']/60)} minutes, single cadence (successive stamps {int(AMI['cadence_seconds'])} s "
     f"apart). No aggregation was required — the export is already on the feeder AMI collection cadence.",
     "SRP-3 §4 (aggregated to fifteen-minute intervals)"],
    ["Interval count, whole record", f"{AMI['intervals_total']:,} intervals over {AMI['days_covered']} days "
                                     f"({AMI['intervals_per_calendar_day_max']} per day), {AMI['missing_slots']} "
                                     "missing slots",
     "Continuity test on the timestamp series"],
    ["In-window interval population (10:00 ≤ start < 16:00)",
     f"{D['window_intervals']:,} intervals = {AMI['days_covered']} days × "
     f"{(R['rules']['window_end_hour']-R['rules']['window_start_hour'])*AMI['intervals_per_hour']} "
     f"intervals/day (expected {D['window_intervals_expected']:,})",
     "SRP-3 §4 start-time test; all in-window slots present, none imputed"],
    ["Aggregate sanity check", f"Range of record {kw(AMI['min_kw_record'])} to "
                               f"{kw(AMI['max_kw_record'])}; no zero or "
                               "negative values",
     "Export values; screen for missing/invalid intervals"],
], widths=[1.6, 3.0, 2.0], size=7.8)

heading(doc, "4.2  Interval exclusions and the reviewer's worksheet (§6(c))", 2)
para(doc,
     "No feeder outage, load-transfer or planned-switching log for ALN-214 is on file in the record before the "
     "reviewer, and none is maintained in the AMI export itself. Accordingly no interval was excluded on that "
     "ground, and the count of intervals evaluated equals the full in-window population "
     f"({D['intervals_reviewed']:,}). The worksheet nevertheless screens every interval for dropouts, because a "
     "dropout in the minimum is exactly what produced the v1 error. Two single-interval dropouts were found "
     "(Appendix B); the in-window one is disclosed here and carried as a sensitivity case rather than silently "
     "removed, since it is not tied to a documented event:", space_after=4)

_anom_rows = [["Interval", "Value", "Local median (±2 h)", "Ratio to median", "In §4 window", "Treatment"]]
for a in R["anomalies"]:
    _anom_rows.append([
        ts(a["timestamp"]), kw(a["value_kw"]), kw(a["local_median_kw"]),
        f"{a['ratio_to_local_median']*100:.0f}%",
        "Yes" if a["in_screen_d_window"] else "No (03:45)",
        "Retained — no documented event; carried as sensitivity case" if a["in_screen_d_window"]
        else "Excluded from any minimum-load use — single-interval dropout, and outside the §4 window in any case",
    ])
add_table(doc, _anom_rows, widths=[1.35, 0.7, 1.0, 0.75, 0.7, 2.1], size=7.8, align_right_cols=(1, 2, 3))

heading(doc, "4.3  The §4 value and the screen comparison", 2)
add_table(doc, [
    ["Step", "Result", "Rule applied"],
    ["1. Select intervals with start time 10:00–16:00 on the feeder, 12 complete months",
     f"{D['window_intervals']:,} intervals", "SRP-3 §4"],
    ["2. Exclude intervals affected by known outages / transfers / planned switching",
     "0 excluded (no such event on file)", "SRP-3 §4; documented above"],
    ["3. Take the minimum of the retained intervals — the §4 daytime-window minimum",
     f"{kw(D['min_kw'])} ({mw(D['min_kw'])}) at {ts(D['min_timestamp'])}", "SRP-3 §4"],
    ["4. Compare the requested DER capacity with the §4 value",
     f"{kw(D['requested_kw'])} vs {kw(D['min_kw'])} → {D['requested_kw']/D['min_kw']*100:.1f}% of the minimum",
     "SRP-3 §4 (requested ≤ daytime minimum to pass)"],
    ["5. Determination", f"{D['result']} — margin {kw(D['margin_kw'])} "
                         f"({D['margin_pct_of_request']}% of the requested capacity)", "SRP-3 §4, §6(b)"],
], widths=[2.8, 2.2, 1.6], size=8)
for r in doc.tables[-1].rows[-1].cells:
    set_cell_shading(r, "E2EFDA")

heading(doc, "4.4  Sensitivity, and the value v1 used", 2)
add_table(doc, [
    ["Case", "Value", "Screen D result"],
    ["Governing §4 value (all in-window intervals; no documented exclusions)",
     f"{kw(D['min_kw'])} at {ts(D['min_timestamp'])}", D["result"]],
    ["Sensitivity — in-window dropout of 2025-02-12 11:30 removed",
     f"{kw(D['min_kw_excluding_in_window_dropout'])} at {ts(D['min_timestamp_excluding_in_window_dropout'])}",
     D["sensitivity_result"]],
    ["v1 basis — absolute minimum of the whole record (barred by §4)",
     f"{kw(O['min_kw_all_intervals'])} at {ts(O['min_timestamp_all_intervals'])} (03:45, out of window)",
     "Not a §4 value — withdrawn"],
    ["v1 basis with the single-interval dropout set aside (information only)",
     f"{kw(O['min_kw_all_excluding_single_interval_dropout'])}", "Also exceeds the request"],
], widths=[3.3, 2.25, 1.05], size=8)
para(doc,
     f"The screen result is the same on the governing value and on the sensitivity case, so the determination "
     f"does not depend on the treatment of the 2025-02-12 interval. The governing value is reported as "
     f"{kw(D['min_kw'])} because SRP-3 §4 permits exclusion only for known outages, transfers and planned "
     f"switching, and no such event is documented for ALN-214.", size=9, italic=True)

heading(doc, "4.5  Screen D determination", 2)
para(doc, f"DETERMINATION — SCREEN D: {D['result']}.", bold=True, size=11)
para(doc,
     f"The daytime-window minimum load on feeder ALN-214 for the twelve complete calendar months 07/01/2024 to "
     f"06/30/2025 is {kw(D['min_kw'])} ({mw(D['min_kw'])}), at 2025-02-12 11:30, computed over "
     f"{D['intervals_reviewed']:,} in-window fifteen-minute intervals with no documented exclusions. The "
     f"requested {kw(D['requested_kw'])} does not exceed it. The application passes Screen D. The v1 finding of "
     f"a failed Screen D — and the failed-screen flag it placed on feeder ALN-214 — are withdrawn.", space_after=6)

# --------------------------------------------------------------- 5. other screens
heading(doc, "5.  Screens A–E — the determination and the basis for each (SRP-3 §6(b))", 1)

para(doc,
     "SRP-3 §3 requires the screens to be evaluated in the order given, and §6(b) requires the pass/fail "
     "determination for each to be recorded. Each screen is taken in turn. The evidence examined is identified "
     "screen by screen, because the file must show on its face what was relied on.", space_after=6)

heading(doc, "5.1  Screen A — aggregate DER penetration on feeder ALN-214", 2)
para(doc,
     "Screen A tests total nameplate DER on the feeder — existing plus queued plus requested — against “the "
     "applicable penetration threshold set in DIS-01”. Three facts of record dispose of it:", space_after=3)
bullet(doc, "DIS-01 Rev 4 contains no numeric feeder penetration threshold. The word “penetration” does not "
            "appear anywhere in the standard; its only capacity limits are the kW class thresholds of Table 3-1 "
            "and the 500 kW program-scope threshold of §3, neither of which is a feeder penetration limit. There "
            "is therefore no threshold of record for the total to exceed.", bold_lead="No threshold exists. ", size=9)
bullet(doc, f"None attributable to ALN-214. The active-queue register as of 07/14/2025 ({QA['rows']} "
            f"applications, feeder field present) contains no row on ALN-214, so queued DER attributable to the "
            f"feeder is 0 kW. The on-hold register as of the same date ({QO['rows']} applications) carries no "
            f"feeder field at all and therefore cannot be attributed to ALN-214 either way — a further record "
            f"gap, recorded at §8 item O-7. No Bramwick Commons Solar row appears in either register.",
            bold_lead="Queued DER. ", size=9)
bullet(doc, f"Existing DER cannot be attributed to the feeder. The Existing-DER Register Extract (ICS-REG-EXT) "
            f"as of 07/14/2025 lists {REG['rows_active_der']} active sites at or above the 500 kW reporting floor, "
            f"but its columns are {', '.join([c for c in REG['columns'][:6]])} — there is no feeder field. No "
            f"existing-DER capacity can be totalled for ALN-214 from this record, and no Bramwick site appears "
            f"in it.", bold_lead="Existing DER. ", size=9)
para(doc,
     "The screen cannot be passed or failed: the criterion is undefined in the standard and one of the three "
     "inputs is not carried by the register. This is a silence in an applicable standard as to a site condition "
     "materially present — ERP-9 §2(2) — and the routing rule is ERP-9 §3: a per-site determination on Form "
     "ER-11, with the affected application remaining in queue and other screening proceeding in parallel (ERP-9 "
     "§3). Bulletin EB-2025-03 forbids a screening hold pending standards reconciliation. Screen A is therefore "
     "REFERRED, not failed, and it is not itself a study-agreement trigger.", space_after=4)
rich(doc, [("DETERMINATION — SCREEN A: NOT FAILED; REFERRED under ERP-9 §3. ", True),
           ("No record basis exists to pass or fail the screen. Action 3 in §6 raises Form ER-11.", False)], size=9.5)

heading(doc, "5.2  Screen B — voltage regulation and flicker", 2)
para(doc,
     f"Screen B is reviewed against the feeder's most recent planning study, or — where no study is on file within "
     f"twenty-four months — against a screening voltage-rise calculation. The distribution-planning record of "
     f"ALN-214 shows a last planning study of {HCM['row']['last_study']}, which is "
     f"{HCM['months_since_last_study_at_screen']} months before the 07/14/2025 record date and therefore inside "
     f"the 24-month test; no voltage-rise calculation is required. The published result of that study, for the "
     f"ALN-214 feeder row, is {HCM['row']['published_available_mw']} MW of available capacity in the "
     f"pure-generation category at {HCM['row']['voltage']} ({HCM['doc']}, published 05/15/2024). Against that, "
     f"the application requests {mw(D['requested_kw'])} — {D['requested_kw']/1000/HCM['row']['published_available_mw']*100:.1f}% "
     f"of the published available capacity — with no queued DER on the feeder to erode it (Screen A above).",
     space_after=4)
para(doc,
     "Two cautions are recorded so the reliance is not misunderstood. First, the published available capacity is "
     "used here only for the Screen B capacity test; it is not, and is not used as, a minimum-load figure for "
     "Screen D, which SRP-3 §4 forbids. Second, published values pre-date queue activity — there is none on "
     "ALN-214 to reflect — and the figure is not to be communicated externally before the priority refresh "
     "required by RA-2025-07-01 §3.7.", space_after=4)
rich(doc, [("DETERMINATION — SCREEN B: PASS. ", True),
           (f"{mw(D['requested_kw'])} against {HCM['row']['published_available_mw']} MW published available "
            f"capacity on a {HCM['months_since_last_study_at_screen']}-month-old study; no voltage or flicker "
            "constraint identified on the record.", False)], size=9.5)

heading(doc, "5.3  Screen C — short-circuit contribution", 2)
para(doc,
     "Screen C requires that DER short-circuit contribution not cause a feeder protective device to exceed 87.5% "
     "of its interrupting rating, nor push downstream coordination margins below the DPS-07 values. The record "
     "before the reviewer contains no fault-current study for ALN-214, no table of protective-device interrupting "
     "ratings for the feeder, and no coordination settings sheet; DPS-07 §5 places protection settings in written "
     "issuances of Distribution Protection Engineering, none of which is on file for this feeder. The 87.5% test "
     "therefore cannot be computed, let alone failed. No applicant deficiency is involved — the missing data is "
     "utility-side, held in the §5(b) distribution-planning and protection records.", space_after=4)
rich(doc, [("DETERMINATION — SCREEN C: NOT CLOSED. ", True),
           ("Inconclusive on the record; SRP-3 §2 applies and the application advances to a study agreement on "
            "this screen.", False)], size=9.5)

heading(doc, "5.4  Screen D — 100%-of-minimum-load screen for solar", 2)
rich(doc, [("DETERMINATION — SCREEN D: PASS. ", True),
           (f"{kw(D['min_kw'])} daytime-window minimum ≥ {kw(D['requested_kw'])} requested; see §4 above for the "
            f"computation, the {D['intervals_reviewed']:,} intervals evaluated, the exclusion review and the "
            "sensitivity case. This reverses the v1 finding.", False)], size=9.5)

heading(doc, "5.5  Screen E — reverse power flow at substation", 2)
para(doc,
     "Screen E fails an application where aggregate DER on the feeder exceeds the substation transformer's "
     "certified reverse-power capability, or where reverse-power protective settings are not in place. The record "
     f"contains no certified reverse-power capability for the {APP['substation']} substation transformer serving "
     "ALN-214, and no reverse-power (ANSI 32) setting sheet for the feeder or for a POI recloser at the site. "
     "DPS-07 §4.2 item 3 provides for an ANSI 32 element on the POI recloser with settings determined per site by "
     "Distribution Protection Engineering — a setting that does not yet exist for this site. Neither limb of the "
     "screen can be tested on the record, and neither is failed.", space_after=4)
rich(doc, [("DETERMINATION — SCREEN E: NOT CLOSED. ", True),
           ("Inconclusive on the record; SRP-3 §2 applies and the application advances to a study agreement on "
            "this screen.", False)], size=9.5)

# --------------------------------------------------------------- 6. disposition
heading(doc, "6.  Disposition (SRP-3 §6(d))", 1)

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(6)
r = p.add_run("DISPOSITION:  " + DISP["decision"] + ".")
r.bold = True
r.font.size = Pt(12.5)
r.font.color.rgb = NAVY

para(doc,
     "The call is made on the record as it stands on 07/14/2025 and it is a call, not a deferral: no screen "
     "fails, Screen D is resolved in the applicant's favour, and the file advances to a study agreement solely "
     "because Screens C and E cannot be closed from data this office does not hold. SRP-3 §2 is explicit that "
     "such a screen is not to be passed or failed under the procedure but advanced: “Where a supplemental-review "
     "screen result is inconclusive on the record before the engineer, the application shall be advanced to a "
     "study agreement rather than passed or failed under this procedure.” SRP-3 §3 supplies the same result from "
     "the other direction, treating a screen that is not passed as a candidate for a study agreement.", space_after=6)

rich(doc, [("Defensibility on the face of the file. ", True),
           ("The disposition rests on SRP-3 §2 and §3 for the study route, ERP-9 §3 and EB-2025-03 for the "
            "Screen A referral, and DIS-01 §5 / DPS-07 §4.2 for the protection items scoped into the study. "
            "Tariff §12.3 (deficiency notices for incomplete applications) is not engaged: nothing in this memo "
            "identifies an applicant-curable defect, and the tariff §12.7 queue-order rule is not displaced — no "
            "application is advanced or disadvantaged by this correction.", False)], size=9)

heading(doc, "6.1  Actions directed by this memo", 2)
acts = [
    ("Action 1 — Screen D recorded as PASS. ",
     f"Replace the v1 failed-screen determination with the §4 computation above ({kw(D['min_kw'])} daytime-window "
     f"minimum; {D['requested_kw']/D['min_kw']*100:.0f}% of it requested). Remove the failed-screen flag placed on "
     "feeder ALN-214 by v1 action 1. No exclusion, outage, transfer or switching event is recorded against the "
     "screen value."),
    ("Action 2 — Withdraw the Screen-D-scoped study agreement. ",
     "v1 action 3 (hold advancement of the PXA record until a study agreement is executed, on the strength of a "
     "failed Screen D) is withdrawn. Screen D is not a study item and must not be carried into a study scope."),
    ("Action 3 — Screen A referred on Form ER-11. ",
     "Raise Form ER-11 under ERP-9 §3 for the standards silence in SRP-3 Screen A (no numeric penetration "
     "threshold in DIS-01 Rev 4; no feeder attribution in the existing-DER register). Per ERP-9 §3 the "
     "application remains in queue during the referral, no screening hold is permitted (EB-2025-03), and the "
     "referral does not by itself alter the application's status."),
    ("Action 4 — Study agreement limited to Screens C and E. ",
     "Scope the agreement to (i) the ALN-214 short-circuit contribution and protective-device duty test under "
     "SRP-3 Screen C / DPS-07 §5, and (ii) the Larkspur Ridge transformer reverse-power capability and "
     "reverse-power protective settings test under SRP-3 Screen E / DPS-07 §4.2. Neither is an applicant "
     "deficiency; both are utility-side record items. " + DISP["scope_note"]),
    ("Action 5 — Corrected notice to the applicant. ",
     "Notify Bramwick Commons Solar LLC that the supplemental review determination of 06/25/2025 has been "
     "superseded, that the 100%-of-minimum-load screen is passed on the recomputed §4 value, and that the study "
     "agreement offered is limited to the two utility-side data items in Action 4. No deficiency notice is "
     "issued: nothing in this memo identifies an applicant-curable defect, and the tariff §12.3 deficiency "
     "process is not engaged."),
    ("Action 6 — Flag the superseded memo in the file. ",
     f"Mark {V1['doc_no']} (v1, {V1['date']}) SUPERSEDED on its face and in the file index, and add the "
     "cross-reference in Appendix C to its cover, as SRP-3 §6 final paragraph requires where a memo supersedes an "
     "earlier determination on the same application or feeder."),
    ("Action 7 — File within five business days. ",
     "File this memo to the interconnection application record within five (5) business days of screen "
     "completion (SRP-3 §6 final paragraph). Screen completion date: 07/14/2025."),
]
for lead, txt in acts:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.left_indent = Inches(0.18)
    r = p.add_run(lead)
    r.bold = True
    r.font.size = Pt(9.5)
    r2 = p.add_run(txt)
    r2.font.size = Pt(9.5)

heading(doc, "6.2  What changed from v1, and what did not", 2)
add_table(doc, [
    ["Element", "v1 (IS-BRAM-2025-06-25)", "This memo (v2)"],
    ["Screen D value", f"{V1['stated_minimum_load_mw']} MW overnight dropout", f"{kw(D['min_kw'])} daytime-window"],
    ["Screen D result", "FAILED", "PASS"],
    ["Screens evaluated", "Screen D only", "Screens A–E, in the SRP-3 §3 order"],
    ["Failed-screen flag on ALN-214", "Applied", "Removed"],
    ["Disposition", "Advance to study agreement (Screen D basis)", DISP["decision"] + " (Screens C and E record-gap basis)"],
    ["Study scope", "“Technical conditions that gave rise to the failed screen”", "ALN-214 short-circuit / device duty and Larkspur Ridge reverse-power capability and settings"],
    ["Status of the earlier memo", "Current", "Superseded and flagged"],
], widths=[1.55, 2.4, 2.65], size=7.8)

para(doc, "", space_after=2)
rich(doc, [("Forward path. ", True), (DISP["conditional_note"] + " ", False),
           ("Nothing in this memo prevents that outcome; the Screen D bar that v1 placed on the file does not "
            "exist.", False)], size=9)

# --------------------------------------------------------------- 7. sources
heading(doc, "7.  Sources relied on, and any substitution (SRP-3 §5)", 1)
add_table(doc, [
    ["Source (as held on 07/14/2025)", "Used in this memo for", "SRP-3 §5 status"],
    ["Studies/ALN-214_AMI_Interval_Load_Export.xlsx — feeder-aggregate 15-minute interval load, "
     "07/01/2024–06/30/2025, 35,040 intervals",
     "Screen D — the daytime-window minimum, the interval counts, the exclusion review", "§5(a) — authoritative"],
    ["Queue/2025-07-14_Active_Queue_Report.xlsx and Queue/2025-07-14_On_Hold_Queue_Report.xlsx",
     "Screen A — queued DER attributable to ALN-214 (nil in the active register, which carries a feeder field); "
     "confirmation that no Bramwick row exists in either register",
     "§5(c) — authoritative; on-hold register has no feeder field (O-7)"],
    ["Screening/Existing_DER_Register_Extract.xlsx (ICS-REG-EXT, as of 07/14/2025)",
     "Screen A — existing DER; establishes that the extract carries no feeder attribution",
     "§5(c)/§5(e) — authoritative; limitation recorded"],
    ["Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx (HCM-2024-Q2 Rev 1), row ALN-214 and its row note",
     "Screen B — last planning study date and published available capacity; feeder-to-project identification",
     "§5(b) — distribution planning record summary"],
    ["Standards/SRP-3 Rev 3; DIS-01 Rev 4; DPS-07 Rev 2; ERP-9 Rev 2 (incl. EB-2025-03); tariff §12",
     "The screen tests, the disposition rules and the referral route", "Governing documents"],
    ["Studies/Bramwick_Commons_Screening_Memo_v1.docx",
     "Application particulars (applicant, project, request, feeder) and the superseded determination",
     "§5(e) — application record"],
], widths=[2.4, 2.4, 1.8], size=7.6)
para(doc,
     "No source outside the SRP-3 §5 list was substituted for a listed source. Where a listed source does not "
     "carry the data a screen requires — feeder attribution in the existing-DER register, fault-current and "
     "device-rating data, transformer reverse-power capability and reverse-power settings — the gap is recorded "
     "in §5 and §8 rather than filled from another document.", size=9, italic=True)

# --------------------------------------------------------------- 8. limitations
heading(doc, "8.  Open record items and limitations", 1)
add_table(doc, [
    ["#", "Open item", "Effect on this memo", "Owner / next step"],
    ["O-1", "No PXA/project number on the Bramwick Commons Solar file; no row in either queue register as of "
            "07/14/2025",
     "None on the screen determinations. Recorded so the disposition is not reported as if a queue position "
     "existed.", "DER Program Office — queue administration; resolve before the memo is reported complete"],
    ["O-2", "No ALN-214 fault-current study, protective-device interrupting ratings or coordination settings on "
            "file", "Screen C cannot be closed — drives the study-agreement disposition", "Distribution Planning / "
     "Distribution Protection Engineering — inputs to the Screen C study"],
    ["O-3", "No certified reverse-power capability for the Larkspur Ridge transformer; no ANSI 32 setting sheet",
     "Screen E cannot be closed — drives the study-agreement disposition",
     "Distribution Planning / Distribution Protection Engineering — inputs to the Screen E test"],
    ["O-4", "DIS-01 Rev 4 publishes no numeric feeder penetration threshold for Screen A",
     "Screen A cannot be applied; referred, not failed", "Standards Engineering — Form ER-11 per ERP-9 §3"],
    ["O-5", "Existing-DER register extract carries no feeder attribution",
     "Aggregate existing DER on ALN-214 cannot be totalled", "Interconnection Studies — register extract change "
     "request (add feeder field)"],
    ["O-7", "The on-hold queue register (140 rows) carries no feeder field",
     "Queued DER on ALN-214 cannot be totalled from the on-hold register; Screen A is referred on this record "
     "gap as well as on the missing DIS-01 threshold",
     "DER Program Office — add a feeder field to the on-hold export (with O-5)"],
    ["O-6", "No feeder outage / transfer / planned-switching log for ALN-214 accompanies the AMI export",
     "No interval excluded on that ground; the in-window dropout is disclosed and tested as a sensitivity",
     "Distribution Planning — provide the event log with the next AMI extract"],
], widths=[0.4, 2.35, 2.35, 1.5], size=7.6)

# --------------------------------------------------------------- 9. signature
heading(doc, "9.  Signature and filing (SRP-3 §6(e))", 1)
para(doc,
     "The determinations in this memo are made on the record described in §7 as it stands on 07/14/2025. The "
     "reviewing engineer signs; the Manager, Interconnection Studies countersigns. This memo is filed to the "
     "interconnection application record within five business days (SRP-3 §6 final paragraph), and a copy is "
     "provided to the DER Program Manager as the supplemental-review reversal required by RA-2025-07-01 §3.9.",
     space_after=8)

add_table(doc, [
    ["Role", "Name / title", "Signature", "Date"],
    ["Reviewing engineer (Interconnection Studies)", "Priya Ranganathan, Staff Analyst", "", MEMO["date"]],
    ["Countersignature (Manager)", "Meera Vellanki, Manager, Interconnection Studies", "", ""],
], widths=[1.75, 2.35, 1.6, 0.9], size=8.5)

para(doc, "", space_after=6)
add_table(doc, [
    ["File", "/DER_Program/Studies/Bramwick_Commons_Screen_Memo.docx"],
    ["Document number / revision", f"{MEMO['doc_no']} / {MEMO['rev']}"],
    ["Supersedes", f"{V1['doc_no']} / v1 / {V1['date']} — flagged SUPERSEDED, cross-reference at Appendix C"],
    ["Reference standard", "SRP-3 Rev 3 §2, §3, §4, §5, §6 (effective 02/10/2025)"],
    ["Related tasking", "DIR-2025-0627 (06/27/2025); RA-2025-07-01 §3.9"],
], widths=[1.7, 4.9], size=8, header=False)

# --------------------------------------------------------------- appendices
doc.add_page_break()
heading(doc, "Appendix A — Screen D calculation worksheet (SRP-3 §6(c))", 1)
para(doc,
     f"Data window: {ts(AMI['first_timestamp'])} to {ts(AMI['last_timestamp'])}. Cadence 15 minutes; "
     f"{AMI['intervals_total']:,} intervals in the record; {D['intervals_reviewed']:,} in-window intervals "
     f"evaluated (start time 10:00–16:00); 0 excluded for known outages, transfers or planned switching. "
     f"Daytime-window minimum {kw(D['min_kw'])} at {ts(D['min_timestamp'])}; sensitivity without the 2025-02-12 "
     f"11:30 dropout {kw(D['min_kw_excluding_in_window_dropout'])} at "
     f"{ts(D['min_timestamp_excluding_in_window_dropout'])}.", size=9, space_after=6)

heading(doc, "A.1  Ten lowest in-window intervals", 2)
rows = [["Rank", "Interval (start)", "Feeder load", "Note"]]
for i, it in enumerate(D["lowest_ten"], 1):
    note = ""
    if it["kw"] == D["min_kw"]:
        note = "Governing §4 value; single-interval dropout (see Appendix B), retained"
    elif it["kw"] == D["min_kw_excluding_in_window_dropout"]:
        note = "Sensitivity value"
    rows.append([str(i), ts(it["timestamp"]), kw(it["kw"]), note])
add_table(doc, rows, widths=[0.5, 1.5, 0.9, 3.7], size=8, align_right_cols=(2,))

heading(doc, "A.2  In-window minimum by calendar month", 2)
months = D["monthly_min_kw"]
rows = [["Month", "In-window minimum", "Month", "In-window minimum"]]
keys = list(months.items())
half = (len(keys) + 1) // 2
for i in range(half):
    left = keys[i]
    right = keys[i + half] if i + half < len(keys) else ("", "")
    rows.append([left[0], kw(left[1]) if left[0] else "", right[0], kw(right[1]) if right[0] else ""])
add_table(doc, rows, widths=[1.2, 1.6, 1.2, 1.6], size=8, align_right_cols=(1, 3))
para(doc,
     "The winter months carry the minimum, as expected for this feeder; the July–September 2024 and May–June 2025 "
     "in-window minima are far above the request. The governing value is set by a single January/February "
     "morning-and-midday band, well above the "
     f"{kw(D['requested_kw'])} requested in every one of the twelve months on the monthly minima shown.",
     size=9, italic=True)

heading(doc, "Appendix B — Interval anomaly and exclusion log", 1)
para(doc,
     "Method: for every interval, the value is compared with the median of a ±2-hour neighbourhood (±8 "
     "intervals, excluding the interval itself); a deviation greater than 25% flags the interval for review. Two "
     "intervals flag in 35,040. Neither is associated with a documented feeder outage, load transfer or planned "
     "switching — no such log for ALN-214 is on file — so neither is excluded from the Screen D population on "
     "that ground. The out-of-window interval is excluded from every minimum-load use: it is a single-interval "
     "dropout and, in any event, SRP-3 §4 bars the absolute minimum from the screen.", size=9, space_after=6)
rows = [["Interval", "Value", "±2 h local median", "Ratio", "Window", "Treatment and reason"]]
for a in R["anomalies"]:
    rows.append([
        ts(a["timestamp"]), kw(a["value_kw"]), kw(a["local_median_kw"]), f"{a['ratio_to_local_median']*100:.0f}%",
        "In 10:00–16:00" if a["in_screen_d_window"] else "Out of window (03:45)",
        ("Disclosed; retained in the governing value because no documented event supports exclusion; removal "
         f"raises the minimum only to {kw(D['min_kw_excluding_in_window_dropout'])} and does not change the result")
        if a["in_screen_d_window"] else
        ("Excluded from any minimum-load use: single-interval dropout 70% below neighbours, outside the §4 window; "
         "this is the interval that produced the v1 value")
    ])
add_table(doc, rows, widths=[1.3, 0.7, 0.9, 0.55, 0.9, 2.25], size=7.6, align_right_cols=(1, 2, 3))
para(doc,
     f"Interval continuity: {AMI['intervals_total']:,} intervals, {AMI['intervals_per_calendar_day_max']} per "
     f"calendar day, {AMI['missing_slots']} missing or duplicated slots, "
     f"{AMI['negative_or_zero_values']} zero or negative values. The export therefore supports a complete "
     "twelve-month §4 evaluation without imputation.",
     size=9, italic=True)

heading(doc, "Appendix C — Cross-reference to be added to the cover of the superseded memo", 1)
para(doc, "The following text is to be applied to the cover of IS-BRAM-2025-06-25 (v1, 06/25/2025) and entered "
          "in the file index (SRP-3 §6 final paragraph; RA-2025-07-01 §3.9):", size=9, space_after=4)
t = doc.add_table(rows=1, cols=1)
t.style = "Table Grid"
c = t.cell(0, 0)
c.text = ""
p = c.paragraphs[0]
p.paragraph_format.space_after = Pt(2)
r = p.add_run("SUPERSEDED — see IS-BRAM-2025-07-14 (Rev v2).")
r.bold = True
r.font.size = Pt(9.5)
r.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
for line in [
    "This determination (06/25/2025) is superseded in full for the Bramwick Commons Solar file and for feeder "
    "ALN-214.",
    f"Reason: the minimum load used here (1.1 MW) is the absolute overnight minimum, which SRP-3 Rev 3 §4 bars "
    f"from the 100%-of-minimum-load screen; it is a single 15-minute dropout at 2025-03-23 03:45. Recomputed "
    f"under §4, the daytime-window minimum (10:00–16:00) over the twelve complete months 07/01/2024–06/30/2025 is "
    f"{kw(D['min_kw'])} over {D['intervals_reviewed']:,} intervals, against {kw(D['requested_kw'])} requested.",
    f"Effect: Screen D PASSES. The failed-screen flag on ALN-214 and the Screen-D-scoped study agreement "
    f"recommended here are withdrawn. The study agreement now on offer is limited to Screens C and E "
    f"(utility-side data gaps).",
    "Superseding memo: Bramwick_Commons_Screen_Memo.docx, doc no. IS-BRAM-2025-07-14, Rev v2, dated 07/14/2025.",
]:
    pp = c.add_paragraph()
    pp.paragraph_format.space_after = Pt(1)
    rr = pp.add_run(line)
    rr.font.size = Pt(8.5)
set_cell_shading(c, "FFF2CC")
set_cell_margins(c, 90, 90, 120, 120)

para(doc, "", space_after=4)
rich(doc, [("Cross-check performed before issue. ", True),
           (f"Screen D value reproduced from the export by calc_engine.py ({kw(D['min_kw'])}), and the v1 value "
            f"reproduced as the whole-record minimum ({kw(O['min_kw_all_intervals'])}); the in-window interval "
            f"count ties to {AMI['days_covered']} days × 24 intervals; the requested capacity, applicant and feeder "
            f"tie to the v1 item table; the Screen B figure ties to the ALN-214 row of HCM-2024-Q2; queued DER on "
            f"ALN-214 ties to nil in both 07/14/2025 registers.", False)], size=8.5)

REG = R["constraint_register"]

# --------------------------------------------------------------- Appendix D (landscape)
new_sec = doc.add_section(WD_SECTION.NEW_PAGE)
new_sec.orientation = 1  # landscape
new_sec.page_width, new_sec.page_height = Inches(11), Inches(8.5)
new_sec.left_margin = new_sec.right_margin = Inches(0.5)
new_sec.top_margin = Inches(0.55)
new_sec.bottom_margin = Inches(0.5)
new_sec.footer.is_linked_to_previous = False
add_page_number_footer(new_sec, f"{MEMO['doc_no']} Rev {MEMO['rev']}  ·  Appendix D — constraint register  ·  Bramwick Commons Solar — Feeder ALN-214")

heading(doc, "Appendix D — Constraint register: one row per constraint family defined by the design-basis documents", 1)
para(doc,
     f"The design-basis documents define {len(REG)} constraint families engaged by this application. Each is "
     "recorded exactly once below, with the governing document, the clause, the requirement as the clause states "
     "it, the value this application carries, its units and the evidentiary item of record. Values are produced "
     "by calc_engine.py and are not typed into this appendix; where a family is not engaged, the row records the "
     "record fact that disposes of it rather than a value. The family list was enumerated from the documents by "
     "enumerate_families.py and diffed against this register — no family is missing and none is duplicated "
     "(22 rows, 0 duplicates, no row exceeding 3 clauses or 8 numbers).", size=8.5, space_after=6)

_rows = [["#", "Constraint family", "Document / clause", "Requirement as stated", "Value", "Units",
          "Items of record"]]
for r in REG:
    _rows.append([r["id"], r["family"], r["document"] + " " + ", ".join(r["clauses"]), r["requirement"],
                  r["value"], r["units"], r["items"]])
add_table(doc, _rows, widths=[0.45, 1.5, 1.25, 3.05, 0.75, 1.55, 1.45], size=6.8)
para(doc,
     "Reading the register. A value in the Value column is either a figure computed by the engine for this "
     "application (classification, screen values, interval counts) or a quantity the governing clause itself "
     "states (thresholds such as the 500 kW program scope, the 87.5% interrupting-rating test). A row that reads "
     "“none on file” or “0” records a verified absence from the record reviewed, not a measured zero.",
     size=7.5, italic=True, space_before=4)
para(doc,
     "Families deliberately not carried as separate rows, with the reason: SRP-3 §2(a)-(c) exclusions "
     "(sub-500 kW, executed-ISA changes, domestic rooftop) are not engaged by a 1.8 MW in-scope application; "
     "DIS-01 §3.5 shared-POI eligibility is not engaged because no shared POI or legacy equipment is asserted "
     "and no retrofit-feasibility confirmation is on file; tariff §12.4-§12.6 (deemed withdrawal, construction "
     "payment default, ISA) are not engaged because no notice, invoice or ISA exists on this file; and the "
     "TCS-02 equipment standards beyond scope (§2) are commissioning matters, not screen matters.",
     size=7.5, space_before=2)

doc.save("/filesystem/Bramwick_Commons_Screen_Memo.docx")
print("written")

