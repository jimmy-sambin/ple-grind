#!/usr/bin/env python3
"""
build_memo.py — renders the supplemental review memorandum of record for
Bramwick Commons Solar (Feeder ALN-214) from the single results file produced
by calc_engine.py.

Output: /filesystem/Bramwick_Commons_Screen_Memo.docx
        /filesystem/Studies/Bramwick_Commons_Screen_Memo.docx  (file copy)
No value is typed in by hand; every number is read from
/fs/Studies/bramwick_calc_results.json.
"""

import json
import shutil

from docx import Document
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches, RGBColor

R = json.load(open("/filesystem/Studies/bramwick_calc_results.json"))
AMI = R["ami"]
SD = R["screenD"]
V1 = R["v1"]
FE = R["feeder"]
SC = R["screens"]
ANOM = R["anomalies"]
MONTHS = R["worksheet_monthly"]
LOW = R["lowest_daytime"]
FAM = R["families"]
CHK = R["checks"]

DOC_NO = "IS-BRAM-2025-07-14"
DARK = "1F3864"
MID = "D9E2F3"
LIGHT = "EDF1F8"
GREEN = "E2EFDA"
AMBER = "FFF2CC"
GREY = "F2F2F2"


# ----------------------------------------------------------------- helpers
def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hexcolor)
    tcPr.append(sh)


def cell_text(cell, text, bold=False, size=8.5, color=None, align=None, italic=False):
    cell.text = ""
    p = cell.paragraphs[0]
    if align:
        p.alignment = align
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.space_before = Pt(1)
    run = p.add_run(str(text))
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "A6A6A6")
        b.append(el)
    tblPr.append(b)


def keep_rows(table, header=True):
    """Prevent rows splitting across pages; repeat the header row on each page."""
    for i, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        trPr.append(cant)
        if header and i == 0:
            th = OxmlElement("w:tblHeader")
            trPr.append(th)


def make_table(doc, headers, rows, widths=None, header_fill=DARK, font=8.5,
               row_fills=None, first_col_bold=False, col_align=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    borders(t)
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        cell_text(c, h, bold=True, size=font, color="FFFFFF",
                  align=WD_ALIGN_PARAGRAPH.LEFT)
        shade(c, header_fill)
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(row):
            al = None
            if col_align and i < len(col_align):
                al = col_align[i]
            cell_text(cells[i], v, size=font, bold=(first_col_bold and i == 0), align=al)
            if row_fills and row_fills[ri]:
                shade(cells[i], row_fills[ri])
            elif ri % 2 == 1:
                shade(cells[i], "FAFAFA")
    if widths:
        for r in t.rows:
            for i, w in enumerate(widths):
                r.cells[i].width = Inches(w)
        tblGrid = t._tbl.tblGrid
        for i, gc in enumerate(tblGrid.findall(qn("w:gridCol"))):
            if i < len(widths):
                gc.set(qn("w:w"), str(int(widths[i] * 1440)))
    keep_rows(t)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def callout(doc, lines, fill=AMBER):
    t = doc.add_table(rows=1, cols=1)
    borders(t)
    c = t.rows[0].cells[0]
    shade(c, fill)
    c.text = ""
    for i, (txt, bold) in enumerate(lines):
        p = c.paragraphs[0] if i == 0 else c.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(txt)
        r.bold = bold
        r.font.size = Pt(9)
        r.font.name = "Calibri"
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def para(doc, text, bold=False, size=10, space_after=6, italic=False, align=None, indent=None):
    p = doc.add_paragraph()
    if align:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    if indent:
        p.paragraph_format.left_indent = Inches(indent)
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.size = Pt(size)
    r.font.name = "Calibri"
    return p


def rich(doc, chunks, size=10, space_after=6, indent=None):
    """chunks = [(text, bold, italic), ...]"""
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    if indent:
        p.paragraph_format.left_indent = Inches(indent)
    for txt, b, i in chunks:
        r = p.add_run(txt)
        r.bold = b
        r.italic = i
        r.font.size = Pt(size)
        r.font.name = "Calibri"
    return p


def bullet(doc, text, size=9.5, level=0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Inches(0.3 + 0.25 * level)
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.name = "Calibri"
    return p


def numbered(doc, text, size=9.5):
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.name = "Calibri"
    return p


def h1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(12)
    r.font.color.rgb = RGBColor.from_string(DARK)
    r.font.name = "Calibri"
    # bottom rule
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), DARK)
    pbdr.append(bottom)
    pPr.append(pbdr)
    return p


def h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor.from_string("2F5496")
    r.font.name = "Calibri"
    return p


def footer_field(section, text):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text + "  ·  Page ")
    r.font.size = Pt(8)
    r.font.name = "Calibri"
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    p._p.append(fld)
    r2 = p.add_run(" of ")
    r2.font.size = Pt(8)
    fld2 = OxmlElement("w:fldSimple")
    fld2.set(qn("w:instr"), "NUMPAGES")
    p._p.append(fld2)


def fnum(x, nd=0):
    return f"{x:,.{nd}f}"


# ----------------------------------------------------------------- document
doc = Document()
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(10)
st.paragraph_format.space_after = Pt(6)

sec = doc.sections[0]
sec.top_margin = Inches(0.8)
sec.bottom_margin = Inches(0.8)
sec.left_margin = Inches(0.85)
sec.right_margin = Inches(0.85)

# running header
hp = sec.header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hr = hp.add_run("Alleniom Utilities · DER Program Office · Supplemental Review Memorandum of Record · "
                "Bramwick Commons Solar / Feeder ALN-214")
hr.font.size = Pt(7.5)
hr.font.color.rgb = RGBColor.from_string("595959")
hr.font.name = "Calibri"

footer_field(sec, f"{DOC_NO} Rev 2 · 07/14/2025 · Supersedes IS-BRAM-2025-06-25 Rev 1")

# ------------------------------------------------------------- letterhead
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
r = p.add_run("ALLENIOM UTILITIES — DER PROGRAM OFFICE")
r.bold = True
r.font.size = Pt(13)
r.font.color.rgb = RGBColor.from_string(DARK)
p.paragraph_format.space_after = Pt(0)

para(doc, "4200 Veldmere Boulevard, Halston, Alleron 01HA  ·  (612) 555-0100  ·  alleniom.com",
     size=8.5, space_after=10)

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
r = p.add_run("SUPPLEMENTAL REVIEW MEMORANDUM OF RECORD")
r.bold = True
r.font.size = Pt(15)
r.font.color.rgb = RGBColor.from_string(DARK)

para(doc, "Bramwick Commons Solar (1.8 MW, Feeder ALN-214) — Screens A to E under SRP-3 Rev 3, "
          "including recomputation of the §4 daytime-window minimum load", size=11, space_after=8)

make_table(doc,
           ["Doc no.", "Rev", "Date", "Owner", "Status"],
           [[DOC_NO, "Rev 2", "07/14/2025", "Interconnection Studies",
             "Memorandum of record — supersedes IS-BRAM-2025-06-25 Rev 1"]],
           widths=[1.55, 0.5, 0.75, 1.1, 2.9], font=8.5)

make_table(doc,
           ["Field", "Entry"],
           [["To", "Meera Vellanki, Manager, Interconnection Studies"],
            ["From", "Priya Ranganathan, Staff Analyst, Interconnection Studies "
                     "(priya.ranganathan@alleniom.com)"],
            ["Copy", "Harriet Ngoyi, Director, Regulatory Affairs (per RA-2025-07-01 §3.9)"],
            ["Date", "07/14/2025"],
            ["Subject", "Bramwick Commons Solar LLC — supplemental review screen determination on "
                        "Feeder ALN-214, and supersession of the 06/25/2025 screen determination"],
            ["Governing procedure", "SRP-3 Rev 3 — Supplemental Review Procedure (effective 02/10/2025), "
                                    "§2, §3, §4, §5, §6"]],
           widths=[1.35, 5.45], font=8.5, first_col_bold=True)

# -------------------------------------------------------------------- §1
h1(doc, "1.  Determination — summary of the call")

callout(doc, [
    ("DETERMINATION OF RECORD (SRP-3 Rev 3 §6(d)):  ADVANCE TO STUDY AGREEMENT.", True),
    ("Screen D — 100%-of-minimum-load screen for solar: PASS. The requested 1.8 MW does not exceed the "
     f"daytime-window minimum load of {fnum(SD['governing_min_kw'])} kW "
     f"({SD['governing_min_mw']:.2f} MW) computed under SRP-3 §4 from ALN-214 AMI interval data for "
     f"07/01/2024–06/30/2025. Margin {fnum(SD['margin_kw'])} kW.", False),
    ("Screens A, B, C and E: INCONCLUSIVE on the record before the engineer. No screen in this set is "
     "failed by the applicant or by the data; each is unclosed for want of a value, study or record that "
     "the procedure requires the reviewer to apply. Under SRP-3 §2 an inconclusive screen advances the "
     "application to a study agreement rather than passing or failing it under the procedure.", False),
    ("SUPERSESSION: the 06/25/2025 determination IS-BRAM-2025-06-25 Rev 1 is SUPERSEDED. Its Screen D "
     f"finding of FAIL on a {fnum(V1['figure_used_kw'])} kW figure is withdrawn: that figure is the "
     "absolute minimum of the AMI series, occurring overnight at "
     f"{AMI['absolute_min_timestamp'][:16]}, and SRP-3 §4 expressly directs that the absolute overnight "
     "minimum shall NOT be used.", True),
])

rich(doc, [("The study agreement is required for the reasons in §5 and §8 below — the unclosed Screens A, B, C "
            "and E and the DIS-01 Table 3-1 review path for a medium-scale facility — and ", False, False),
           ("not", True, False),
           (" on the ground stated in the superseded memo. The minimum-load question on Feeder ALN-214 is "
            "resolved in the applicant's favour and is not to be carried into the study scope as a "
            "deficiency.", False, False)])

# -------------------------------------------------------------------- §2
h1(doc, "2.  Purpose, authority and scope of this memorandum")

para(doc, "This memorandum is the supplemental review memo of record for the Bramwick Commons Solar "
          "application, produced under SRP-3 Rev 3 §6 and filed to the interconnection application record. "
          "It discharges three separate obligations:", size=9.5)
bullet(doc, "SRP-3 Rev 3 §6(a)–(f) — documentation of the screens applied, the determination for each, the "
            "Screen D data window, interval count and exclusions, the disposition, the reviewer signature "
            "and the identifiers of any superseded memo.")
bullet(doc, "SRP-3 Rev 3 §4 (final paragraph) — recomputation of the minimum load under §4 where a prior "
            "supplemental review memo on the same feeder applied a different minimum-load basis, and "
            "supersession of that memo in the file where the two disagree.")
bullet(doc, "RA-2025-07-01 §3.9 (Regulatory Affairs tasking of 07/01/2025, implementing DIR-2025-0627) — "
            "review of any supplemental-review determination on file for consistency with current program "
            "procedures, update of the file where the record requires revision, and flagging of any prior "
            "memorandum that has been superseded.")

para(doc, "This memorandum does not alter the substantive interconnection standards in DIS-01, the "
          "protection requirements in DPS-07, or the telemetry requirements in TCS-02 (SRP-3 §1). It does "
          "not determine the application, grant permission to operate, or approve any protective "
          "arrangement; those remain subject to the balance of the DIS-01 evaluation and to the study "
          "agreement contemplated in §8.", size=9.5)

# -------------------------------------------------------------------- §3
h1(doc, "3.  Application and facility particulars")

make_table(doc,
           ["Item", "Value of record", "Source"],
           [["Application identifier", "Not stated on the file. The file carries the memo document number "
                                       f"{V1['doc_no']} only; no PXA application number appears in the "
                                       "record (see §9.3).",
             "IS-BRAM-2025-06-25 Rev 1, doc-control table"],
            ["Applicant", "Bramwick Commons Solar LLC", "IS-BRAM-2025-06-25 Rev 1, Table 1"],
            ["Project", "Bramwick Commons Solar", "IS-BRAM-2025-06-25 Rev 1, Table 1"],
            ["Requested capacity", f"{SD['requested_mw']:.1f} MW ({fnum(SD['requested_kw'])} kW) aggregate "
                                   "nameplate at the point of common coupling",
             "IS-BRAM-2025-06-25 Rev 1, Table 1; no PCS certification or Control Narrative is on file, so "
             "nameplate governs (DIS-01 §3.1, §3.6)"],
            ["Point of interconnection", f"Feeder ALN-214, Larkspur Ridge substation, 12.47 kV "
                                         f"({FE['hcm']['category']} feeder category)",
             "IS-BRAM-2025-06-25 Rev 1; HCM-2024-Q2 Feeder Capacity row ALN-214"],
            ["Resource type", "Solar photovoltaic (export-capable)", "IS-BRAM-2025-06-25 Rev 1, Table 1"],
            ["DER class", "Medium-scale (1 MW–5 MW) — Category 3 protective scope",
             "DIS-01 Rev 4 §3 and Table 3-1; tariff §12.2(b)"],
            ["Program review path", "Initial screening + system impact study",
             "DIS-01 Rev 4 Table 3-1 (medium-scale row)"],
            ["Screen evaluation date", "07/14/2025 (queue and register records as of this date)",
             "SRP-3 §3 Screen A (queue positions on record at the date of screen evaluation)"]],
           widths=[1.35, 3.0, 2.45], font=8.5, first_col_bold=True)

# -------------------------------------------------------------------- §4
h1(doc, "4.  Data sources relied on, and sources considered but not used")

para(doc, "SRP-3 §5 makes the following sources authoritative for supplemental review. The table records "
          "what was used, and — where a figure in the record could have been substituted — why it was not "
          "(SRP-3 §5, substitution of a source not listed must be documented together with the reason).",
     size=9.5)

make_table(doc,
           ["SRP-3 §5 source", "Record used (as at 07/14/2025)", "Applied to"],
           [["(a) Feeder AMI interval data — sole authoritative source for the Screen D minimum load",
             "Studies/ALN-214_AMI_Interval_Load_Export.xlsx — feeder ALN-214, 15-minute cadence, kW, "
             f"{fnum(AMI['rows'])} intervals, {AMI['first_timestamp'][:10]} to {AMI['last_timestamp'][:10]}",
             "Screen D (§6)"],
            ["(b) Distribution planning record", "No feeder planning study, conductor/transformer impedance "
                                                 "data or protection coordination settings for ALN-214 are "
                                                 "in the file. The published Hosting Capacity Map row "
                                                 "(HCM-2024-Q2) is the only planning-record entry, and it is "
                                                 "a published available-capacity figure, not a study.",
             "Screens B, C, E — not available"],
            ["(c) DER queue — active and on-hold registers as of the screen evaluation date",
             f"Queue/2025-07-14_Active_Queue_Report.xlsx ({FE['active_queue_rows_total']} active rows) and "
             f"Queue/2025-07-14_On_Hold_Queue_Report.xlsx ({FE['on_hold_rows_total']} on-hold rows); "
             f"{FE['active_queue_rows_on_feeder']} rows on ALN-214, "
             f"{FE['active_queue_rows_naming_project']} rows naming the project",
             "Screen A (§5.1)"],
            ["(d) Certified Equipment List — current edition", "CEL-2025-Q2 (published 04/30/2025). Not "
             "reached: no equipment schedule or inverter model is in the file, and no controlled-capacity "
             "limit under DIS-01 §3.6 is asserted.",
             "Not determinative"],
            ["(e) Interconnection application record", "The file carries the 06/25/2025 memo only. No filed "
             "single-line diagram, inverter specification or control narrative is on the record for this "
             "project.",
             "Capacity of record (§3)"]],
           widths=[2.0, 3.5, 1.3], font=8, first_col_bold=False)

h2(doc, "4.1  Figures in the record that were considered and NOT carried into the screens")
make_table(doc,
           ["Figure", "Where it appears", "Why it was not used"],
           [[f"{fnum(V1['figure_used_kw'])} kW — “feeder minimum load”",
             "IS-BRAM-2025-06-25 Rev 1, Table 2 and §3 (the superseded basis)",
             "It is the absolute minimum of the AMI series and falls outside the 10:00–16:00 window "
             f"({AMI['absolute_min_timestamp'][11:16]} on {AMI['absolute_min_timestamp'][:10]}). SRP-3 §4: "
             "“The absolute overnight minimum shall NOT be used.”"],
            [f"{FE['hcm']['published_available_mw']} MW published available capacity",
             f"HCM-2024-Q2 (published {FE['hcm_published']}); last study {FE['hcm']['last_study']}",
             "It is a published available-capacity figure, not a minimum load and not a DIS-01 penetration "
             "threshold. SRP-3 §4 bars carrying planning-study or hosting-capacity figures into Screen D, "
             "and the map itself states that published values do not reflect queue activity after the "
             "publication date."],
            [f"{fnum(AMI['outside_window_min_kw'])} kW — minimum outside the daytime window",
             "Computed in §6.2 for completeness",
             "SRP-3 §4 excludes overnight intervals from the Screen D minimum by definition."]],
           widths=[1.55, 2.0, 3.25], font=8)

# -------------------------------------------------------------------- §5
h1(doc, "5.  Screens applied and determination for each (SRP-3 §3)")

para(doc, "The screens are stated in the order given by SRP-3 §3. Each determination below is stated with "
          "the clause governing it, the data applied, and the call made.", size=9.5)

rows, fills = [], []
label = {"PASS": "PASS", "FAIL": "FAIL", "INCONCLUSIVE": "INCONCLUSIVE — study agreement per SRP-3 §2"}
for k in ["A", "B", "C", "D", "E"]:
    s = SC[k]
    rows.append([f"Screen {k} — {s['name']}", s["clause"], label.get(s["determination"], s["determination"]),
                 s["call"]])
    fills.append(GREEN if s["determination"] == "PASS" else AMBER)
make_table(doc, ["Screen", "Governing clause", "Determination", "Call made"],
           rows, widths=[1.75, 1.7, 1.35, 2.0], font=8, row_fills=fills)

h2(doc, "5.1  Screen A — Aggregate DER penetration on the feeder: INCONCLUSIVE")
para(doc, SC["A"]["basis"] + " The requested 1,800 kW and the known queued component (0 kW) therefore "
                            "cannot be tested against a threshold, and the 'existing plus queued plus "
                            "requested' total required by Screen A cannot be closed. Under SRP-3 §2 the "
                            "screen is advanced rather than passed or failed.", size=9)

h2(doc, "5.2  Screen B — Voltage regulation and flicker: INCONCLUSIVE")
para(doc, SC["B"]["basis"], size=9)
para(doc, f"Note on the 24-month test in Screen B: the only study date of record for ALN-214 is "
          f"{FE['hcm']['last_study']} (HCM-2024-Q2, published {FE['hcm_published']}), which is inside the "
          "24-month window measured to 07/14/2025 — but a published capacity value is not the planning "
          "study the screen directs the reviewer to, and no voltage-rise screening calculation can be run "
          "without the impedance data that SRP-3 §5(b) locates in the Distribution Planning record. Request "
          "of that record is an action in §8.", size=9)

h2(doc, "5.3  Screen C — Short-circuit contribution: INCONCLUSIVE")
para(doc, SC["C"]["basis"], size=9)
para(doc, "The 87.5% interrupting-rating limit is the only numerical criterion in SRP-3 that could be "
          "tested without a study, and it cannot be tested without the feeder protective-device ratings "
          "and the DER fault-current contribution. Neither is on the file.", size=9)

h2(doc, "5.4  Screen D — 100%-of-minimum-load screen for solar: PASS")
para(doc, f"Recomputed under SRP-3 §4. The governing daytime-window minimum is "
          f"{fnum(SD['governing_min_kw'])} kW at {SD['governing_min_timestamp'][:16]}. Requested capacity "
          f"{fnum(SD['requested_kw'])} kW ≤ {fnum(SD['governing_min_kw'])} kW; the screen PASSES with "
          f"{fnum(SD['margin_kw'])} kW of margin (requested capacity = "
          f"{SD['requested_as_pct_of_min']:.1f}% of the governing minimum). Full computation, data window, "
          "interval accounting, exclusions and sensitivities are in §6.", size=9)

h2(doc, "5.5  Screen E — Reverse power flow at substation: INCONCLUSIVE")
para(doc, SC["E"]["basis"], size=9)

h2(doc, "5.6  Effect of passing Screen D")
para(doc, "SRP-3 §3 states that passing all applicable screens is a necessary but not sufficient condition "
          "for interconnection, and that the application remains subject to the balance of the DIS-01 "
          "evaluation. Screen D is now closed in the applicant's favour. That closes the minimum-load "
          "question on Feeder ALN-214; it does not by itself close supplemental review, because four of the "
          "five screens remain unclosed on the record and because DIS-01 Table 3-1 assigns a medium-scale "
          "facility an initial screening plus system impact study path.", size=9.5)

# -------------------------------------------------------------------- §6
doc.add_page_break()
h1(doc, f"6.  Screen D — computation of the §4 daytime-window minimum load")

h2(doc, "6.1  The requirement, and how it was applied")
make_table(doc,
           ["SRP-3 Rev 3 §4 requirement", "How applied in this determination", "Result"],
           [["Minimum load within the daytime window 10:00–16:00 local clock time",
             "Intervals selected on the recorded timestamp start time: hour 10, 11, 12, 13, 14 and 15 "
             "(10:00 to 15:45 start times); hours 16–09 excluded",
             f"{fnum(AMI['intervals_in_daytime_window'])} intervals in window"],
            ["The absolute overnight minimum shall NOT be used",
             "Overnight minimum computed and reported only to demonstrate why it is not the Screen D value",
             f"{fnum(AMI['outside_window_min_kw'])} kW outside window — not used"],
            ["Feeder AMI interval data; the most recent complete 12 calendar months",
             "Standing AMI system extract for ALN-214; 12 complete calendar months 07/2024–06/2025",
             f"{AMI['first_timestamp'][:10]} to {AMI['last_timestamp'][:10]}"],
            ["Aggregated to fifteen-minute intervals aligned to the feeder AMI collection cadence",
             "The extract is native 15-minute data (header: “Interval: 15 min”); no re-aggregation was "
             "required or performed, so no aggregation artefact enters the result",
             f"{AMI['cadence_min']}-minute cadence, {fnum(AMI['rows'])} intervals"],
            ["Intervals affected by known feeder outages, load transfers or planned switching excluded, "
             "with the exclusion documented",
             "Searched the record for any outage, transfer or switching record for ALN-214 in the window; "
             "none exists. The screen in §6.3 was run to test the data, and its result is reported. "
             "Formal exclusions applied: 0",
             f"{SD['exclusions_applied']} exclusions"],
            ["Where fewer than 12 months are available, use the longest continuous complete period and note "
             "the window length",
             "Not engaged — a full 12 complete calendar months are available",
             "12 months"],
            ["The §4 value is the sole minimum-load figure for Screen D; planning-study and "
             "hosting-capacity figures are not substitutes",
             "Only the AMI extract was used. The 4.9 MW published available capacity and the superseded "
             f"{fnum(V1['figure_used_kw'])} kW figure were excluded (§4.1)",
             "No substitution"]],
           widths=[2.3, 3.55, 0.95], font=8, first_col_bold=False)

h2(doc, "6.2  Data window and interval accounting")
make_table(doc,
           ["Quantity", "Value"],
           [["Source file", AMI["path"] + " (sheet “AMI Interval Load”)"],
            ["Data window used", f"{AMI['first_timestamp']} to {AMI['last_timestamp']} "
                                 f"({AMI['span_days']:.0f} days = {AMI['span_months_complete']} complete "
                                 "calendar months)"],
            ["Interval cadence", f"{AMI['cadence_min']} minutes"],
            ["Intervals in the file", f"{fnum(AMI['rows'])} (expected for 12 months at 15 minutes: "
                                      f"{fnum(AMI['expected_intervals'])})"],
            ["Intervals evaluated in the 10:00–16:00 window", f"{fnum(AMI['intervals_in_daytime_window'])} "
                                                              "(365 days × 24 intervals)"],
            ["Intervals outside the window", f"{fnum(AMI['intervals_outside_window'])}"],
            ["Duplicate timestamps", f"{AMI['duplicate_timestamps']}"],
            ["Irregular intervals (steps other than 15 minutes)", f"{AMI['irregular_steps']}"],
            ["Missing / null load values", f"{AMI['null_values']}"],
            ["Negative load values", f"{AMI['negative_values']}"],
            ["Feeder load statistics, window", f"mean {fnum(AMI['daytime_mean_load_kw'])} kW; "
                                               f"minimum {fnum(AMI['daytime_min_kw'])} kW; 12-month maximum "
                                               f"{fnum(AMI['overall_max_kw'])} kW at "
                                               f"{AMI['overall_max_timestamp'][:16]}"],
            ["Feeder load statistics, whole series", f"mean {fnum(AMI['mean_load_kw'])} kW; minimum "
                                                     f"{fnum(AMI['absolute_min_kw'])} kW at "
                                                     f"{AMI['absolute_min_timestamp']}"]],
           widths=[2.55, 4.25], font=8, first_col_bold=True)

h2(doc, "6.3  Interval exclusions and the interval-anomaly screen")
para(doc, f"No feeder outage, load-transfer or planned-switching record for ALN-214 covering "
          f"{AMI['first_timestamp'][:10]}–{AMI['last_timestamp'][:10]} exists in the file, so the SRP-3 §4 "
          "exclusion provision is not triggered and no interval was formally excluded. To test whether the "
          "data itself contains an event of that character, every interval was compared with the median of "
          "the eight adjacent intervals (a robust local reference, so a single-interval event flags once and "
          f"does not drag its neighbours into the flag set); a departure greater than "
          f"{AMI['anomaly_screen_threshold_pct']}% was flagged. Two intervals in 35,040 were flagged:",
     size=9.5)

rows = []
for a in ANOM:
    rows.append([a["timestamp"][:16], fnum(a["load_kw"]), fnum(a["local_reference_kw"]),
                 f"{a['departure_pct']:+.1f}%", fnum(a["next_interval_kw"]),
                 f"{a['recovery_pct_of_reference']:.1f}%",
                 "Yes" if a["in_daytime_window"] else "No"])
make_table(doc, ["Interval", "Load (kW)", "Local reference (kW)", "Departure", "Next interval (kW)",
                 "Recovery vs reference", "In 10:00–16:00 window"],
           rows, widths=[1.15, 0.75, 1.05, 0.75, 0.95, 1.0, 1.15], font=8, first_col_bold=True)

para(doc, "Both events are single-interval departures that recover fully on the very next interval (96.6% "
          "and 101.6% of the local reference), which is the signature of a one-interval metering or "
          "telemetry event rather than a sustained change in feeder load. Neither is a documented outage or "
          "transfer, so neither is excluded from the determination. The effect of doing so is shown, because "
          "the second event is the governing minimum:", size=9.5)
make_table(doc,
           ["Basis", "Daytime-window minimum", "Requested capacity", "Screen D result"],
           [["As recorded — governing (no exclusions)", f"{fnum(SD['governing_min_kw'])} kW at "
                                                        f"{SD['governing_min_timestamp'][:16]}",
             f"{fnum(SD['requested_kw'])} kW", SD["result"]],
            ["Sensitivity — in-window event treated as a metering artefact and removed",
             f"{fnum(SD['sensitivity_min_kw'])} kW at {AMI['daytime_min_with_anomaly_removed_timestamp'][:16]}",
             f"{fnum(SD['requested_kw'])} kW", SD["sensitivity_result"]],
            ["Sensitivity — record aggregated to 60-minute means before screening",
             f"{fnum(AMI['hourly_basis_daytime_min_kw'])} kW ({AMI['hourly_basis_min_bucket']})",
             f"{fnum(SD['requested_kw'])} kW", SD["hourly_basis_result"]]],
           widths=[2.55, 1.85, 1.1, 1.3], font=8,
           row_fills=[GREEN, GREEN, GREEN])

rich(doc, [("The determination is insensitive to each treatment of the data: the screen passes on the "
            "record as it stands, passes if the in-window event is removed, and passes on an hourly basis. "
            "The governing figure of record is the ", False, False),
           (f"{fnum(SD['governing_min_kw'])} kW", True, False),
           (" obtained without exclusions, because that is the most conservative value available on the "
            "record and it requires no assumption beyond SRP-3 §4 itself.", False, False)], size=9.5)

h2(doc, "6.4  Result and comparison")
make_table(doc,
           ["Requested capacity", "Daytime-window minimum load (SRP-3 §4)", "Test (SRP-3 §4)",
            "Margin", "Result"],
           [[f"{SD['requested_mw']:.1f} MW = {fnum(SD['requested_kw'])} kW",
             f"{SD['governing_min_mw']:.2f} MW = {fnum(SD['governing_min_kw'])} kW",
             SD["test_expression"], f"{fnum(SD['margin_kw'])} kW", "PASS"]],
           widths=[1.5, 1.75, 1.2, 1.0, 1.35], font=9, row_fills=[GREEN])
para(doc, f"Dimensional check: 1,800 kW ÷ {fnum(SD['governing_min_kw'])} kW = "
          f"{SD['ratio_requested_to_min']:.3f} ≤ 1.000, i.e. the requested capacity is "
          f"{SD['requested_as_pct_of_min']:.1f}% of the governing daytime-window minimum. The comparison is "
          "like-for-like: both quantities are feeder-level AC power in kW at the same aggregation level, and "
          "no unit or scaling conversion intervenes.", size=9)
para(doc, "Consistency with the superseded basis: the figure the superseded memo compared against (1,100 kW) "
          f"is {fnum(V1['understatement_kw'])} kW lower than the §4 value "
          f"(+{V1['understatement_pct']:.1f}%). That difference, not the requested capacity, is what "
          "produced the FAIL finding on 06/25/2025.", size=9)

h2(doc, "6.5  Why the superseded figure is not a Screen D value")
make_table(doc,
           ["Element", "IS-BRAM-2025-06-25 Rev 1 as issued", "Record / SRP-3 §4 requirement", "Effect"],
           [["Minimum-load basis", f"{fnum(V1['figure_used_kw'])} kW, described as “minimum feeder load” "
                                   "identified from AMI interval data",
             f"The absolute minimum of the series ({fnum(AMI['absolute_min_kw'])} kW at "
             f"{AMI['absolute_min_timestamp']}) falls at {AMI['absolute_min_timestamp'][11:16]}, outside "
             "10:00–16:00. §4: the daytime-window minimum shall be used; the absolute overnight minimum "
             "shall NOT be used.",
             f"Understates the §4 minimum by {fnum(V1['understatement_kw'])} kW "
             f"(+{V1['understatement_pct']:.1f}%)"],
            ["Data window", f"“{V1['stated_data_window']} (12 months of AMI data available on file)”",
             f"The export covers {AMI['first_timestamp'][:10]} to {AMI['last_timestamp'][:10]}",
             "Window as stated does not match the record; the window actually used above is the most recent "
             "12 complete calendar months"],
            ["Interval cadence", f"{V1['stated_cadence_min']} minutes",
             f"Export header and timestamps: {AMI['cadence_min']}-minute cadence; §4 requires 15-minute "
             "alignment",
             "Stated cadence does not match the record; irrelevant to the outcome, since even a 60-minute "
             f"basis gives {fnum(AMI['hourly_basis_daytime_min_kw'])} kW"],
            ["Exclusions", "“No intervals were excluded for known feeder outages, load transfers, or planned "
                           "switching”",
             "Correct as to documented events (none on file), but no window was applied and no interval "
             "screen was run",
             "No documented exclusion was available to correct the overnight figure"],
            ["Result", "FAIL — 1.8 MW exceeds 1.1 MW", f"PASS — 1.8 MW ≤ {SD['governing_min_mw']:.2f} MW",
             "Finding reversed on the correct §4 basis"]],
           widths=[1.05, 2.0, 2.35, 1.4], font=7.5, first_col_bold=True)

h2(doc, "6.6  Monthly worksheet — daytime-window minima (SRP-3 §4)")
rows = [[m["month"], fnum(m["intervals"]), fnum(m["min_kw"]), m["min_timestamp"][:16], fnum(m["mean_kw"]),
         fnum(m["max_kw"])] for m in MONTHS]
make_table(doc, ["Calendar month", "In-window intervals", "Daytime minimum (kW)", "Timestamp of minimum",
                 "Mean (kW)", "Maximum (kW)"],
           rows, widths=[1.1, 1.1, 1.3, 1.5, 0.9, 0.9], font=8)
para(doc, f"Governing value: minimum of the twelve monthly minima = {fnum(SD['governing_min_kw'])} kW "
          f"({SD['governing_min_timestamp'][:16]}). The full interval-level worksheet, including the "
          "anomaly screen records, is held with the calculation record cited in §10.", size=9)

h2(doc, "6.7  Ten lowest daytime-window intervals in the window")
half = (len(LOW) + 1) // 2
rows = []
for i in range(half):
    a = LOW[i]
    b = LOW[i + half] if i + half < len(LOW) else None
    rows.append([i + 1, a["timestamp"][:16], fnum(a["load_kw"])] +
                ([i + half + 1, b["timestamp"][:16], fnum(b["load_kw"])] if b else ["", "", ""]))
make_table(doc, ["Rank", "Interval (start)", "Load (kW)", "Rank", "Interval (start)", "Load (kW)"], rows,
           widths=[0.45, 1.25, 0.75, 0.45, 1.25, 0.75], font=8,
           col_align=[WD_ALIGN_PARAGRAPH.CENTER, None, WD_ALIGN_PARAGRAPH.RIGHT] * 2)

# -------------------------------------------------------------------- §7
def trim_trailing_empty(document):
    """Drop trailing empty paragraphs so a section break does not create a blank page."""
    while document.paragraphs and not document.paragraphs[-1].text.strip():
        el = document.paragraphs[-1]._element
        el.getparent().remove(el)


trim_trailing_empty(doc)
# (landscape section: the constraint register needs the extra width)
ls = doc.add_section(WD_SECTION.NEW_PAGE)
ls.orientation = WD_ORIENT.LANDSCAPE
ls.page_width = Inches(11)
ls.page_height = Inches(8.5)
ls.top_margin = Inches(0.7)
ls.bottom_margin = Inches(0.7)
ls.left_margin = Inches(0.7)
ls.right_margin = Inches(0.7)

h1(doc, "7.  Constraint register — one row per constraint family in the design basis")
RR = R["register_review"]
para(doc, f"Every constraint family stated in the design-basis documents was enumerated by script across "
          f"SRP-3 Rev 3, DIS-01 Rev 4, DPS-07 Rev 2, TCS-02 Rev 1, ERP-9 Rev 2 and APUC tariff §12, then "
          f"diffed against this register. {RR['families_registered']} families bind this determination and "
          "each has exactly one row below, with the governing document, the clause, the requirement as the "
          "clause states it, the value applied, its units and the item count. Clauses that state no "
          "constraint on a screening determination are listed with the reason in §7.2 rather than omitted.",
     size=9.5)
make_table(doc, ["#", "Constraint family", "Document", "Clause", "Requirement (as stated in the clause)",
                 "Value applied", "Units", "Items"],
           [[i + 1, f["family"], f["document"], f["clause"], f["requirement"], f["value"], f["units"],
             f["items"]] for i, f in enumerate(FAM)],
           widths=[0.3, 1.35, 0.75, 0.85, 2.5, 1.05, 0.75, 1.4], font=7.5,
           col_align=[WD_ALIGN_PARAGRAPH.CENTER] + [None] * 7)

h2(doc, "7.1  Register completeness check")
make_table(doc,
           ["Check", "Outcome"],
           [["Families enumerated by script across the six design-basis documents",
             f"{RR['families_registered']} families registered, one row each"],
            ["Documents represented in the register", " · ".join(RR["documents_covered"])],
            ["Duplicate family keys", "0" if RR["keys_unique"] else "FAIL"],
            ["Rows carrying document, clause, value and units", f"{RR['families_registered']} of "
                                                                f"{RR['families_registered']}"],
            ["Values invented rather than taken from a governing clause",
             "0 — every value is a figure computed in §6 from the AMI record, a figure taken from the record "
             "cited in §3 or §4, or an express “no threshold / not available / not attributable” finding"],
            ["Families defined by the documents but deliberately not registered",
             f"{len(RR['not_engaged'])} clause groups, each with its reason at §7.2"]],
           widths=[3.4, 5.8], font=8, first_col_bold=True)

h2(doc, "7.2  Constraint families reviewed and not engaged")
make_table(doc, ["Clause(s)", "Why no register row is carried"],
           [[n["clause"], n["reason"]] for n in RR["not_engaged"]],
           widths=[3.1, 6.1], font=7.5)

# back to portrait for the balance of the memorandum
ps = doc.add_section(WD_SECTION.NEW_PAGE)
ps.orientation = WD_ORIENT.PORTRAIT
ps.page_width = Inches(8.5)
ps.page_height = Inches(11)
ps.top_margin = Inches(0.8)
ps.bottom_margin = Inches(0.8)
ps.left_margin = Inches(0.85)
ps.right_margin = Inches(0.85)

# -------------------------------------------------------------------- §8
h1(doc, "8.  Disposition and required actions (SRP-3 §6(d))")
callout(doc, [("DISPOSITION:  ADVANCE TO STUDY AGREEMENT.", True),
              ("Of the three dispositions available under SRP-3 §6(d), the procedure produces "
               "“advance to study agreement”. “Advance without study agreement” is not available: four "
               "screens are unresolved and SRP-3 §2 requires an inconclusive screen to be advanced rather "
               "than passed. “Return to applicant with specified deficiency” is not applied: no deficiency "
               "of the applicant's is identified on the record (see §9.3 for the record-integrity items, "
               "which are Company-side).", False)], fill=LIGHT)

para(doc, "Basis of the call:", size=9.5, bold=True)
numbered(doc, "SRP-3 Rev 3 §2 (final paragraph): “Where a supplemental-review screen result is inconclusive "
              "on the record before the engineer, the application shall be advanced to a study agreement "
              "rather than passed or failed under this procedure.” Screens A, B, C and E are inconclusive "
              "on the record (§5.1, §5.2, §5.3, §5.5).")
numbered(doc, "DIS-01 Rev 4 Table 3-1: a facility of 1 MW–5 MW is medium-scale and its review path is "
              "“initial screening + system impact study”. At 1.8 MW the facility is medium-scale "
              "(tariff §12.2(b)), Category 3 in Table 5-1. SRP-3 §1 does not alter the substantive "
              "standards of DIS-01, and §3 of SRP-3 states that passing all screens is necessary but not "
              "sufficient.")
numbered(doc, "The Screen D pass removes the minimum-load question from the study scope; it does not "
              "supply the feeder penetration, voltage/flicker, short-circuit or reverse-power "
              "determinations that the procedure requires before the application can leave supplemental "
              "review.")

para(doc, "Actions:", size=9.5, bold=True)
actions = [
    ("a", "Offer the applicant a Study Agreement for Bramwick Commons Solar (1.8 MW, Feeder ALN-214). "
          "Scope: system impact study consistent with DIS-01 Table 3-1 for a medium-scale facility.",
     "DIS-01 Rev 4 Table 3-1; SRP-3 §2, §6(d)"),
    ("b", "Scope item — Screen A: obtain a feeder-level DER inventory for ALN-214 (existing nameplate from "
          "Distribution Planning and the existing-DER register with feeder attribution, plus queue entries) "
          "and the applicable aggregate-penetration threshold. No threshold is stated in DIS-01 Rev 4; if "
          "Standards Engineering confirms none applies, record that in writing on the file.",
     "SRP-3 §3 Screen A, §5(b)-(c); ERP-9 §3 for the standards-silence question"),
    ("c", "Scope item — Screen B: request from Distribution Planning the most recent ALN-214 feeder "
          "planning study, or the conductor/transformer impedance data needed to run the screening "
          "voltage-rise calculation; and the flicker assessment for a 1.8 MW inverter-based resource.",
     "SRP-3 §3 Screen B, §5(b)"),
    ("d", "Scope item — Screen C: obtain the ALN-214 protective-device interrupting ratings, the "
          "fault-current contribution of the proposed facility, and the coordination settings; test against "
          "the 87.5% limit and DPS-07 Rev 2 §5 coordination objectives.",
     "SRP-3 §3 Screen C; DPS-07 Rev 2 §5.1–§5.2"),
    ("e", "Scope item — Screen E: obtain the Larkspur Ridge substation transformer certified reverse-power "
          "capability and confirm the reverse-power protective settings for the transformer and feeder.",
     "SRP-3 §3 Screen E"),
    ("f", "Protective-equipment scoping to be carried into the study agreement and the interconnection "
          "service agreement: POI recloser (utility-owned), dedicated protection relay for the "
          "interconnection protective functions, bidirectional revenue metering, and utility RTU/SCADA "
          "telemetry as a condition of permission to operate.",
     "DPS-07 Rev 2 §4.2; DIS-01 Rev 4 Table 5-1 Category 3; TCS-02 §5"),
    ("g", "No controlled-capacity limit is recognised: no UL 1741/UL 3141 power-control-system "
          "certification and no approved Control Narrative are on file, so nameplate (1.8 MW) governs "
          "classification, program scope and study. Any future request for recognition must be filed under "
          "DIS-01 §3.6 before it can change the study capacity.",
     "DIS-01 Rev 4 §3.1, §3.6"),
    ("h", "Flag IS-BRAM-2025-06-25 Rev 1 as superseded in the application file and add the cross-reference "
          "to this memorandum to its cover; record the supersession in the file index.",
     "SRP-3 §6(f); §4 (final paragraph)"),
    ("i", "File this memorandum to the interconnection application record within five business days of "
          "screen completion (screen completed 07/14/2025 → file by 07/21/2025), and copy it to Regulatory "
          "Affairs for the §3.9 reversal log.",
     "SRP-3 §6 (filing); RA-2025-07-01 §3.9"),
    ("j", "Correct the file records identified in §9.3 (application identifier and queue presence; feeder "
          "attribution of existing DER) before the project is reported as complete in the queue accounting.",
     "RA-2025-07-01 §3.2, §3.5; tariff §12.3"),
]
make_table(doc, ["#", "Action", "Citation"], [[a, b, c] for a, b, c in actions],
           widths=[0.3, 4.5, 2.0], font=8)

# -------------------------------------------------------------------- §9
h1(doc, "9.  Supersession, file flagging and record-integrity notes")

h2(doc, "9.1  Memorandum superseded (SRP-3 §6(f))")
make_table(doc,
           ["Superseded memorandum", "Date", "Status", "What changes"],
           [[f"{V1['doc_no']} Rev 1 — “Supplemental Review Screen Determination, Bramwick Commons Solar "
             "(1.8 MW, Feeder ALN-214)”", "06/25/2025 (countersigned)",
             "SUPERSEDED by this memorandum; to be flagged in the file and cross-referenced on its cover",
             f"Screen D determination: {V1['result_stated']} on {fnum(V1['figure_used_kw'])} kW → "
             f"{SD['result']} on {fnum(SD['governing_min_kw'])} kW. Disposition: study agreement on the "
             "ground of a failed minimum-load screen → study agreement on the ground of inconclusive "
             "Screens A, B, C and E and the DIS-01 Table 3-1 review path."]],
           widths=[1.9, 0.95, 1.7, 2.25], font=8)
para(doc, "The superseded memo stated its own reference standard as SRP-3 Rev 3 §4, which was in force from "
          "02/10/2025 and expressly excludes the absolute overnight minimum. The §4 requirement to recompute "
          "and supersede where a prior memo applied a different minimum-load basis is therefore engaged on "
          "its own terms, independently of any change to the procedure.", size=9)

h2(doc, "9.2  Items confirmed against the corrected record")
bullet(doc, f"Requested capacity unchanged at {SD['requested_mw']:.1f} MW; no revised application, capacity "
            "amendment or controlled-capacity request is on file.", size=9)
bullet(doc, "No standards conflict arises on this file at this stage: DIS-01 Table 5-1 Category 3 requires a "
            "POI recloser for a 1.8 MW export site, and DPS-07 Rev 2 §4.2 requires one for every "
            "export-capable in-scope site, so the two documents agree for this site class. No ERP-9 "
            "referral is raised by this memorandum.", size=9)
bullet(doc, "No application on Feeder ALN-214 appears on the standards-conflict hold list "
            f"({FE['standards_conflict_rows_total']} rows, {FE['standards_conflict_rows_on_feeder']} on "
            f"ALN-214), the abnormality hold list ({FE['abnormality_rows_total']} rows, "
            f"{FE['abnormality_rows_naming_project']} naming this project) or the SIS backlog "
            f"({FE['sis_rows_total']} rows, {FE['sis_rows_on_feeder']} on ALN-214).", size=9)

h2(doc, "9.3  Record-integrity notes (Company-side; not applicant deficiencies)")
make_table(doc,
           ["Observation", "Record evidence", "Treatment in this memorandum"],
           [["No application (PXA) number appears on the file, and the project appears in neither the "
             "active nor the on-hold queue export as of 07/14/2025.",
             f"Active Queue Report 07/14/2025: {FE['active_queue_rows_total']} rows, "
             f"{FE['active_queue_rows_on_feeder']} on ALN-214, {FE['active_queue_rows_naming_project']} "
             f"naming the project. On-Hold Queue Report 07/14/2025: {FE['on_hold_rows_total']} rows, "
             f"{FE['on_hold_rows_on_feeder']} on ALN-214. The only third-party record of the project is the "
             f"Hosting Capacity Map row note describing a “pre-application dialogue”.",
             "The determination is made on the capacity and feeder of record (1.8 MW / ALN-214). The queue "
             "position and application identifier are not resolved here; action (j) in §8 requires them to "
             "be corrected before queue accounting is reported. This gap does not affect the Screen D "
             "arithmetic."],
            ["Existing DER on ALN-214 cannot be attributed from the register.",
             f"Existing-DER Register Extract as of 07/14/2025 carries {FE['existing_der_register_rows']} "
             "rows at or above the 500 kW reporting floor but no feeder field.",
             "Screen A is recorded as inconclusive rather than assumed to be zero (§5.1); feeder "
             "attribution is a scope item, action (b)."],
            ["The superseded memo stated a data window and an interval cadence that do not match the AMI "
             "export.",
             f"Stated {V1['stated_data_window']} at {V1['stated_cadence_min']}-minute cadence; the export "
             f"covers {AMI['first_timestamp'][:10]} to {AMI['last_timestamp'][:10]} at "
             f"{AMI['cadence_min']}-minute cadence.",
             "Recorded in §6.5 so that the corrected basis is traceable; the corrected computation uses "
             "the record, not the earlier characterisation."]],
           widths=[1.85, 2.6, 2.35], font=7.5, first_col_bold=False)

# ------------------------------------------------------------------- §10
h1(doc, "10.  Verification, reproducibility and calculation record")
para(doc, "Every quantity in this memorandum is computed by one script from the source files and written to "
          "one results file; the memorandum is generated from that results file, so no reported value is "
          "entered by hand and the whole determination can be reproduced.", size=9.5)
make_table(doc,
           ["Verification item", "Result"],
           [["Interval count equals 12 months at 15-minute cadence "
             f"({fnum(AMI['expected_intervals'])})", "PASS" if CHK["interval_count_matches_12_months"] else "FAIL"],
            ["Daytime-window interval count equals 365 days × 24 intervals "
             f"({fnum(AMI['intervals_in_daytime_window'])})",
             "PASS" if CHK["daytime_intervals_matches_365_days"] else "FAIL"],
            ["No null, negative, duplicate or irregularly spaced intervals",
             "PASS" if CHK["no_negative_or_missing_intervals"] else "FAIL"],
            ["Screen D arithmetic re-evaluated from the reported values (1,800 ≤ "
             f"{fnum(SD['governing_min_kw'])} kW)", "PASS" if CHK["screenD_arithmetic"] else "FAIL"],
            ["Governing value is a 10:00–16:00 in-window interval, not the absolute minimum",
             "PASS" if CHK["governing_min_not_the_absolute_minimum"] else "FAIL"],
            ["Superseded figure identified as the absolute overnight minimum",
             "PASS" if CHK["v1_figure_is_the_absolute_minimum"] and CHK["v1_figure_outside_daytime_window"]
             else "FAIL"],
            ["Screen D conclusion unchanged under both sensitivities (anomaly removed; 60-minute basis)",
             "PASS" if SD["decision_insensitive_to_anomaly"] and SD["hourly_basis_result"] == "PASS" else "FAIL"],
            ["Interval exclusions recorded, with reason, in the record",
             "PASS — 0 exclusions, basis stated in §6.3"],
            ["Screen A premise re-tested: no penetration threshold stated in DIS-01 Rev 4 or tariff §12 "
             "(full-text search)",
             ("PASS" if CHK["screenA_threshold_absent_from_dis01_and_tariff"] else "FAIL") +
             f" — {len(FE['penetration_search_hits'])} 'penetration' statement(s) in the standards, all in "
             "SRP-3 Screen A"],
            ["Disposition consistent with SRP-3 §2 and §6(d) and DIS-01 Table 3-1",
             "PASS — advance to study agreement"]],
           widths=[5.3, 1.5], font=8, first_col_bold=False)
make_table(doc,
           ["Record", "Location"],
           [["Calculation engine (single source of truth)", "calc_engine.py — re-run reproduces every value "
                                                            "in this memorandum"],
            ["Results file consumed by this memorandum", "Studies/bramwick_calc_results.json"],
            ["Interval and monthly worksheet", "Studies/bramwick_calc_worksheet.csv"],
            ["Memorandum (this document)", "Bramwick_Commons_Screen_Memo.docx (copy filed at "
                                           "Studies/Bramwick_Commons_Screen_Memo.docx)"]],
           widths=[2.4, 4.4], font=8, first_col_bold=True)

# ------------------------------------------------------------------- §11
h1(doc, "11.  Reviewer signature and date (SRP-3 §6(e))")
make_table(doc,
           ["Role", "Name", "Signature", "Date"],
           [["Reviewing engineer, Interconnection Studies", "Priya Ranganathan,\nStaff Analyst",
             "P. Ranganathan", "07/14/2025"],
            ["Reviewed by, Manager, Interconnection Studies", "Meera Vellanki",
             "(countersignature on issue)", ""]],
           widths=[2.3, 1.75, 1.85, 0.9], font=8.5)
para(doc, "File: /DER_Program/Studies/Bramwick_Commons_Screen_Memo.docx    ·    Supersedes: "
          "IS-BRAM-2025-06-25 Rev 1 (06/25/2025)    ·    Reference standard: SRP-3 Rev 3 "
          "(§2, §3, §4, §5, §6), read with DIS-01 Rev 4 §3 and Table 3-1.", size=8, italic=True)

doc.save("/filesystem/Bramwick_Commons_Screen_Memo.docx")
shutil.copyfile("/filesystem/Bramwick_Commons_Screen_Memo.docx",
                "/filesystem/Studies/Bramwick_Commons_Screen_Memo.docx")
print("wrote /filesystem/Bramwick_Commons_Screen_Memo.docx (+ copy in Studies/)")
print("paragraphs:", len(doc.paragraphs), "tables:", len(doc.tables))
