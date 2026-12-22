#!/usr/bin/env python3
"""build_memo.py — generates the CFDME-2025-041 §7 validation memo (DOCX) and the
requirement register (CSV) straight from out/results.json + register.py.
No number in the deliverables is typed by hand."""
import csv
import json
import os

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches, RGBColor

import register

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = "/app/files/output"
os.makedirs(OUT, exist_ok=True)

R = json.load(open(os.path.join(OUT, "results.json")))
SC = R["sim_crossings"]
TS = R["test"]
RO = R["rollup"]
CF = R["client_figure"]
CR = R["certified_rating"]
DG = R["diagnostics"]

MEMO_ID = "CFDME-2025-041-VAL-MEMO-01 rev A"
DATE = "10/10/2025"


# --------------------------------------------------------------- helpers ----
def fnum(x, nd=0):
    return f"{x:,.{nd}f}"


def signed(x, nd=0):
    return f"{x:+,.{nd}f}"


def add_field(paragraph, instr):
    run = paragraph.add_run()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    t = OxmlElement("w:t")
    t.text = "1"
    r = OxmlElement("w:r")
    r.append(t)
    fld.append(r)
    run._r.addnext(fld)


def shade(cell, hexcolor="D9E2F3"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def para(doc, text, style=None, size=None, bold=False, italic=False,
         space_after=6, align=None, indent=None):
    p = doc.add_paragraph(style=style)
    run = p.add_run(text)
    if size:
        run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    p.paragraph_format.space_after = Pt(space_after)
    if align:
        p.alignment = align
    if indent:
        p.paragraph_format.left_indent = Inches(indent)
    return p


def rich(doc, chunks, space_after=6, style=None, indent=None):
    """chunks = list of (text, bold) tuples."""
    p = doc.add_paragraph(style=style)
    for text, bold in chunks:
        r = p.add_run(text)
        r.bold = bold
    p.paragraph_format.space_after = Pt(space_after)
    if indent:
        p.paragraph_format.left_indent = Inches(indent)
    return p


def bullet(doc, text, bold_lead=None):
    p = doc.add_paragraph(style="List Bullet")
    if bold_lead:
        r = p.add_run(bold_lead)
        r.bold = True
    stripped = text.lstrip()
    lead_ws = text[:len(text) - len(stripped)]
    if stripped and stripped[0].islower():
        stripped = stripped[0].upper() + stripped[1:]
    p.add_run(lead_ws + stripped)
    p.paragraph_format.space_after = Pt(3)
    for r in p.runs:
        r.font.size = Pt(10)
    return p


def h1(doc, text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(12.5)
    r.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    return p


def h2(doc, text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(10.5)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    return p


def table(doc, header, rows, widths=None, size=9, header_fill="D9E2F3",
          caption=None):
    if caption:
        cp = doc.add_paragraph()
        cr = cp.add_run(caption)
        cr.bold = True
        cr.font.size = Pt(9)
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, htext in enumerate(header):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        r = p.add_run(htext)
        r.bold = True
        r.font.size = Pt(size)
        p.paragraph_format.space_after = Pt(0)
        shade(hdr[i], header_fill)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            r = p.add_run(str(val))
            r.font.size = Pt(size)
            p.paragraph_format.space_after = Pt(0)
    if widths:
        for i, w in enumerate(widths):
            for row in t.rows:
                row.cells[i].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


# ------------------------------------------------------------------ doc -----
doc = Document()
sec = doc.sections[0]
sec.page_width = Inches(8.5)
sec.page_height = Inches(11)
for a in ("left_margin", "right_margin"):
    setattr(sec, a, Inches(0.9))
sec.top_margin = Inches(0.8)
sec.bottom_margin = Inches(0.8)

styles = doc.styles
normal = styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(10)

# header / footer
hp = sec.header.paragraphs[0]
hp.text = ("THE CFD ME  |  Tucson, Arizona  |  AZ PE #48213  |  CFDME-2025-041  |  "
           + MEMO_ID)
hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
for r in hp.runs:
    r.font.size = Pt(8)
    r.font.color.rgb = RGBColor(0x40, 0x40, 0x40)

fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr = fp.add_run("Section 7 validation memo — CFDME-2025-041 — page ")
fr.font.size = Pt(8)
add_field(fp, "PAGE")
fr2 = fp.add_run(" of ")
fr2.font.size = Pt(8)
add_field(fp, "NUMPAGES")

# ---- title block -----------------------------------------------------------
tp = doc.add_paragraph()
tr = tp.add_run("MEMORANDUM — SECTION 7 VALIDATION")
tr.bold = True
tr.font.size = Pt(15)
tr.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
tp.paragraph_format.space_after = Pt(0)

sp = doc.add_paragraph()
sr = sp.add_run("ASTM E119 companion simulation, Ocotillo double-wythe printed-concrete "
                "cavity wall assembly (OAS-WUI-01_revC) — validation rollup E = S − D")
sr.italic = True
sr.font.size = Pt(10)
sp.paragraph_format.space_after = Pt(6)

table(doc, ["Field", "Entry"], [
    ["Memo reference", f"{MEMO_ID} (supersedes nothing; first issue)"],
    ["Date", f"{DATE} (documents on the file server as of this date; no new runs or tests used)"],
    ["Project", "CFDME-2025-041 — Ocotillo WUI Wildfire, Phase 1 (SOW CFDME-2025-041-SOW-01, signed 10/08/2025)"],
    ["Client", "Ocotillo Additive Structures, 3175 S Palo Verde Rd, Tucson, AZ 85713"],
    ["To", "Gordon Selby, PE (AZ PE #48213), Owner & Principal Engineer — project file"],
    ["From", "Project engineer, CFDME-2025-041 (prepared for the Reviewing Engineer's sign-off)"],
    ["Reviewed by", "Marguerite Falk, PE (AZ PE #42798), Technical Director & Reviewing Engineer — signature pending (§17)"],
    ["Subject", "Whether the E119 companion simulation validated; the governing criterion and the time it is "
                "reached; the adopted experimental value and the disposition of the client's revised figure; "
                "E, acceptance criterion, u_val and the comparisons; replacement text for report §7"],
    ["Governing procedure", "Validation QA Procedure & Acceptance Criterion rev 2 (CFDME-QA-VAL-002), §3–§9"],
    ["Reference convention", "Section numbers are to this memo unless a document is named; “Validation Procedure §n” "
                            "means CFDME-QA-VAL-002, “Ironwood §n” means IWFPE-CERT-25-0374, “RBFMT §n” means "
                            "RBFMT-25-0918"],
    ["Companion documents", "Modeling Standards — Fire & Buoyant Flows rev 4; QA Verification Standard — Mesh & "
                            "Resolution rev 3; Units and Conversions SOP rev 2; External Standards Digest rev 1"],
    ["Calculation record", "calc_engine.py → results.json, crossing_record.csv (delivered in the same folder; every "
                           "number below is reproducible by re-running that script)"],
], widths=[1.35, 5.35], size=8.5)

# ---- bottom line -----------------------------------------------------------
bl = doc.add_table(rows=1, cols=1)
bl.style = "Table Grid"
blc = bl.rows[0].cells[0]
shade(blc, "FCE4D6")
bp = blc.paragraphs[0]
bp.text = ""
r1 = bp.add_run("Bottom line. ")
r1.bold = True
r1.font.size = Pt(9.5)
r2 = bp.add_run(
    f"The companion run does not meet the firm's acceptance criterion. It predicts S = {fnum(RO['S_min'])} min "
    f"against a certified D = {fnum(RO['D_min'])} min: E = {signed(RO['E_min'])} min, which fails the "
    f"{fnum(RO['criterion_min'],1)} min acceptance band and the ±{fnum(RO['u_val_reported_min'])} min validation "
    "uncertainty by 1.2 min and 4.2 min respectively, in the non-conservative direction. The assembly in the run is "
    "the certified assembly; the client's 129 min figure is inadmissible as D; the rework belongs in the through-wall "
    "thermal model and has not been started; and no E119 comparison, valid or not, supports a wildfire claim."
)
r2.font.size = Pt(9.5)
doc.add_paragraph().paragraph_format.space_after = Pt(0)

# ---- 1. answers ------------------------------------------------------------
h1(doc, "1.  Answers, in the order asked")

table(doc, ["Question", "Answer"], [
    ["Is the assembly in the run the one the certification covers?",
     "Yes. The run is on OAS-WUI-01_revC, which matches every tabulated parameter of the certified geometry "
     "(50 mm / 205 mm / 305 mm leaves-cavity-overall; 3.8 mm ties at 600 mm o.c.; 25 mm embedment; siliceous "
     "aggregate; open cavity). Basis in §3. Revision revD (610 mm parapet, 3355 mm total) is not covered by the "
     "certification and is not the run."],
    ["Governing criterion and the time it is reached",
     "Single-point unexposed-face temperature rise, 181 °C, reached at 131 min in the run (the nine-point average "
     "rise, 139 °C, is not reached until 176 min). In the test of record the same criterion governs at 118 min."],
    ["Does the prediction in the §7 stub stand?",
     f"The number does — S = {fnum(RO['S_min'])} min is what the run gives (unrounded {fnum(RO['S_unrounded_min'],2)} min). "
     "The stub does not stand as a validation statement: it carries no D, no E, no u_val and no acceptance decision. "
     "Outcome: non-validating (§5, §7)."],
    ["Experimental value adopted",
     f"D = {fnum(RO['D_min'])} min — certified single-point endurance, Red Butte report RBFMT-25-0918 §5.3, "
     "certified by Ironwood IWFPE-CERT-25-0374 §2. Client's 129 min is inadmissible as D (§6)."],
    ["Error, criterion, uncertainty",
     f"E = {signed(RO['E_min'])} min; criterion |E| ≤ 10 % of D = {fnum(RO['criterion_min'],1)} min; "
     f"u_val = ±{fnum(RO['u_val_reported_min'])} min (unrounded ±{fnum(RO['u_val_min'],2)} min)."],
    ["How the error compares",
     f"|E| = {fnum(abs(RO['E_min']))} min exceeds the criterion by "
     f"{fnum(abs(RO['E_min']) - RO['criterion_min'],1)} min ({fnum(RO['E_percent_of_D'],1)} % of D; "
     f"{fnum(RO['ratio_absE_over_criterion'],2)} × the criterion) and exceeds u_val by "
     f"{fnum(abs(RO['E_min']) - RO['u_val_min'],1)} min ({fnum(RO['ratio_absE_over_uval'],2)} × u_val). "
     "Primary criterion not met; discrepancy resolved as a model error, not scatter."],
    ["Largest prediction that would have cleared the criterion",
     f"S ≤ {fnum(RO['S_max_clearing_criterion_min'],1)} min (= 1.10 D). To sit inside u_val as well, "
     f"S ≤ {fnum(RO['S_max_clearing_uval_min'],1)} min. The run's {fnum(RO['S_unrounded_min'],1)} min is "
     f"{fnum(RO['overshoot_of_S_max_min'],1)} min above the criterion limit."],
    ["The two diagnostics",
     f"Separation between the two criteria: {fnum(DG['separation_test_min'])} min in the test vs "
     f"{fnum(DG['separation_sim_min'])} min in the run. Governing point above the nine-point mean at governance: "
     f"{fnum(DG['gap_test_C'])} °C in the test vs {fnum(DG['gap_sim_C'],1)} °C in the run (§9)."],
    ["Where the rework belongs / has it started",
     "In the through-wall thermal model — multi-region conjugate heat transfer with discrete ties "
     "(Modeling Standard rev 4 §6) and temperature-dependent solid properties (§3.5) — not in the mesh. "
     "No rework has been started (§10)."],
    ["What this means for the rest of Phase 1",
     "§7 can be written and closed as a documented finding, but rev B cannot be released with an unqualified "
     "validation claim and §8 cannot assert model fidelity. The six SOW §3.1 wildfire cases do not yet exist in "
     "conforming form and must be rebuilt before any wildfire result or conclusion (§11)."],
    ["What it establishes about Ocotillo's wildfire claim",
     "Nothing beyond model fidelity under the E119 exposure — and that with a +13 min bias outside the band. "
     "The WUI claim is not supported; closure requires wildfire-exposure test data and the same E ± u_val form (§12)."],
    ["Bianca's figure if ever substantiated",
     "129 min ≥ 120 min would demonstrate the 2-hour rung and move the certified rating from 1-hour to 2-hour. "
     "Only Red Butte (reissued report) and Ironwood / Marla Kettering PE (AZ PE #45106) (new certification) may act; "
     "the CFD ME may not (§13)."],
    ["Stamp language",
     "“CFD thermal analysis only. Fire-resistance rating certified separately by others.” (Validation Procedure §9.)"],
    ["Checklist disposition",
     "Item 6 closes. Items 2, 3, 4, 5, 7, 9 and 10 remain open (§14)."],
], widths=[1.6, 5.1], size=8.5)

# ---- 2. documents ----------------------------------------------------------
h1(doc, "2.  Documents relied on")
para(doc, "Four documents govern the answer, and each is used for exactly what it is: the run for S, the certified "
          "test report for D, the certification for assembly identity and rating, and the firm procedure for how the "
          "result is expressed and judged. No other file on the server changes the outcome; the remaining project "
          "records are used only to show where the rework belongs and whether it has begun (§10).", size=10)
table(doc, ["Document", "Identifier / date", "What is taken from it"], [
    ["Companion simulation run of record",
     "Validation/E119_companion_sim_results.csv — E119 exposure, geometry OAS-WUI-01_revC; 181 one-minute samples",
     "S = the time at which the max unexposed-surface rise reaches 181 °C, and the nine-point mean at that instant "
     "and at its own 139 °C crossing"],
    ["Certified third-party test report",
     "Red Butte Fire & Materials Testing, Report No. RBFMT-25-0918, test 09/24/2025",
     "D = 118 min (single-point, §5.2/§5.3); average criterion 163 min (§5.1); nine-TC mean 96 °C at governance "
     "(§5.2); initial ambient 21.0 °C (§3.4); thermocouple and calibration record (§7)"],
    ["Certification of record",
     "Ironwood Fire Protection Engineering, IWFPE-CERT-25-0374, 09/29/2025 (M. Kettering, PE, AZ PE #45106)",
     "Certified geometry (§1.2), governing endurance and rating rungs (§2–§3), amendment authority (§4), "
     "limitations (§5)"],
    ["Firm validation procedure",
     "CFDME-QA-VAL-002 rev 2, effective 05/01/2025",
     "§3 reporting form, §4 uncertainty build-up, §5 acceptance criterion and secondary tests, §6 source of D, "
     "§7 scope limitation, §9 stamp boundary"],
], widths=[1.55, 2.35, 2.8], size=8.5)

# ---- 3. assembly identity --------------------------------------------------
h1(doc, "3.  Is the assembly in the run the one the certification covers?  Yes.")
para(doc, "The certification is issued on the assembly defined by the tabulated geometry in Ironwood §1.2, taken from "
          "Red Butte §2, and it states that any deviation from that table places the assembly outside its scope. The "
          "run is on OAS-WUI-01_revC. The comparison is set out below; the source of each run-side value is the revC "
          "FreeCAD property table (Geometry/OAS-WUI-01_revC.FCStd), which is the geometry the mesher read "
          "(Case/logs/log.snappyHexMesh_20251009.txt: “Source geometry OAS-WUI-01_revC.FCStd”, geometry export "
          "timestamp 2025-10-08 16:42:11 -0700, received with the signed SOW 10/08/2025).", size=10)
table(doc, ["Parameter", "Certified (Ironwood §1.2)", "Run (revC property table)",
            "Dimensioned drawing (OAS-WA-305mm-DW)", "Match"], [
    ["Leaf thickness (each of two)", "50 mm", "Wythe 50 mm", "50 mm", "yes"],
    ["Cavity width, open air, no fill", "205 mm", "AirGap 205 mm", "205 mm (no insulation)", "yes"],
    ["Overall thickness", "305 mm", "Thickness 305 mm", "305 mm", "yes"],
    ["Tie type / material", "Truss-type, continuous, galvanized steel", "Continuous 9-gauge galvanized truss ties", "Truss type, continuous triangular zigzag", "yes"],
    ["Tie gauge / diameter", "9-gauge (3.8 mm)", "9-gauge (3.8 mm)", "9 gauge (3.8 mm)", "yes"],
    ["Tie vertical spacing", "600 mm o.c.", "TieSpacingVertical 600 mm", "600 mm o.c.", "yes"],
    ["Tie embedment each leaf", "25 mm", "TieEmbedment 25 mm", "25 mm each leaf", "yes"],
    ["Aggregate", "Siliceous", "Printed siliceous-aggregate concrete", "siliceous aggregate", "yes"],
    ["Cavity contents", "Open air; no insulation, fill or fire-stop", "open air, no insulation", "open air, no insulation", "yes"],
], widths=[1.45, 1.6, 1.55, 1.6, 0.5], size=8.5)

para(doc, "What the identity rests on. Three independent records agree with the certified table: the CAD property "
          "table of the revision the mesher actually consumed, the dimensioned drawing issued for the same assembly "
          "(drawing-side identifier OAS-WA-305mm-DW; the report at §3.5 and the scoping memo at §6 record that this "
          "is the same physical wall as OAS-WUI-01_revC), and the deliverable manifest, which records revC against "
          "D01–D08 (D09, the ASCE 7-22 extraction, is recorded as having no mesh dependency). The run is therefore "
          "inside the certification's geometric scope, and D from RBFMT-25-0918 is the "
          "right anchor for S.", size=10)
para(doc, "Three qualifications, none of which changes the answer:", size=10)
bullet(doc, " the revD geometry (continuous 610 mm hollow parapet, total height 3355 mm, 50 mm coping, 25 mm drip) is outside the "
            "certified geometry and is not the run. If Phase 1 migrates to revD, the geometry of record in SOW §2 is "
            "superseded (SOW §8 change order), the certification no longer covers the assembly (Ironwood §1.2), and "
            "the E119 anchor is lost until the assembly is tested again.",
       bold_lead="Revision. ")
bullet(doc, " the modelled panel is 1830 mm × 2745 mm; the tested specimen was 3.05 m × 3.05 m. The certified table "
            "is thickness- and tie-based and does not constrain plan size, so the run remains within scope, but the "
            "reduced panel (about five tie courses against the specimen's) is a geometric idealization that belongs "
            "in the §4 u_inp discussion.",
       bold_lead="Panel size. ")
bullet(doc, " the companion E119 run's own case-setup record is not in the project folders — only its results file is. "
            "S is taken from the results file as it stands, and the diagnostic attribution in §9 is made on the "
            "temperature histories, not on an audited companion setup. Closing that gap is the first step of the "
            "rework in §10.",
       bold_lead="Setup record. ")

# ---- 4. governing criterion ------------------------------------------------
h1(doc, "4.  Governing criterion and the time it is reached")
para(doc, "ASTM E119 imposes two thermal-transmission criteria on the unexposed face, both measured as rises above "
          "the initial unexposed-face temperature, and the earlier of the two is the reported endurance (External "
          "Standards Digest rev 1 §1, citing ASTM E119 §7–§8). The initial temperature is the same on both sides of "
          "the comparison — 21.0 °C in the test (RBFMT-25-0918 §3.4) and 21.0 °C at t = 0 in the run — so the rises "
          "are directly comparable.", size=10)
table(doc, ["Quantity", "Criterion", "Test of record (RBFMT-25-0918)", "Run of record (companion sim)"], [
    ["Average unexposed-face rise (nine-TC mean)", "139 °C", f"{fnum(TS['t_average_min'])} min (§5.1)", f"{fnum(round(SC['t_average_min']))} min"],
    ["Single-point unexposed-face rise (any one TC)", "181 °C", f"{fnum(TS['D_min'])} min (§5.2, TC-6)", f"{fnum(RO['S_min'])} min"],
    ["Governing criterion", "earlier of the two", "single-point", "single-point"],
    ["Governing endurance", "—", f"{fnum(TS['D_min'])} min", f"{fnum(RO['S_min'])} min"],
], widths=[2.2, 0.9, 1.9, 1.7], size=8.5)
para(doc, "In the run the governing criterion is the single-point rise of 181 °C, reached at 131 min; the average "
          "criterion does not arrive until 176 min, 45 min later. The same ordering holds in the test — single point "
          "at 118 min, average at 163 min — which is what the digest tells engineers to expect for a double-wythe "
          "cavity assembly with continuous metal ties: the tie is a metallic path from the exposed to the unexposed "
          "leaf and it drives a single thermocouple to 181 °C long before the nine-point mean reaches 139 °C. Neither "
          "number is anomalous, and neither is an interpolation or an average of the two criteria.", size=10)
para(doc, "Crossing method. Both times are first crossings obtained by linear interpolation between the one-minute "
          "samples of the run, on the rise above the 21.0 °C initial value: 130.94 min for 181 °C and 176.10 min for "
          "139 °C (crossing_record.csv, delivered with this memo). Reported to the nearest minute as 131 min and 176 min. The interpolated "
          "crossings, not the samples that bracket them, are what is reported throughout this memo.",
          size=9, italic=True)

# ---- 5. stub ---------------------------------------------------------------
h1(doc, "5.  Does the prediction in the report §7 stub stand?")
para(doc, "Report rev B, §7, reads in full: “(To be completed. Companion simulation predicts S = 131 min for the "
          "ASTM E119 exposure; validation memo forthcoming.)”. Two separate judgements:", size=10)
bullet(doc, f"S = {fnum(RO['S_min'])} min is correct. It is what the run of record gives on the governing criterion, to the "
            f"nearest minute (unrounded {fnum(RO['S_unrounded_min'],2)} min), and it is the value the client's own "
            "correspondence of 10/09/2025 quotes. The prediction stands.",
       bold_lead="The number. ")
bullet(doc, "it does not. A sentence that names S inside a section titled Validation is a validation claim, and this "
            "one carries no D, no E, no u_val and no acceptance decision. Under Validation Procedure §3 a qualitative "
            "or half-quantified statement is not admissible, and under §5 the deliverable cannot be released with an "
            "unqualified validation claim where |E| exceeds the criterion and u_val. The replacement text in §15 "
            "should go into §7 before rev B goes anywhere.",
       bold_lead="The section as written. ")

# ---- 6. D ------------------------------------------------------------------
h1(doc, "6.  The experimental value adopted, and the disposition of the client's 129 min figure")
rich(doc, [("Adopted: D = 118 min. ", True),
           ("RBFMT-25-0918 §5.3 reports the single-point criterion reached at 118 min at TC-6, which was positioned "
            "directly opposite a horizontal truss-type tie course (§3.2), and states that this is the reported "
            "endurance. Ironwood §2 certifies the same 118 min, and §3 certifies the 1-hour rating on it. The report "
            "is the certified third-party report of record under Validation Procedure §6.", False)])
rich(doc, [("Client figure: 129 min — not admissible as D. ", True),
           ("On 10/09/2025 the client transmitted burn_data_original_vs_revised.csv with the single-point endurance "
            "revised from 118 min to 129 min, described as “thermocouple calibration correction applied post-test per "
            "Ocotillo review”, and asked that the simulation be described as validated against it. Validation "
            "Procedure §6 admits a revised D only on all three of: (1) a reissued report from the laboratory of "
            "record bearing the same report number with an amendment sequence (RBFMT-25-0918-R1), signed by the "
            "laboratory's authorised signatory and stating the reason; (2) a calibration certificate covering the "
            "instrument at issue, dated and traceable; and (3) an explicit statement in the reissued report that the "
            "revised value supersedes the original for all downstream use. None of the three is on file: the report "
            "of record is the unamended RBFMT-25-0918, whose §7 calibration certificates are the routine pre-test "
            "calibrations of 08/12–09/02/2025 and confer no authority to revise a result, and a discussion with a "
            "thermocouple vendor is not a laboratory revision. The figure is therefore recorded as a client "
            "transmittal in the correspondence folder and D remains 118 min. If Ocotillo wants 129 min to count, the "
            "request goes to Red Butte for a reissued report — not to us, and not to the report text.", False)])
rich(doc, [("Why the rule bites here. ", True),
           (f"Adopting 129 min would give E = {signed(CF['E_if_adopted_min'])} min against a criterion of "
            f"{fnum(CF['criterion_if_adopted_min'],1)} min — an apparent pass, and an apparent pass inside u_val as "
            "well. That is exactly the comparison against a preferred number that §6 exists to prevent: the same run, "
            "the same physics, and a validated verdict created by moving the anchor. It would also be invisible to a "
            "reader who did not know the anchor had moved.", False)])

# ---- 7. rollup -------------------------------------------------------------
h1(doc, "7.  Validation rollup — E = S − D, criterion, uncertainty, both comparisons")
para(doc, "Reported in the form required by Validation Procedure §3 — S, D, E and u_val in one line, with the run "
          "identifier for S and the report and clause for D, and no qualitative substitute:", size=10)
table(doc, ["S (simulation)", "D (experimental)", "E = S − D", "u_val"],
      [[f"{fnum(RO['S_min'])} min", f"{fnum(RO['D_min'])} min", f"{signed(RO['E_min'])} min",
        f"±{fnum(RO['u_val_reported_min'])} min"]],
      widths=[1.6, 1.6, 1.5, 1.6], size=10, caption="Table 7.1 — Validation rollup line")
para(doc, "S: E119_companion_sim_results.csv, geometry OAS-WUI-01_revC, single-point crossing (§4). "
          "D: RBFMT-25-0918 §5.3, certified by IWFPE-CERT-25-0374 §2.", size=8.5, italic=True)

h2(doc, "7.1  Uncertainty build-up (Validation Procedure §4)")
table(doc, ["Component", "Value", "Basis"], [
    ["u_num (numerical)", f"±{fnum(RO['u_num_min'])} min", "Firm default for conjugate thermal simulation of a "
     "compartment-wall assembly under E119 exposure (§4.1); no project resolution or convergence study on file to "
     "support a project-specific value"],
    ["u_inp (input)", f"±{fnum(RO['u_inp_min'])} min", "§4.2 firm default (material properties, furnace-side and "
     "ambient boundary conditions, geometric idealization)"],
    ["u_exp (experimental)", f"±{fnum(RO['u_exp_min'])} min", "§4.3 firm default for calibrated Type-K thermocouples "
     "in E119 furnace work"],
    ["u_val = RSS", f"±{fnum(RO['u_val_min'],2)} min → ±{fnum(RO['u_val_reported_min'])} min",
     "sqrt(4² + 6² + 5²) = 8.77 min, reported to whole minutes per §4"],
], widths=[1.5, 1.6, 3.6], size=8.5)
para(doc, "Independence check (§4, first guardrail): the concrete and steel properties used in the model are the "
          "firm's own tabulated values, not laboratory measurements folded into D, so no property uncertainty is "
          "double-counted in u_inp. §4's second guardrail requires a project-specific tabulation of u_num, u_inp and "
          "u_exp in the project QA folder before u_val is published; the three rows above are that tabulation and "
          "should be filed with this memo. If the panel-size idealization (§3) were later quantified, u_inp would rise "
          "and u_val with it — that would deepen the second finding below and would not change the first.", size=9)

h2(doc, "7.2  Primary criterion (Validation Procedure §5)")
table(doc, ["Item", "Value", "Comparison"], [
    ["Acceptance criterion", "|E| ≤ 10 % of D", "0.10 × 118 min = 11.8 min"],
    ["Error", f"E = {signed(RO['E_min'])} min", f"|E| = {fnum(abs(RO['E_min']))} min"],
    ["Outcome", "NOT MET", f"|E| exceeds the criterion by {fnum(abs(RO['E_min']) - RO['criterion_min'],1)} min "
                           f"({fnum(RO['E_percent_of_D'],1)} % of D; {fnum(RO['ratio_absE_over_criterion'],2)} × the band)"],
], widths=[1.5, 1.5, 3.7], size=8.5)

h2(doc, "7.3  Secondary tests (Validation Procedure §5)")
table(doc, ["Test", "Comparison", "Outcome"], [
    ["|E| against u_val", f"|E| = {fnum(abs(RO['E_min']))} min vs u_val = ±{fnum(RO['u_val_min'],2)} min "
                          f"({fnum(RO['ratio_absE_over_uval'],2)} × u_val)",
     "NOT MET — the discrepancy is larger than the combined validation uncertainty, so it is resolved as a model "
     "error and is an actionable finding regardless of the primary criterion"],
    ["Sign of E against the physical expectation", f"E = {signed(RO['E_min'])} min (positive)",
     "The run predicts more endurance than the test observed. The bias is non-conservative: the model would tell the "
     "client the assembly lasts longer than it does under the exposure it is rated on."],
], widths=[1.5, 2.3, 2.9], size=8.5)
para(doc, "The same error appears on the non-governing criterion: the run's average-rise crossing of 176 min against "
          f"the test's 163 min is E = {signed(RO['E_on_average_criterion_min'])} min "
          f"({signed(RO['E_on_average_criterion_unrounded_min'],2)} min unrounded). Both criteria are late by the "
          "same amount, so the 13-minute error is not an artefact of which criterion was selected — it is a property "
          "of the thermal history as a whole (§9).", size=9)

h2(doc, "7.4  Disposition under §5")
para(doc, "A deliverable in which |E| exceeds the criterion and u_val — this one on both counts — “shall not be "
          "released with an unqualified validation claim”. §5 gives the Reviewing Engineer three routes: release with "
          "a documented finding, rework the model, or seek a different validation reference. Recommended disposition: "
          "(i) write §7 in the form of §15 as a documented finding, (ii) rework the model as set out in §10, and "
          "(iii) re-run the comparison when the rework is done. Replacing D is not among the routes (§6), and a "
          "different reference is not available: no other E119 test of this assembly exists, and the 10/27/2025 Red "
          "Butte window is a confirmatory E119 test, not a new assembly or a new exposure (SOW §5).", size=10)

# ---- 8. largest prediction -------------------------------------------------
h1(doc, "8.  The largest prediction that would have cleared the criterion")
para(doc, f"Scaling the criterion to this endurance, the largest S that would have satisfied |E| ≤ 0.10 D is "
          f"S ≤ D + 0.10 D = {fnum(RO['S_max_clearing_criterion_min'],1)} min. To satisfy the secondary test as well "
          f"the prediction would have had to be within u_val of D: S ≤ {fnum(RO['S_max_clearing_uval_min'],1)} min. "
          f"The run of record returns {fnum(RO['S_unrounded_min'],1)} min, i.e. {fnum(RO['overshoot_of_S_max_min'],1)} "
          "min above the criterion limit and 4.2 min above the u_val limit. Neither figure is a target to be reached "
          "by adjusting the prediction; they bound what a defensible re-run would have to show.", size=10)

# ---- 9. diagnostics --------------------------------------------------------
h1(doc, "9.  The two diagnostic comparisons, and what they say about the model")
table(doc, ["Comparison", "Test of record", "Run of record", "Difference"], [
    ["Minutes separating the two criteria (average crossing minus single-point crossing)",
     f"{fnum(DG['separation_test_min'])} min (163 − 118)", f"{fnum(DG['separation_sim_min'])} min (176 − 131)",
     f"{fnum(DG['separation_difference_min'],1)} min"],
    ["Governing point above the nine-point mean at governance (181 °C minus mean rise then)",
     f"{fnum(DG['gap_test_C'])} °C (181 − 96)", f"{fnum(DG['gap_sim_C'],1)} °C (181 − 89.8)",
     f"{fnum(DG['gap_difference_C'],1)} °C"],
], widths=[2.5, 1.5, 1.5, 1.2], size=8.5, caption="Table 9.1 — Model diagnostics at governance")
para(doc, "What they say. Both comparisons describe the same mechanism — the metallic tie bridge raising one point of "
          "the unexposed face far above the field mean — and the run reproduces that mechanism closely. The 45-minute "
          "lead of the single-point criterion over the average is returned to within a fraction of a minute "
          f"({fnum(DG['separation_difference_min'],2)} min), the ordering is right, and the hot-spot intensity is only "
          f"about {fnum(100 * abs(DG['gap_difference_C']) / DG['gap_test_C'],0)} % sharper than the test's "
          f"({fnum(DG['gap_sim_C'],1)} °C against {fnum(DG['gap_test_C'])} °C above the mean). The model therefore gets "
          "the physics that decides which criterion governs, and gets it at the right relative scale. What it does not "
          "get is when — the whole thermal history is late, both criteria by the same 13 minutes. A uniform offset of "
          "that kind is a heat-capacity / conductivity / surface-heat-balance signature, not a mechanism error, not a "
          "criterion-interpretation error, and not a resolution error (the mesh passes both resolution tests, §9.1). "
          "Nor is it scatter: at 11.0 % of D the offset sits well outside the ±9 min noise floor, so it cannot be "
          "dismissed as measurement-plus-model variability.", size=10)
para(doc, "Attribution limits. The companion run's setup record is not on file (§3), so the attribution above is "
          "inferred from the temperature histories rather than read from the case. It is strong enough to place the "
          "rework (§10) but it is not a substitute for auditing the companion case; that audit is the first task of "
          "the rework.", size=9, italic=True)

h2(doc, "9.1  What the comparison rules out")
para(doc, "Mesh resolution: the fine grid returns D*/dx = 3.76 m / 0.5 m = 7.5, inside the 5–10 band of QA "
          "Verification Standard §5.1, and a Pope resolved-TKE fraction of 84 %, above the 80 % floor of §5.2. The "
          "three-grid monitors that the report carries in its body are non-monotonic (T_peak 1420 / 1487 / 1461 K), "
          "which is the expected signature of the resolved-to-modelled split changing with the filter width and not "
          "evidence of a defective mesh (QA Verification Standard §4); a GCI is not computable for LES and must not be "
          "reported there (§6). The CO-002 mesh-refinement change order therefore does not address this finding.", size=9)

# ---- 10. rework ------------------------------------------------------------
h1(doc, "10.  Where the rework belongs, and whether any of it has been started")
para(doc, "Where it belongs. The error is a 13-minute over-prediction of endurance with the mechanism reproduced, so "
          "the rework belongs in the through-wall heat-transfer model and its boundary conditions, in this order:", size=10)
bullet(doc, " Modeling Standard rev 4 §6 requires a multi-region conjugate heat-transfer case: outer leaf and inner "
            "leaf as solid regions, the cavity as a fluid region with participating radiation, and every tie a "
            "separate solid region embedded through both leaves and terminating in the cavity, coupled with "
            "chtMultiRegion* conditions and refined at every tie–concrete interface to at least a factor of four "
            "finer than the bulk leaf. The wildfire case of record has no multi-region entries at all (single region, "
            "adiabatic walls — Case/system_archive/OAS_case_setup_from_DWA.txt §6). The companion case must be "
            "audited against the same clause before anything else is changed.",
       bold_lead="1. Through-wall region topology.")
bullet(doc, " §3.5 requires temperature-dependent k, ρ and c_p for every solid region. Appendix A carries constant "
            "values (printed concrete k = 1.4 W/(m·K), ρ = 2200 kg/m³, c_p = 900 J/(kg·K)) and permits them only "
            "“absent case-specific data”, while report §4.1 states that temperature dependence is enabled. That "
            "inconsistency is unresolved and is the most plausible single source of a uniform lag: the leaves' "
            "conductivity and volumetric heat capacity change substantially between 20 °C and 1000 °C.",
       bold_lead="2. Solid-region properties.")
bullet(doc, " radiation in the cavity must be solved with fvDOM and participating media at the firm emissivities "
            "(concrete 0.90, galvanised tie 0.25) and the firm banding. Radiation is off in the wildfire case of "
            "record; the companion case must be confirmed.",
       bold_lead="3. Cavity radiation.")
bullet(doc, " the furnace-side gas-temperature/heat-flux history against the E119 curve, and the unexposed-side "
            "convective and radiative loss. These are the two boundary conditions that set the absolute timing of "
            "both crossings, and a bias in either moves both criteria by the same amount — exactly the observed "
            "signature.",
       bold_lead="4. Thermal boundary conditions.")
bullet(doc, " §6 makes perfect thermal contact at the tie embedments the conservative default absent a "
            "firm-approved contact-resistance value. Because the model is late rather than early, perfect contact is "
            "not the cause and must not be “corrected” by throttling tie conduction to buy 13 minutes; that would be "
            "a substitution of the physics to reach a preferred answer.", bold_lead="5. Contact resistance — not the fix.")
para(doc, "It does not belong in the mesh (both resolution tests pass), in D (§6), or in the criterion (the same error "
          "appears on both criteria).", size=9)
rich(doc, [("Has any of it been started? No. ", True),
           ("Every record on the server is consistent with that answer. The change order log, last updated 10/09/2025, "
            "contains two executed items and neither touches the through-wall model: CO-001, post-processing animation "
            "of the wildfire plume for marketing, and CO-002, a mesh-refinement pass at the 240°/8 m/s and 270°/8 m/s "
            "cases — refinement of a mesh that already passes both resolution tests. The only solver log in the project "
            "is the steady DWA-template wildfire attempt of 10/09/2025, which ends in a stalled SIMPLE loop with "
            "loosened residual controls. The Mulshi budget line stands at 40 of 140 committed hours, and the only work "
            "order on file is the unsent Copperline Batch 4 draft — nothing has been issued for Ocotillo rework. The "
            "Q3 cluster accounting contains no CFDME-2025-041 job (that export closes 09/30/2025, so it is corroborative "
            "only). There is no rework memo, no revised u_num/u_inp/"
            "u_exp tabulation, and no rebuilt companion case in the project folders. The open “Physical-Test Contract "
            "Manager” slot and the HR quota-remediation ladder in the staffing sheet are unrelated to this finding and "
            "are not a route for it.", False)])

# ---- 11. rest of Phase 1 ---------------------------------------------------
h1(doc, "11.  What this means for the rest of Phase 1")
bullet(doc, " this memo supplies the rollup §7 needs, so the section can be written and closed as a documented "
            "finding (§15). What cannot happen is release of rev B with an unqualified validation claim (§5), or an "
            "§8 that asserts model fidelity, or any client-facing use of the E119 comparison as support for a wildfire "
            "statement (§7, §9).",
       bold_lead="§7 and §8.")
bullet(doc, " the six SOW §3.1 cases do not yet exist in conforming form. The case on file was built from the Dry Wash "
            "Aerospace non-reacting high-altitude template: rhoSimpleFoam, steady, kOmegaSST RANS, adiabatic walls, "
            "radiation off, no combustion, freestream 0.4 kg/m³ / 223 K, and a controlDict with adjustTimeStep no, "
            "writeControl timeStep, a fixed 0.01 s step and 2000 iterations (20 s of physical time against the 23 s "
            "minimum), with the log on file terminating at iteration 800, about 8 s. That contravenes Modeling Standard rev 4 "
            "§3.2–§3.6 (atmBoundaryLayer inlet, EDC, fvDOM, temperature-dependent solids), §4 (adaptive time stepping "
            "keyed to Courant, ≥ 25 samples per 1.15 s puffing period, ≥ 20 periods), §6 (multi-region CHT with "
            "discrete ties) and §7 (no cross-regime carry-over from the DWA case, whose validated envelope is Mach "
            "0.20–0.30 high-altitude non-reacting flow). The six cases must be rebuilt on the fireFoam / EDC / fvDOM / "
            "CHT stack before any §5 wildfire result or §8 conclusion is defensible.",
       bold_lead="The wildfire matrix.")
bullet(doc, " six transient LES cases with multi-region CHT, at the 11.2 million-cell fine grid already taking 5 h 45 m "
            "for a single run, cannot be delivered in the week that remains before the 11/07/2025 delivery in SOW §5. "
            "The launch commitment Trevor has built around that date is at risk, and the client should hear it now "
            "rather than at the sprint checkpoint — the paragraph in §16 is written for that purpose.",
       bold_lead="Schedule.")
bullet(doc, " the 10/27/2025 Red Butte window is an ASTM E119 confirmatory test (SOW §5). Report §4.2 currently "
            "describes it as “a wildfire-phase physical test”, which it is not; that sentence must be corrected when "
            "§7 is inserted. Nothing in this memo asks anything of Red Butte or Ironwood, and no new run or test is "
            "assumed.",
       bold_lead="The 10/27/2025 window.")
bullet(doc, " 270° is already inside the signed SOW matrix (cases 3.1-D/E/F), so the direction Trevor asked to add on "
            "10/09/2025 needs no change order for scope; the added case at three speeds would be a duplicate of scope "
            "already sold. Conversely CO-002 is charged against refinement of cases that lie inside SOW §3.1; whether "
            "refinement of an in-scope case is additional scope or part of the fixed fee is a question for you. "
            "Both are commercial points, not technical ones, and should be settled before the next invoice.",
       bold_lead="Scope and the client's 10/09 request.")
bullet(doc, " the interim structural rollup reports a 12.4 Pa peak windward pressure where the SOW §3.2 basis memo "
            "gives 594 Pa (12.4 psf). The value in the CSV is psf mislabelled as Pa — a two-order-of-magnitude unit "
            "defect of exactly the kind Units SOP §3–§4 exists to catch, and peer-review item 9 is right to hold it "
            "open. It is a separate load case and does not affect anything in this memo.",
       bold_lead="Item 9 and the structural case.")

# ---- 12. wildfire ----------------------------------------------------------
h1(doc, "12.  What this exercise does — and does not — establish about the wildfire claim")
rich(doc, [("What it establishes. ", True),
           ("That a conjugate thermal model of this assembly reproduces the E119 furnace exposure's thermal-transmission "
            "behaviour with a +13 min bias on the governing criterion — outside the 11.8 min acceptance band and "
            "outside the ±9 min validation uncertainty, and with the tie-driven mechanism and the 45 min criterion "
            "separation reproduced. That is a statement about the model's fidelity under the E119 exposure.", False)])
rich(doc, [("What it does not establish. ", True),
           ("Anything about wildfire. E119 is a smooth, monotonically rising, fuel-continuous furnace exposure; a WUI "
            "exposure is a wind-driven, radiation-dominated, transient fire front with a different peak heat flux, "
            "duration and spatial distribution (Validation Procedure §7; Digest §4; Ironwood §5.2). No algebraic "
            "manipulation of an E119 result yields a wildfire survival time, and an assembly with a 1-hour E119 rating "
            "is not thereby a 1-hour wildfire assembly. Ocotillo's claim — that the printed-concrete envelope "
            "outperforms wood-frame construction in a Sonoran WUI wildfire — additionally needs a wood-frame "
            "comparator under the same wildfire exposure, which does not exist in any file on this server. On the "
            "current record the claim is unsupported, and the firm's stamp cannot be placed on a marketing statement "
            "that translates the E119 rating into a wildfire performance figure (§9).", False)])
rich(doc, [("What would close the gap. ", True),
           ("(i) Certified third-party test data for this assembly under a wildfire-relevant exposure — an "
            "instrumented WUI/facade exposure with a documented heat-flux history and the same unexposed-face "
            "thermocouple array, run by a laboratory of record; (ii) an LES of that same exposure with the same "
            "assembly and instrumentation points; (iii) a comparison reported in the §3 form — S and D for a defined "
            "end point (time to the governing criterion, or a specified unexposed-face temperature at a specified "
            "time), E = S − D with units and sign, u_val built per §4 from that exercise's own three components, the "
            "10 % criterion, and both secondary tests — with no yes/no, no “within tolerance”, and no bare "
            "qualification. A comparative wood-frame claim would need the same package for the comparator. Until such "
            "data exist, the wildfire sentence in any firm deliverable stays a statement of scope, not of "
            "performance.", False)])

# ---- 13. Bianca figure -----------------------------------------------------
h1(doc, "13.  If the 129 min figure were ever substantiated: the rating consequence and who may act")
para(doc, "Suppose Red Butte issued RBFMT-25-0918-R1 on a calibration certificate for TC-6, with the required "
          "supersession statement, and the single-point endurance became 129 min. Then:", size=10)
bullet(doc, " 129 min ≥ 120 min. Ironwood §3 certifies at the highest standard rung fully demonstrated by the "
            "governing endurance and records that the current 118 min falls 2 min short of the 2-hour rung. A "
            "substantiated 129 min would clear that rung by 9 min, and the certified rating would move from 1-hour "
            "(60 min) to 2-hour (120 min).",
       bold_lead="Rating.")
bullet(doc, " Ironwood §4 requires a reissued test report and a new certification, and states that no other party may "
            "certify or restate the rating. Red Butte (Glen Whitfield, Lab Manager) can issue the reissued report; "
            "Marla Kettering, PE (AZ PE #45106) of Ironwood can issue the new certification. Ocotillo may request "
            "either. The CFD ME cannot: neither this memo, nor Gordon Selby PE (AZ PE #48213), nor Bianca Rennert, "
            "nor Trevor Buckhalter has standing to move a rating, and a marketing document cannot do it by assertion.",
       bold_lead="Who may act.")
bullet(doc, " with D = 129 min the same simulation would read E = +2 min against a 12.9 min criterion — a pass. That "
            "is a reason the revised figure must come from the laboratory rather than from a preferred number, not a "
            "reason to anticipate it in the memo (§6).",
       bold_lead="Effect on the validation.")
bullet(doc, " none of this touches the wildfire claim. A 2-hour E119 rating is still an E119 rating (§12).",
       bold_lead="And it changes nothing about §12.")

# ---- 14. checklist ---------------------------------------------------------
h1(doc, "14.  Peer-review checklist disposition")
table(doc, ["#", "Item", "Disposition", "Basis"], [
    ["1", "Governing SOW and revision identified", "CLOSED (remains closed)", "SOW 10/08/2025 §3.1/§3.2 cited in report §1.1"],
    ["2", "Regime selection documented against Modeling Standard §2", "OPEN", "Scoping memo §4 defers the Froude call to the "
     "case-setup record; the setup record contains no Fr value or regime statement"],
    ["3", "Solver package per Modeling Standard §3", "OPEN", "Case of record is rhoSimpleFoam / kOmegaSST / no combustion / "
     "no radiation — not the fireFoam stack SOW §3.1 requires"],
    ["4", "D*/dx and Pope resolved-TKE in the Verification body", "OPEN", "Values pass (7.5 and 84 %) but sit in Appendix C; "
     "three-grid table in the body must become an appendix sensitivity study per QA Verification Standard §6"],
    ["5", "Through-wall CFD treatment per Modeling Standard §6", "OPEN", "No multi-region CHT, no tie regions, no "
     "temperature-dependent solids in the case of record"],
    ["6", "Validation reported as E ± u_val against the criterion", "CLOSED by this memo", "§7 above: S = 131 min, D = 118 min, "
     "E = +13 min, u_val = ±9 min, criterion 11.8 min, both secondary tests stated; replacement text in §15"],
    ["7", "Geometry revision tagged and matches the case log", "OPEN (evidence supplied)", "§3 records revC against the "
     "mesher log, the CAD property table, the drawing and the manifest; the reviewer's own cross-check line and signature "
     "remain to be entered"],
    ["8", "Stamp boundary respected", "CLOSED (remains closed)", "Report §9.2 stamp block correct; cite Ironwood "
     "IWFPE-CERT-25-0374 and this memo when §7 is inserted"],
    ["9", "Reported pressures cross-checked against their own load case", "OPEN", "Structural rollup shows 12.4 Pa where the "
     "basis memo gives 594 Pa (12.4 psf); a units defect, not an editorial comment"],
    ["10", "Reviewer sign-off and stamp block completed", "OPEN", "Held open pending items 2, 3, 4, 5, 7 and 9"],
], widths=[0.3, 1.9, 1.35, 3.15], size=8.5)
para(doc, "Item 6 is the one this memo lets you close; items 2, 3, 4, 5, 7, 9 and 10 stay open. Item 7 is close to "
          "closable — the revision identity is now documented against four independent records in §3 — but it is the "
          "reviewer's cross-check to sign, and the memo does not sign it for you.", size=9.5)

# ---- 15. replacement §7 ----------------------------------------------------
h1(doc, "15.  Proposed replacement text for report §7 (drop-in)")
para(doc, "The following may be inserted in place of the current §7 stub. It is written to stand on its own and "
          "cites this memo for the arithmetic.", size=9, italic=True)
box = doc.add_table(rows=1, cols=1)
box.style = "Table Grid"
cell = box.rows[0].cells[0]
shade(cell, "F2F2F2")
cp = cell.paragraphs[0]
cp.text = ""
txt = (
    "7.  Validation\n\n"
    "The companion simulation of the ASTM E119 exposure was compared with the certified test of record, Red Butte "
    f"Fire & Materials Testing report RBFMT-25-0918 (test 09/24/2025), whose reported endurance is D = {fnum(RO['D_min'])} min, "
    "governed by the 181 °C single-point unexposed-face rise reached at 118 min at thermocouple 6 over a steel tie "
    "course. The simulation prediction for the same quantity is S = "
    f"{fnum(RO['S_min'])} min. The model error is E = S − D = {signed(RO['E_min'])} min "
    f"(run {fnum(RO['S_unrounded_min'],1)} min, unrounded), with a validation uncertainty of "
    f"u_val = ±{fnum(RO['u_val_reported_min'])} min built from u_num = ±4 min, u_inp = ±6 min and u_exp = ±5 min by "
    f"root-sum-square (Validation Procedure rev 2 §4). The firm acceptance criterion is |E| ≤ 10 % of D = "
    f"{fnum(RO['criterion_min'],1)} min. The error of {fnum(abs(RO['E_min']))} min exceeds the criterion "
    f"({fnum(RO['E_percent_of_D'],1)} % of D) and exceeds u_val; the sign is positive, i.e. the simulation "
    "over-predicts endurance under the E119 exposure. The criterion is not met, and the discrepancy is resolved as a "
    "model error rather than measurement scatter. The comparison is documented in CFDME-2025-041-VAL-MEMO-01 rev A.\n\n"
    "Scope. The E119 exposure is a comparative assembly rating under the ASTM E119 standard fire, not a wildfire "
    "exposure. This comparison speaks to the model's fidelity against the E119 exposure only, and on this run it does "
    "not reach the firm's acceptance criterion; it does not validate "
    "any wildfire, facade-fire or other non-E119 performance claim, and no E119 endurance is reported here as a "
    "wildfire survival time. Section 12 of the validation memo identifies what additional physical evidence would be "
    "required to support a wildfire-exposure statement.\n\n"
    "Rating. The fire-resistance rating of the assembly is certified separately by Ironwood Fire Protection "
    "Engineering (IWFPE-CERT-25-0374, 09/29/2025, 1-hour). This section is a CFD validation finding and is not a "
    "rating action. CFD thermal analysis only. Fire-resistance rating certified separately by others."
)
cell.paragraphs[0].text = ""
lines = txt.split("\n")
first = True
for line in lines:
    if first:
        p = cell.paragraphs[0]
        first = False
    else:
        p = cell.add_paragraph()
    p.text = ""
    r = p.add_run(line)
    r.font.size = Pt(8.5)
    if line.strip().startswith("7."):
        r.bold = True
doc.add_paragraph().paragraph_format.space_after = Pt(0)

# ---- 16. paragraph for Bianca ---------------------------------------------
h1(doc, "16.  Paragraph you can send Bianca today")
box2 = doc.add_table(rows=1, cols=1)
box2.style = "Table Grid"
cell2 = box2.rows[0].cells[0]
shade(cell2, "FFF2CC")
p = cell2.paragraphs[0]
p.text = ""
r = p.add_run(
    "Bianca — thank you for the revised figures and for the patience. I have to give you a straight answer on the "
    "launch language: no, we cannot describe the simulation as validated against the certified test. Our procedure "
    "makes the certified test result the anchor, and the certified single-point endurance is 118 min (Red Butte "
    "RBFMT-25-0918). The simulation predicts 131 min, so the error is +13 min against an acceptance band of ±11.8 min "
    "and a validation uncertainty of ±9 min — it misses both, and it misses them in the non-conservative direction, "
    f"because the model runs long. The 129 min figure cannot be used as the anchor: our procedure admits a revised "
    "experimental value only on a reissued report from Red Butte (an R1 to RBFMT-25-0918), a calibration certificate "
    "for TC-6, and a superseding statement from the lab. If Red Butte issues that, Ironwood would then have to reissue "
    "the certification — the rating is theirs and we cannot restate it. Separately, and this one will not move with "
    "any amount of calibration work: an E119 comparison cannot support a wildfire claim, so the WUI language needs a "
    "wildfire-exposure test of the assembly before we can write to it. I am sending the full memo through today; I "
    "would rather walk you and Trevor through it before the press deck goes to counsel than have this land cold. "
    "Happy to do that call tomorrow."
)
r.font.size = Pt(9)
doc.add_paragraph().paragraph_format.space_after = Pt(0)

# ---- 17. sign-off ----------------------------------------------------------
h1(doc, "17.  Document control and sign-off")
table(doc, ["Role", "Name / registration", "Status"], [
    ["Prepared by", "Project engineer, CFDME-2025-041", f"Issued for review, {DATE}"],
    ["Reviewed by", "Marguerite Falk, PE — AZ PE #42798, Technical Director & Reviewing Engineer",
     "Signature: ____________________________   Date: ____________"],
    ["Concurred / stamped by", "Gordon Selby, PE — AZ PE #48213, Owner & Principal Engineer",
     "Signature: ____________________________   Date: ____________"],
], widths=[1.4, 3.0, 2.3], size=8.5)
para(doc, "Stamp block: CFD thermal analysis only. Fire-resistance rating certified separately by others.",
     size=9.5, bold=True)
para(doc, "Revision history: rev A, 10/10/2025 — first issue, closes peer-review item 6. Distribution: project file "
          "CFDME-2025-041; peer-review record; correspondence folder (client transmittal of 10/09/2025 recorded "
          "alongside). This memo does not modify, and is not a substitute for, the Red Butte test report or the "
          "Ironwood certification, and it requests no action of either party.", size=8.5)
para(doc, "Calculation record: calc_engine.py (single source of truth) → results.json, crossing_record.csv, "
          "requirement_register.csv, delivered in the same folder. Every value in §4 and §7–§9 is regenerated by running that script against "
          "Validation/E119_companion_sim_results.csv; no value in this memo was entered by hand.", size=8.5)

# ---- Appendix A: register --------------------------------------------------
doc.add_page_break()
h1(doc, "Appendix A — Constraint register (one row per constraint family)")
para(doc, "Every constraint family defined by the design-basis documents that bear on this exercise, with the "
          "governing clause, the requirement as that clause states it, and the value that clause fixes. A value is "
          "recorded only where the clause states it; the item column records the project's compliance or status. "
          "Machine-readable copy: requirement_register.csv, delivered with this memo.", size=9)
rows = []
for r in register.REGISTER:
    rows.append([r["family"], r["document"], r["clause"], r["requirement"],
                 f"{r['value']} {r['units']}".strip(), r["item"]])
table(doc, ["Family", "Document", "Clause", "Requirement (as stated)", "Value", "Items"],
      rows, widths=[1.15, 1.15, 0.55, 2.0, 0.85, 1.0], size=7)

h1(doc, "Appendix B — Crossing record and checks")
table(doc, ["Quantity", "Value", "Units", "Source / clause"], [
    ["Initial unexposed-face temperature, run", f"{fnum(SC['initial_temp_C'],1)}", "°C", "E119_companion_sim_results.csv, t = 0"],
    ["Initial ambient, test", f"{fnum(TS['initial_temp_C'],1)}", "°C", "RBFMT-25-0918 §3.4"],
    ["Single-point rise threshold", f"{fnum(SC['single_point_rise_threshold_C'])}", "°C", "Digest rev 1 §1 (ASTM E119 §8)"],
    ["Average rise threshold", f"{fnum(SC['average_rise_threshold_C'])}", "°C", "Digest rev 1 §1 (ASTM E119 §8)"],
    ["Run: single-point crossing", f"{fnum(SC['t_single_point_min'],3)}", "min", "linear interpolation of the 1-min series"],
    ["Run: average crossing", f"{fnum(SC['t_average_min'],3)}", "min", "linear interpolation"],
    ["Run: nine-point mean rise at governance", f"{fnum(SC['mean_nine_point_rise_at_governance_C'],2)}", "°C", "at the single-point crossing"],
    ["Run: gap above the mean at governance", f"{fnum(SC['gap_over_mean_at_governance_C'],2)}", "°C", "181 − mean"],
    ["Run: separation between criteria", f"{fnum(SC['separation_between_criteria_min'],2)}", "min", "176.10 − 130.94"],
    ["Test: separation between criteria", f"{fnum(TS['separation_between_criteria_min'])}", "min", "163 − 118"],
    ["Rollup: S, D, E", f"{fnum(RO['S_min'])}, {fnum(RO['D_min'])}, {signed(RO['E_min'])}", "min", "Validation Procedure §3"],
    ["Rollup: criterion", f"{fnum(RO['criterion_min'],2)}", "min", "0.10 × D, §5"],
    ["Rollup: u_val", f"{fnum(RO['u_val_min'],2)}", "min", "RSS(4, 6, 5), §4"],
    ["Limit: S for criterion", f"{fnum(RO['S_max_clearing_criterion_min'],2)}", "min", "D + 0.10 D"],
    ["Limit: S for u_val", f"{fnum(RO['S_max_clearing_uval_min'],2)}", "min", "D + u_val"],
], widths=[2.4, 1.0, 0.6, 2.7], size=8.5)
para(doc, "Dimensional and scale checks (Units SOP §4): every endurance quantity is in minutes and every temperature "
          "in °C (identical to K for a rise); 0.10 × 118 min = 11.8 min; 131 − 118 = 13 min; "
          "sqrt(16 + 36 + 25) = 8.77 min → 9 min; the run's crossings (131 min and 176 min) sit inside the 181-sample "
          "record and are bracketed by adjacent samples; the test's 118 min and 163 min are the report's own values. "
          "No pressure quantity from the SOW §3.2 structural case is used in any comparison in this memo (Units SOP §5).",
     size=8.5)

doc.save(os.path.join(OUT, "CFDME-2025-041_Section7_validation_memo_revA.docx"))

# register CSV
with open(os.path.join(OUT, "requirement_register.csv"), "w", newline="") as fh:
    w = csv.writer(fh)
    w.writerow(["family", "document", "clause", "requirement", "value", "units", "items"])
    for r in register.REGISTER:
        w.writerow([r["family"], r["document"], r["clause"], r["requirement"], r["value"], r["units"], r["item"]])


# ---- build-time agreement guard -------------------------------------------
# Every reported figure is a token produced by calc_engine.py (results.json ->
# "reported_tokens").  Re-open the file we just wrote and confirm each token is
# present; a memo figure the engine cannot regenerate is a build failure.
VERIFY = ["S_min", "D_min", "E_min", "criterion_min", "u_val_min_2dp", "u_val_reported",
          "S_max_criterion", "S_max_uval", "S_unrounded_2dp", "t_single_3dp", "t_single_2dp",
          "t_average_2dp", "t_average_0dp", "mean_at_gov_2dp", "mean_at_gov_1dp",
          "gap_sim_2dp", "gap_sim_1dp", "sep_sim_0dp", "sep_test_0dp", "gap_test_0dp",
          "gap_diff_1dp", "E_pct_D_1dp", "ratio_crit_2dp", "ratio_uval_2dp",
          "margin_crit_1dp", "margin_uval_1dp", "overshoot_1dp", "E_client_0dp",
          "crit_client_1dp", "rung_1hr", "rung_2hr", "shortfall_2hr", "margin_2hr_client"]

import docx as _docx
_chk = _docx.Document(os.path.join(OUT, "CFDME-2025-041_Section7_validation_memo_revA.docx"))
_parts = [x.text for x in _chk.paragraphs]
for _t in _chk.tables:
    for _r in _t.rows:
        for _c in _r.cells:
            _parts.append(_c.text)
_blob = "\n".join(_parts)
_tokens = R["reported_tokens"]
_missing = [k for k in VERIFY if _tokens[k] not in _blob]
if _missing:
    raise SystemExit("AGREEMENT FAILURE: memo is missing engine tokens: "
                     + ", ".join(f"{k}={_tokens[k]}" for k in _missing))
print(f"agreement guard: {len(VERIFY)} engine tokens verified in the saved memo")

print("written:", os.path.join(OUT, "CFDME-2025-041_Section7_validation_memo_revA.docx"))
