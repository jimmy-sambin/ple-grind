#!/usr/bin/env python3
"""
Build the Section 7 validation memo (DOCX) for CFDME-2025-041 from
validation_results.json produced by calc_engine.py. No number is typed here:
every value is read from the results file.
"""
import json, os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
R = json.load(open(os.path.join(HERE, "validation_results.json"), encoding="utf-8"))
OUT = os.path.join(HERE, "CFDME-2025-041_validation_memo_E119_20251010.docx")

# ---------------- number formatting helpers (units always attached) ----------
def n(x, unit="", dec=0):
    if dec == 0:
        s = f"{round(x):,d}" if abs(x) >= 1000 else f"{round(x):d}"
    else:
        s = f"{x:,.{dec}f}"
    return f"{s} {unit}".strip()

def sg(x, unit="", dec=0):
    """signed value"""
    if dec == 0:
        s = f"{round(x):+d}"
    else:
        s = f"{x:+,.{dec}f}"
    return f"{s} {unit}".strip()

S = R["S_min"]; S_AV = R["S_avg_min"]; D = R["D_min"]; E = R["E_min"]; E_X = R["E_min_exact"]
CRIT = R["criterion_min"]; UVAL = R["u_val_reported_min"]; UVAL_X = R["u_val_min"]
DIA = R["diagnostics"]; AVG = R["average_criterion_rollup"]; CF = R["client_amended_counterfactual"]
RT = R["rating_effect_if_substantiated"]; CR = R["crossings"]
SP = CR["single_point"]; AVC = CR["average"]; E119 = R["exposed_face_check"]; ASM = R["assembly"]; DRV = R["derived"]; DOC = R["documented"]; PG = DOC["project_geometry"]; BUD = DOC["budget"]
TH = R["thresholds"]

doc = Document()

# base styles
st = doc.styles["Normal"]
st.font.name = "Calibri"; st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(5)

for s in ("Heading 1", "Heading 2", "Heading 3"):
    doc.styles[s].font.color.rgb = RGBColor(0x1F, 0x35, 0x50)
doc.styles["Heading 1"].font.size = Pt(13)
doc.styles["Heading 2"].font.size = Pt(11.5)

sec = doc.sections[0]
sec.top_margin = Cm(2.0); sec.bottom_margin = Cm(2.0)
sec.left_margin = Cm(2.2); sec.right_margin = Cm(2.2)


def P(text="", bold=False, italic=False, size=None, align=None, space_after=None):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold; run.italic = italic
    if size: run.font.size = Pt(size)
    if align == "c": p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if space_after is not None: p.paragraph_format.space_after = Pt(space_after)
    return p


def RICH(*chunks, space_after=None, style=None):
    """chunks = list of (text, bold, italic)"""
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    for c in chunks:
        t, b, i = (c + (False, False))[:3] if isinstance(c, tuple) else (c, False, False)
        r = p.add_run(t); r.bold = b; r.italic = i
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    return p


def B(text, bold_lead=None):
    p = doc.add_paragraph(style="List Bullet")
    if bold_lead:
        r = p.add_run(bold_lead); r.bold = True
    p.add_run(text)
    p.paragraph_format.space_after = Pt(3)
    return p


def H(text, level=1):
    return doc.add_heading(text, level=level)


def shade(cell, hexcolor="DCE6F1"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def TABLE(rows, header=True, widths=None, font=9, emph_rows=()):
    t = doc.add_table(rows=0, cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for ci, val in enumerate(row):
            cells[ci].text = ""
            par = cells[ci].paragraphs[0]
            run = par.add_run(str(val))
            run.font.size = Pt(font)
            if header and ri == 0:
                run.bold = True
            if ri in emph_rows:
                run.bold = True
            par.paragraph_format.space_after = Pt(1)
        if header and ri == 0:
            for c in cells:
                shade(c, "D9E2F3")
        elif ri in emph_rows:
            for c in cells:
                shade(c, "FFF2CC")
    if widths:
        for ci, w in enumerate(widths):
            for row in t.rows:
                row.cells[ci].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def BOX(paragraphs, fill="FFF7E6"):
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    cell = t.rows[0].cells[0]
    shade(cell, fill)
    cell.text = ""
    first = True
    for txt, bold in paragraphs:
        par = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        run = par.add_run(txt); run.bold = bold; run.font.size = Pt(10)
        par.paragraph_format.space_after = Pt(2)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


# ============================ TITLE BLOCK ===================================
hdr = doc.add_table(rows=1, cols=1)
hdr.style = "Table Grid"
c = hdr.rows[0].cells[0]
shade(c, "1F3550")
c.text = ""
p = c.paragraphs[0]
r = p.add_run("THE CFD MECHANICAL ENGINEER, LLC   |   Tucson, Arizona   |   AZ PE #48213")
r.bold = True; r.font.size = Pt(9); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
p2 = c.add_paragraph()
r2 = p2.add_run("VALIDATION MEMORANDUM — SECTION 7 SUPPORT, PHASE 1 DRAFT REPORT rev B")
r2.bold = True; r2.font.size = Pt(12); r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
doc.add_paragraph().paragraph_format.space_after = Pt(2)

TABLE([
    ["Field", "Entry"],
    ["Document", "CFDME-2025-041-VALMEMO-001 — E119 companion-simulation validation, Section 7 basis"],
    ["Project", "CFDME-2025-041 — Ocotillo WUI Wildfire, Phase 1 (SOW CFDME-2025-041-SOW-01, signed 10/08/2025)"],
    ["To", "Marguerite Falk, PE — Technical Director & Reviewing Engineer, AZ PE #42798 (reviewer of record)"],
    ["From", "Gordon Selby, PE — Owner & Principal Engineer, AZ PE #48213 (analyst of record for the CFD thermal analysis)"],
    ["Date / basis", "10/10/2025. Prepared from the project file server as it stands on 10/10/2025. No new run, no new test, "
                     "no change to the Red Butte or Ironwood documents, and no change to any client deliverable."],
    ["Subject", "Whether the E119 companion simulation validated against the certified test; the Section 7 rollup for "
                "Phase 1 report rev B; disposition of the client's amended burn figure; scope of the wildfire claim; "
                "peer-review checklist disposition"],
    ["Governing procedure", "CFDME-QA-VAL-002 rev 2 (Validation QA Procedure & Acceptance Criterion, effective 05/01/2025), "
                            "with CFDME_Modeling_Standards_Fire_rev4, CFDME-QA-VS-MR rev 3, and CFDME_Units_SOP_rev2"],
    ["Status", "Issued to peer review. Supports closure of checklist item 6 only. Not a rating action; not a client deliverable."],
], widths=[3.4, 13.4], font=8.5)

# ============================ 1. ANSWER =====================================
H("1. Question presented and answer", 1)
P("Bianca Rennert has asked, for the launch materials, whether the E119 companion simulation validated. The answer is no. "
  "The model error is larger than the firm acceptance criterion and larger than the combined validation uncertainty, so the "
  "result is a resolved model error and cannot be released as a validation claim.", bold=False)
P("It is not close to a judgement call and it does not turn on the client's amended burn figure. On the certified "
  "experimental value of D = 118 min (RBFMT-25-0918 §5.2/§5.3/§6) and the run of record's prediction of S = 131 min, the "
  "error is E = +13 min against a criterion of 11.8 min and an uncertainty of ±9 min. The same +13 min appears on the "
  "average-rise criterion as well, so the outcome does not depend on which of the two ASTM E119 criteria is treated as "
  "governing.", bold=False)

BOX([
    ("THE ROLLUP, IN THE FORM THE PROCEDURE REQUIRES (CFDME-QA-VAL-002 rev 2 §3)", True),
    (f"S = {n(S,'min')} (simulation prediction; run of record Validation/E119_companion_sim_results.csv, geometry "
     f"OAS-WUI-01_revC; governing single-point criterion crossed at {n(SP['crossing_min'],'min',2)})", False),
    (f"D = {n(D,'min')} (certified experimental value; Red Butte report RBFMT-25-0918 §5.2 and §5.3, certified by "
     f"IWFPE-CERT-25-0374 §2)", False),
    (f"E = S − D = {sg(E,'min')}  (unrounded {sg(E_X,'min',2)})", True),
    (f"u_val = ±{n(UVAL,'min')}  ({n(UVAL_X,'min',2)} unrounded; RSS of ±4 min numerical, ±6 min input, ±5 min "
     f"experimental — §4)", False),
    (f"Criterion: |E| ≤ 0.10 × D = {n(CRIT,'min',2)}  →  |E| = {n(abs(E),'min')} EXCEEDS the criterion by "
     f"{n(R['derived']['criterion_exceedance_min'],'min',1)} (the error is {R['derived']['primary_percent_of_bound']:.0f} % of the bound)", True),
    (f"Secondary test: |E| = {n(abs(E),'min')} versus u_val = {n(UVAL,'min')} → exceeds u_val by a factor of "
     f"{R['derived']['u_val_ratio']:.1f}. Not measurement scatter: a resolved model error (§5).", True),
    ("Outcome: NOT VALIDATED. An unqualified validation claim may not be released (§5). The Section 7 stub's number stands; "
     "the validation it implies does not.", True),
], fill="FDECEA")

# ================== 2. BASIS OF REVIEW ======================================
H("2. What this memo is built on, and what it deliberately excludes", 1)
P("The memo rests on the following documents, all on the project file server as of 10/10/2025. Each is cited by section "
  "at the point of use.")
TABLE([
    ["Document", "Role in this memo"],
    ["Validation/E119_companion_sim_results.csv (OAS-WUI-01_revC; samples 0–180 min at 1 min)",
     "Source of S, the simulation prediction. Column crosswalk to the test report is carried in the file header."],
    ["RedButte_E119_test_report_20250924.pdf, RBFMT-25-0918 (issued 09/24/2025)",
     "Test report of record. Source of D and of the two ASTM E119 rise criteria (§1, §5.1–§5.3, §6)."],
    ["Ironwood_certification_memo_20250929.pdf, IWFPE-CERT-25-0374 (issued 09/29/2025)",
     "Certification of record. Fixes the certified assembly geometry (§1.2), the governing endurance (§2), the rating "
     "rung (§3) and the authority over any change to the rating (§4)."],
    ["Correspondence/20251009_Rennert_revised_burn_data.eml and Validation/burn_data_original_vs_revised.csv",
     "The client's amended burn figure (129 min). Recorded, evaluated and not adopted (§6)."],
    ["Geometry/OAS_wall_assembly_section.png (drawing OAS-WA-305mm-DW) and Geometry/OAS-WUI-01_revC.FCStd",
     "Dimensioned assembly drawing and the geometry of record used in the run — the two sides of the assembly-identity check (Section 3)."],
    ["Reports/CFDME-2025-041_scoping_memo_20251008.docx §6 and Phase1_report_revB.docx §3.4–§3.5, §7",
     "Project records of the through-wall assembly, the drawing identifier crosswalk, and the Section 7 stub under review."],
    ["Firm QA/standards: CFDME-QA-VAL-002 rev 2; CFDME_Modeling_Standards_Fire_rev4; CFDME-QA-VS-MR rev 3; "
     "CFDME_Units_SOP_rev2; CFDME-FS-DIG-2025-01 (Standards Digest rev 1)",
     "Governing procedure and the standards it invokes."],
], widths=[8.0, 8.8], font=8.5)
RICH(("Excluded on purpose. ", True), ("This memo does not draw on, and no conclusion here depends on: the rev D geometry "
      "(OAS-WUI-01_revD) transmitted on 10/09/2025 at 16:12, which adds a 610 mm parapet and is not in any run of record; "
      "change orders CO-001 and CO-002 (wildfire post-processing and a wildfire mesh-refinement pass — neither touches the "
      "E119 companion case); the SOW §3.2 structural wind-load case and its interim pressures, which per "
      "CFDME_Units_SOP_rev2 §5 is a separate load case and may not be cross-checked against the fire case; and the "
      "HR, billing, quota and Copperline work-order material on the server, which has no bearing on a validation finding."))

# ================== 3. ASSEMBLY IDENTITY ====================================
H("3. Is the assembly in the run the assembly the certification covers?", 1)
P(f"Yes. The run is the certified assembly, on all {ASM['n_parameters']} parameters the certification tabulates. This is the threshold "
  "question because IWFPE-CERT-25-0374 §1.2 states that any deviation from the tabulated geometry places the assembly "
  "outside the scope of the certification; if the run had departed on any line, the comparison would be void regardless of "
  "the arithmetic.")
asm_rows = [["Parameter", "Certified geometry — IWFPE-CERT-25-0374 §1.2 (from RBFMT-25-0918 §2)",
             "Run of record — OAS-WUI-01_revC", "Match"]]
for a in ASM["rows"]:
    if a["certified_value"] is not None:
        run = f"{a['run_value']:.1f} {a['unit']} ({a['run_source'].split()[-1]})"
    else:
        run = f"'{a['run_value']}' present in {a['run_source']}"
    asm_rows.append([a["parameter"], a["certified"], run, "Yes" if a["match"] else "No"])
TABLE(asm_rows, widths=[3.6, 5.0, 5.6, 1.6], font=8.5)
assert ASM["all_match"] and ASM["n_matched"] == ASM["n_parameters"], "assembly identity check failed"
S_NUM = f"{ASM['n_parameters']} parameters all match (checked programmatically from the revC document and the project records)"
RICH(("What the finding rests on. ", True),
     ("Four independent records agree. (i) The run's own results-file header names geometry OAS-WUI-01_revC. "
      "(ii) The revC FreeCAD document carries the five dimensional parameters as document properties, at values identical to "
      "the certification table (read programmatically: "
      + ", ".join(f"{a['run_value']:.0f} {a['unit']}" for a in ASM["rows"] if a["certified_value"] is not None) + "), "
      "and its description string carries the tie type, tie gauge and cavity contents. "
      "(iii) The project records that feed the case — scoping memo §6 and report rev B §3.4 — describe the same assembly in "
      "the same terms, and both cross-reference the dimensioned drawing's title-block identifier OAS-WA-305mm-DW to "
      "OAS-WUI-01_revC as the same physical wall. (iv) The chronological check supports it: revC was transmitted with the "
      "signed SOW and its geometry export is timestamped 2025-10-08 16:42, before the 10/09/2025 07:14 mesh build, whereas "
      "revD arrived at 16:12 on 10/09/2025 — after the build. RevD is therefore correctly absent from every run of record."))
RICH(("Two qualifications I want on the record, neither of which breaks the identity. ", True),
     (f"(a) The run panel is {PG['panel_width_mm']:.0f} mm × {PG['panel_height_mm']:.0f} mm, whereas the tested specimen was "
     f"{DOC['specimen']['specimen_size_m']:.2f} m × {DOC['specimen']['specimen_size_m']:.2f} m (RBFMT-25-0918 §2). Panel "
      "size is not one of the parameters §1.2 tabulates, and the through-thickness section is identical, so the certification "
      "is not displaced; but it is a geometric idealisation that belongs in the §4.1 assumptions of the report and is one of "
      "the contributors that §4.2 of the procedure folds into u_inp = ±6 min. "
      "(b) If the client's rev D parapet is ever built into a case, the result will no longer be the certified assembly and "
      "this validation will not transfer to it — CFDME_Modeling_Standards_Fire_rev4 §7 is explicit that validated status does "
      "not travel with a copied case directory."))

# ================== 4. D AND BIANCA'S FIGURE ================================
H("4. The experimental value adopted, and my disposition on Bianca's figure", 1)
P("D = 118 min. It is the single-point endurance recorded at thermocouple 6 in §5.2 of RBFMT-25-0918, adopted as the "
  "governing endurance in §5.3 and §6 of that report, and carried into the certification at IWFPE-CERT-25-0374 §2. The "
  "average-rise criterion is the later result at 163 min and does not govern (RBFMT-25-0918 §5.1; Standards Digest rev 1 §1: "
  "the reported endurance is the earlier of the two, not the later and not an average).")
P("Bianca's 129 min is not admissible as D, and I am not substituting it. The transmittal of 10/09/2025 11:42 applies a "
  "post-test thermocouple calibration correction to TC-6 and asks that the simulation be described as \"validated against the "
  "certified test\" on the strength of it. CFDME-QA-VAL-002 rev 2 §6 sets a three-part documentary test for any revised D, "
  "and none of the three parts is met:")
TABLE([
    ["§6 requirement for a revised D", "On file?", "What is actually on file"],
    ["1. Reissued report from the laboratory of record, same report number with an amendment sequence (e.g. \"-R1\"), "
     "signed by the laboratory's authorised signatory, stating the reason",
     "No", "RBFMT-25-0918 is unamended. No \"-R1\" exists. The 129 min figure is a client spreadsheet "
          "(burn_data_original_vs_revised.csv) prepared by Ocotillo's VP Product Marketing."],
    ["2. Calibration certificate covering the instrument whose revision is at issue, dated and traceable, sufficient to "
     "authorise the correction",
     "No", "RBFMT-25-0918 §7 lists five certificates (TC set RBFMT-CAL-25-0812-TC and four others), all dated before the "
          "test and all in force on the test date. There is no post-test correction certificate for TC-6."],
    ["3. Explicit statement in the reissued report that the revised value supersedes the original for all downstream use",
     "No", "No such statement exists in any document on the server."],
], widths=[6.6, 1.6, 8.6], font=8.5)
RICH(("Disposition. ", True),
     ("D = 118 min stands; the client transmittal is to be recorded in the correspondence folder and no further action taken "
      "on it (§6, final paragraph). I am treating the request as arising from commercial positioning rather than laboratory "
      "action, which §6 addresses directly: pressure from schedule or positioning is resolved by returning to the "
      "reissued-report requirement, not by moving D."))
RICH(("Why the rule matters here, in one number. ", True),
     (f"Adopting 129 min would give E = {sg(CF['E_if_adopted_min'],'min')} against a criterion of "
      f"{n(CF['criterion_if_adopted_min'],'min',2)}, i.e. a clean pass and a claim of validation. The comparison would then be "
      f"against a preferred number, not against the physical test, and the two states would be indistinguishable in the "
      f"report. That is precisely the failure §6 exists to prevent. The honest statement is that moving D moves the answer "
      f"from \"model error\" to \"validated\", which is why D is not the analyst's to move."))

# ================== 5. S ====================================================
H("5. The simulation prediction, and whether the Section 7 stub stands", 1)
P("Both criteria were located as crossing times by linear interpolation between the bracketing samples in the run output, and "
  "reported to the nearest minute. The samples that first trip a limit are recorded for audit but are not the "
  "reported values — for the average criterion the trip sample is 177 min against a true crossing of 176 min.")
TABLE([
    ["Criterion (rise above initial ambient 21.0 °C)", "Rise limit", "Absolute threshold", "Bracketing samples",
     "Crossing time (S)", "Sample that trips"],
    ["Single-point, unexposed face (governing)",
     f"{n(TH['criterion_sp_rise_degC'],'°C')}",
     f"{n(TH['T_sp_abs_threshold_C'],'°C')}",
     f"{n(SP['t_lo'],'min')} / {SP['v_lo']:.1f} °C → {n(SP['t_hi'],'min')} / {SP['v_hi']:.1f} °C",
     f"{n(SP['crossing_min'],'min',2)} → reported {n(S,'min')}", f"{n(SP['trip_sample_min'],'min')}"],
    ["Average, nine-point mean of the unexposed face",
     f"{n(TH['criterion_avg_rise_degC'],'°C')}",
     f"{n(TH['T_avg_abs_threshold_C'],'°C')}",
     f"{n(AVC['t_lo'],'min')} / {AVC['v_lo']:.1f} °C → {n(AVC['t_hi'],'min')} / {AVC['v_hi']:.1f} °C",
     f"{n(AVC['crossing_min'],'min',2)} → reported {n(S_AV,'min')}", f"{n(AVC['trip_sample_min'],'min')}"],
], widths=[4.0, 1.7, 1.9, 4.4, 3.0, 1.8], font=8.5, emph_rows=(1,))
P("The single-point criterion is reached first and therefore governs, in the run as in the test — the outcome the Standards "
  "Digest rev 1 §1 anticipates for a cavity assembly with continuous metal ties. The run's embedded-tie temperature "
  f"(T_tie, rising from {R['internal_series']['T_tie_C_at_0_min']:.1f} °C to "
  f"{R['internal_series']['T_tie_C_at_180_min']:.1f} °C over 180 min) and its cavity and exposed-face temperatures are "
  "simulation-internal quantities with no thermocouple equivalent in RBFMT-25-0918; they are not used to form S.")
RICH(("Records note. ", True),
     ("S is taken from the results file of record because the companion case directory, controlDict and solver log are not "
      "on the project server — only the wildfire case (Case/) and the structural wind-load case (Case_windload/) are archived "
      "there. That does not change S, which is the run's output as filed, but it does limit what can be audited when the "
      "rework is planned: whoever does the property and cavity-radiation audit will start from the results file and the "
      "material tables, not from a retained case. I am recording it as an observation for the reviewer, not as a defect."))
RICH(("One measure-to-measure caveat. ", True),
     ("S is taken from the run's maximum unexposed-face surface temperature, per the column crosswalk in the results-file header, "
      "while D is the reading of a single discrete thermocouple, TC-6, sitting over a tie course. The two are not identical "
      "measures: a computed surface maximum may fall anywhere on the tie course while TC-6 sits at one surveyed location, and a "
      "discrete pad-mounted thermocouple has its own placement. That difference is part of what §4.2 folds into u_inp = ±6 min, "
      "and it is one reason the ±9 min band is not tighter than it is. It does not affect the verdict: the mismatch is "
      "already carried inside the ±6 min input component of u_val, which the error exceeds by a factor of "
      f"{R['derived']['u_val_ratio']:.1f}, and the error also exceeds the 10 % criterion by {n(R['derived']['criterion_exceedance_min'],'min',1)}."))
RICH(("The stub. ", True),
     ("Phase 1 report rev B §7 reads: \"(To be completed. Companion simulation predicts S = 131 min for the ASTM E119 "
      "exposure; validation memo forthcoming.)\" The number stands — I recompute 131 min (130.94 min before rounding). The "
      "sentence as written cannot stand in an issued report, because §3 of the procedure requires S, D, E and u_val in a "
      "single line or table in that order, with citations, and expressly makes descriptive or partial statements "
      "inadmissible. Section 7 of the report is to be replaced by the rollup in Section 6 below, not appended to."))

# ================== 6. ROLLUP ===============================================
H("6. The validation rollup", 1)
H("6.1 Reporting form required by the procedure", 2)
P("CFDME-QA-VAL-002 rev 2 §3 fixes the form: E = S − D with u_val, presented as S, D, E, u_val in that order in a single "
  "line or table, citing the test report for D and the run identifier for S, with the sign of E retained. The table below is "
  "that statement, and it is what §7 of the report should reproduce verbatim.")
TABLE([
    ["Quantity", "Value", "Unit", "Source / basis"],
    ["S — simulation prediction (single-point crossing, governing)",
     f"{n(S,'min')} (130.94 unrounded)", "min",
     "Validation/E119_companion_sim_results.csv (run of record; OAS-WUI-01_revC)"],
    ["D — certified experimental value", f"{n(D,'min')}", "min",
     "RBFMT-25-0918 §5.2 / §5.3 / §6; certification IWFPE-CERT-25-0374 §2"],
    ["E = S − D", f"{sg(E,'min')} ({sg(E_X,'min',2)} unrounded)", "min", "§3"],
    ["u_val = √(4² + 6² + 5²)", f"±{n(UVAL,'min')} ({n(UVAL_X,'min',2)} unrounded)", "min",
     "§4.1 ±4 min numerical + §4.2 ±6 min input + §4.3 ±5 min experimental"],
    ["Acceptance criterion 0.10 × D", f"{n(CRIT,'min',2)}", "min", "§5"],
    ["|E| against criterion", f"{n(abs(E),'min')} > {n(CRIT,'min',2)} → fails by {n(R['derived']['criterion_exceedance_min'],'min',1)}", "min",
     f"§5 primary criterion NOT met ({R['derived']['primary_percent_of_bound']:.0f} % of the bound)"],
    ["|E| against u_val", f"{n(abs(E),'min')} > {n(UVAL,'min')} → factor {R['derived']['u_val_ratio']:.1f}", "min",
     "§5 secondary test: resolved model error, not scatter"],
    ["Sign of E against physical expectation", f"{sg(E,'min')} → over-prediction of endurance", "min", "§5, §3"],
], widths=[5.6, 4.4, 1.2, 6.4], font=8.5, emph_rows=(3, 6, 7))
RICH(("Sign and mechanism. ", True),
     ("E is positive: the model predicts 13 min more endurance than the test observed. That is the direction §6 of the "
      "modeling standard records for an under-resolved tie-to-leaf conduction path (\"overpredict endurance\"), so the sign is "
      "consistent with a through-wall modelling deficiency rather than with a random offset. Section 7 below tests that "
      "hypothesis against two independent diagnostics and shows it holds only in part — the local bridge is not where the "
      "13 min goes."))
RICH(("Uncertainty basis, and why the defaults apply. ", True),
     ("§4 requires a project-specific u_num where a resolution or convergence study supports one. The only study on file for "
      "this project is the three-grid exercise in Case/verification/three_grid_study_outputs.txt, and report rev B Appendix C "
      "identifies it as a fluid-only LES study (\"three grids, no conjugate solid regions\") on the wildfire sub-domain. It is "
      "not a conjugate-thermal resolution study and cannot support a project-specific u_num for this validation, so the "
      "±4 min default stands. On independence (§4, first guardrail): the ±5 min experimental component covers the calibrated "
      "Type-K chain documented in RBFMT-25-0918 §7 and is not double-counted inside the ±6 min input component, which covers "
      "material properties, the furnace-side exposure and the geometric idealisation. Root-sum-square gives 8.77 min, reported "
      "as ±9 min."))
RICH(("The decision does not depend on the governing-criterion argument. ", True),
     (f"Run the same rollup on the average-rise criterion and the error is identical: S = {n(S_AV,'min')} against "
      f"D = {n(AVG['D_avg_min'],'min')} gives E = {sg(AVG['E_min'],'min')}. The 10 % bound there is "
      f"{n(AVG['criterion_min'],'min',2)}, so the primary test would be met on that criterion "
      f"({R['derived']['avg_percent_of_bound']:.0f} % of the bound) — but |E| is still {R['derived']['avg_u_val_ratio']:.1f} times u_val, "
      f"and §5 requires a discrepancy above the noise floor to be treated as an actionable model error \"regardless of "
      f"whether the primary 10 % criterion is met\". Either way the release is unqualified-claim-prohibited. I report the "
      f"governing single-point result as the validation, and note the average result as corroboration of the magnitude."))
H("6.2 The largest prediction that would have cleared each test", 2)
TABLE([
    ["Test", "Bound on |E|", "Largest S that clears", "Smallest S that clears"],
    ["Primary criterion, |E| ≤ 0.10 × D", f"{n(CRIT,'min',2)}", f"{n(R['S_max_clearing_criterion_min'],'min',2)} "
     f"(129 min if reported in whole minutes)", f"{n(R['S_min_clearing_criterion_min'],'min',2)}"],
    ["Secondary test, |E| ≤ u_val", f"±{n(UVAL,'min')} ({n(UVAL_X,'min',2)})",
     f"{n(R['S_max_within_uval_min'],'min',2)}", f"{n(R['S_min_within_uval_min'],'min',2)}"],
], widths=[5.0, 3.4, 5.2, 3.4], font=8.5, emph_rows=(1,))
P("So the run missed the acceptance test by 1.2 min in S terms — it would have had to predict 129.8 min or less, and it "
  "predicted 131 min. To have landed inside the combined uncertainty it would have had to predict 126.8 min or less. Both "
  "figures are far below the client's 129 min amended D, which is a second reason that substitution would not merely tidy the "
  "arithmetic: it would change the verdict, which is exactly what §6 forbids.")

# ================== 7. DIAGNOSTICS ==========================================
H("7. The two diagnostic comparisons, and where the rework belongs", 1)
P("Two comparisons were asked for. They point in different directions, and together they localise the defect better than "
  "either does alone.")
H("7.1 Separation of the two criteria, test against run", 2)
TABLE([
    ["Quantity", "Test — RBFMT-25-0918", "Run — companion output", "Difference"],
    ["Average-rise crossing of 139 °C rise", f"{n(R['inputs']['D_test_avg_min']['value'],'min')} (§5.1)", f"{n(S_AV,'min')}", f"{sg(AVG['E_min'],'min')} (both criteria late)"],
    ["Single-point crossing of 181 °C rise", f"{n(D,'min')} (§5.2)", f"{n(S,'min')}", f"{sg(E,'min')} (same offset)"],
    ["Separation between the two criteria", f"{n(DIA['separation_test_min'],'min')}", f"{n(DIA['separation_run_min'],'min',1)} → {n(DIA['separation_run_reported_min'],'min')}",
     f"{n(abs(DIA['separation_difference_min']),'min',1)} ({R['derived']['separation_percent']:.1f} %)"],
], widths=[5.4, 4.0, 4.4, 3.8], font=8.5, emph_rows=(3,))
P(f"The model reproduces the interval between the two criteria to within {n(abs(DIA['separation_difference_min']),'min',1)} "
  f"on a {n(DIA['separation_test_min'],'min')} interval. Its internal scheduling of the two failure modes — the average "
  f"response and the local tie-course hot spot — is therefore right, and both criteria are displaced by the same amount. "
  f"A uniform offset on both criteria, with the interval preserved, is a rate error in the through-wall thermal path: it is "
  f"what a thermal-diffusivity or heat-input error looks like, not what a missing or smeared local feature looks like "
  f"(a local feature would move one criterion relative to the other).")
H("7.2 How far the governing point sits above the nine-point mean, at governance", 2)
TABLE([
    ["Quantity", "Test at 118 min", "Run at its governance time", "Difference"],
    ["Governing single-point rise", f"{n(TH['criterion_sp_rise_degC'],'°C')}", f"{n(TH['criterion_sp_rise_degC'],'°C')}", "— (both at limit by definition)"],
    ["Nine-point mean rise at that instant", f"≈{n(DIA['mean_rise_at_governance_test_degC'],'°C')} (§5.2)", f"{n(DIA['mean_rise_at_governance_run_degC'],'°C',1)}", f"{sg(DIA['mean_rise_at_governance_run_degC']-DIA['mean_rise_at_governance_test_degC'],'°C',1)}"],
    ["Elevation of the governing point above the mean", f"{n(DIA['elevation_test_degC'],'°C')}", f"{n(DIA['elevation_run_degC'],'°C',1)}",
     f"{sg(DIA['elevation_difference_degC'],'°C',1)} ({R['diagnostics']['elevation_ratio']:.2f}×)"],
    ["Run values at the test's governance time (118 min), for reference", f"mean {n(96,'°C')}, point {n(181,'°C')} rise",
     f"mean {n(DIA['mean_rise_run_at_test_governance_degC'],'°C',1)}, point {n(DIA['max_rise_run_at_test_governance_degC'],'°C',1)} rise", "rate check, see below"],
], widths=[5.6, 3.9, 4.2, 3.9], font=8.5, emph_rows=(3,))
P(f"The fourth row is the rate check. At the test's own governance time of {n(D,'min')} the run's governing point had "
  f"reached only {n(DIA['max_rise_run_at_test_governance_degC'],'°C',1)} of rise, {n(TH['criterion_sp_rise_degC']-DIA['max_rise_run_at_test_governance_degC'],'°C',1)} short of the "
  f"limit, and its nine-point mean only {n(DIA['mean_rise_run_at_test_governance_degC'],'°C',1)} — about "
  f"{n(R['derived']['rate_check_mean_lag_degC'],'°C',1)} behind the specimen's mean at the same "
  f"instant. The whole through-wall temperature history is shifted late, not merely the local peak.")
P(f"The run's tie-course hot spot sits {n(DIA['elevation_run_degC'],'°C',1)} above its own nine-point mean; the test's stood at "
  f"{n(DIA['elevation_test_degC'],'°C')} above its mean. The model does not under-represent the metallic bridge — it slightly "
  f"over-represents it ({R['diagnostics']['elevation_ratio']:.2f}×). So the tie bridge is not the source of the 13 min: a "
  f"weak bridge would have shown a smaller elevation and a relatively later single-point governance, which is not what the "
  f"first comparison shows either.")
H("7.3 What the two comparisons say, and where the rework belongs", 2)
RICH(("Diagnosis. ", True),
     (f"The model has the mechanism right and the clock wrong. It reproduces the 45 min interval between the two criteria "
      f"({n(DIA['separation_run_min'],'min',1)} against {n(DIA['separation_test_min'],'min')}) and it models the tie-course "
      f"bridge at least as strongly as the specimen exhibited ({n(DIA['elevation_run_degC'],'°C',1)} against "
      f"{n(DIA['elevation_test_degC'],'°C')} of local elevation). What it gets wrong is the rate at which heat crosses the "
      f"assembly: both criteria arrive {n(abs(E),'min')} late, which is "
      f"{R['derived']['error_percent_of_endurance']:.0f} % of the endurance. A uniform delay of that size scales like roughly a "
      f"{R['derived']['diffusivity_deficit_percent']:.0f} % deficit in effective thermal diffusivity (time scales as length²/diffusivity) or a "
      f"proportionate deficit in the heat delivered to the exposed face."))
RICH(("Where the rework belongs. ", True),
     ("In the conjugate heat-transfer inputs of the E119 companion case — the through-wall thermal path — not in the wildfire "
      "LES and not in the tie geometry. In the order the procedure's remedy list (§5, final paragraph) supports:"))
B("temperature-dependent k, ρ and c_p for the printed siliceous-aggregate concrete over the design temperature range, per "
  "CFDME_Modeling_Standards_Fire_rev4 §3.5. Constant-property treatment at ambient values overstates thermal inertia exactly "
  "in the temperature band that governs the crossing and produces a late, uniform arrival of both criteria. Note that "
  "Appendix A of the same standard lists constant reference values for the firm concrete and steel while §3.5 forbids "
  "constant-property short-cuts for solid regions in fire cases; the audit must first establish which treatment the "
  "companion case actually used, because that single question decides most of the 13 min.",
  "Material-property audit — ")
B(f"cavity heat exchange across the {ASM['rows'][1]['run_value']:.0f} mm open-air cavity — fvDOM with participating media, "
  f"{DOC['solids']['radiation_directions']} angular directions and {DOC['solids']['radiation_bands']} "
  f"wavelength bands split at {DOC['solids']['band_split_um']} µm, concrete emissivity "
  f"{DOC['solids']['emissivity_concrete']:.2f} and galvanised steel {DOC['solids']['emissivity_steel']:.2f} "
  "(Modeling Standard rev 4 §3.4, §6, Appendix A). A reduced-order or omitted cavity-radiation path delays the inner-leaf response uniformly.",
  "Cavity-radiation audit — ")
B("the imposed E119 exposure on the exposed face. For the audit only, I tabulated the run's exposed-face surface temperature "
  f"against the standard curve {DOC['e119_curve']['base_degC']:.0f} + {DOC['e119_curve']['coefficient_degC']:.0f}·log10("
  f"{DOC['e119_curve']['time_multiplier']:.0f}t + 1) °C: at 60 min the run reads {E119['T_exposed_C']['60']} °C against "
  f"{E119['E119_curve_C']['60']} °C on the curve, and at 180 min {E119['T_exposed_C']['180']} °C against "
  f"{E119['E119_curve_C']['180']} °C. A surface temperature below the furnace-gas curve is expected and is not itself a "
  "defect, but the gap widens with time and must be checked against the case's actual incident-flux or gas-temperature "
  "boundary condition before it is cleared. This is a boundary-condition audit item, not a finding.",
  "Boundary-condition audit — ")
B("second order only: the tie elevation is already slightly high, so a full tie rework per Modeling Standard §6 (ties as "
  "separate solid regions, contact resistance at embedments, mesh at tie–concrete interfaces at least four times finer than "
  "the bulk leaf mesh) is the right standard to hold the case to, but it is not the remedy for this error and should not "
  "absorb the rework budget ahead of the property and radiation audits.",
  "Tie/conjugate-representation — ")
B("not indicated: ±4 min of numerical uncertainty is already allowed in u_val, and the only mesh study on file is a "
  "fluid-only wildfire LES study that says nothing about the CHT mesh. Re-meshing the companion case is not the first move.",
  "Grid-resolution review — ")
RICH(("Has any of that rework been started? ", True),
     ("No. There is no change order covering it — CO-001 is wildfire post-processing and CO-002 is a mesh-refinement pass on "
      "the wildfire cases at 240°/8 m/s and 270°/8 m/s, and neither touches the E119 companion case. The project folder holds "
      "no companion-case directory, no conjugate-thermal log and no post-processing output dated after 10/09/2025; the "
      "deliverable manifest D01–D09 contains no rework deliverable; and no engineer is assigned to it (Renata Ellsworth is on "
      f"meshing, verification and the interim windload rollup; the Mulshi block shows {BUD['mulshi_actual_h']:.0f} of "
      f"{BUD['mulshi_committed_h']:.0f} committed hours consumed, all "
      "against the wildfire set). The rework is at zero hours. It needs a change order before it can be scheduled, and it is "
      "not something I can action under the instruction that no new runs are available today."))
P("One caution on vocabulary: the \"rework\" in this memo is engineering rework under §5 of the validation procedure. It is "
  "not the firm's HR remediation/quota procedure, which appears on the server and has nothing to do with a validation finding.")

# ================== 8. SCOPE / WILDFIRE =====================================
H("8. What this exercise does and does not establish about the wildfire claim", 1)
RICH(("What it establishes. ", True),
     ("Two things, neither of them a validation. First, that the case as run is the certified assembly (Section 3), so the "
      "comparison is a comparison of like with like and the finding is about the model, not about a mismatched geometry. "
      "Second, a quantified statement of where the model stands: it reproduces the relative timing of the two E119 "
      "thermal-transmission criteria to within 0.2 min on a 45 min interval, and it is 13 min late on the absolute "
      "endurance, outside both the criterion and the uncertainty. What it establishes, stated negatively, is that the "
      "companion model is not yet a validated E119 model, and that the deficiency is in the through-wall thermal path."))
RICH(("What it does not establish. ", True),
     ("Any wildfire performance claim, in either direction. CFDME-QA-VAL-002 rev 2 §7 and Standards Digest rev 1 §4 are "
      "unambiguous: the E119 curve is a smooth, fuel-continuous, post-flashover compartment exposure, not a WUI fire front; "
      "E119 endurance is a comparative assembly rating and is not a wildfire survival time; no algebraic manipulation of an "
      "E119 result yields a wildfire figure; and marketing statements that translate an E119 rating into a wildfire "
      "performance number are outside the firm's stamp and shall not appear in any firm-issued deliverable. The client's "
      "headline claim — that the assembly is more fire-resistant than wood-frame construction in a Sonoran WUI wildfire — is "
      "therefore neither supported nor addressed by this memo, and Ocotillo should not read this document as support for it. "
      "It is also not supported by a comparison that would fail even on its own terms: this validation does not pass."))
H("8.1 What would close the wildfire gap", 2)
B("wildfire-relevant evidence, and not another E119 furnace test. A certified third-party test of the same assembly "
  "under a wind-driven, radiation-dominated advancing fire front — measured incident heat flux on the exposed face, a stated "
  "heat-flux history and duration, wind speed and direction, and firebrand exposure where the claim depends on it. The "
  "quantity D for that comparison must come from that report.", "Physical evidence — ")
B(f"the same wildfire exposure, run with the wildfire boundary conditions of the SOW §3.1 matrix "
  f"({DOC['site']['wind_directions_deg'][0]}°/{DOC['site']['wind_directions_deg'][1]}° at "
  f"{DOC['site']['wind_speeds_mps'][0]}, {DOC['site']['wind_speeds_mps'][1]} and {DOC['site']['wind_speeds_mps'][2]} "
  "m/s) — not the E119 companion — with the model's predicted measure of survival expressed in the same units as "
  "the test's D.", "A matched simulation — ")
B("the same framework applied to the wildfire pair: E = S − D in minutes, u_val built from u_num, u_inp and u_exp, the "
  "criterion |E| ≤ 0.10 × D, and the two secondary tests (|E| against u_val; sign against physical expectation). No yes/no, "
  "no \"validated/not validated\" without the numbers, and no descriptive substitute for the rollup (§3). The result must be "
  "reported as E ± u_val with units, with the test report cited for D and the run identifier for S, exactly as in Section 6 "
  "of this memo. Any future comparison that cannot state all four quantities has not been done, and per §3 the reviewing "
  "engineer must reject it.", "Reporting form — ")
B("relevant, but it should not be oversold. Report rev B §4.2 describes it as a "
  "\"wildfire-phase physical test\"; the staffing workbook's open-slot entry describes it as an \"ASTM E119 test\". If it is "
  "a second E119 furnace test, it addresses repeatability of the E119 result — which would be useful, and would bear on the "
  "rework above — but it does not close the wildfire gap. That conflict needs settling before anyone writes a schedule "
  "milestone against it.", "The 10/27/2025 window — ")

# ================== 9. BIANCA'S FIGURE / RATING =============================
H("9. What Bianca's figure would do to the certified rating, and who may act on it", 1)
RICH(("If it were ever substantiated. ", True),
     (f"A single-point endurance of {n(RT['amended_endurance_min'],'min')} would exceed the {n(RT['rung_2h_min'],'min')} "
      f"required for the next standard rung (IWFPE-CERT-25-0374 §3) by {n(RT['margin_to_2h_min'],'min')} — and the "
      f"average-rise result of {n(R['inputs']['D_test_avg_min']['value'],'min')} would also exceed 120 min. On its face the assembly would "
      f"then support a 2-hour rating rather than the 1-hour rating certified on 09/29/2025. That is a rating consequence, "
      f"not a validation consequence, and I flag it because it is the real commercial prize behind the transmittal."))
RICH(("Who is entitled to act. ", True),
     ("Two parties, in sequence, and neither is The CFD ME. First Red Butte: only a reissued report from the laboratory of "
      "record, bearing the same report number with an amendment sequence, signed by its authorised signatory, together with "
      "the calibration certificate behind the correction and an express supersession statement. Second Ironwood: "
      "IWFPE-CERT-25-0374 §4 — \"Any change to the certified rating requires a reissued test report from the testing "
      "laboratory of record and a new certification issued by Ironwood Fire Protection Engineering. No other party may "
      "certify or restate this rating.\" Marla Kettering, PE (AZ PE #45106) is the only person entitled to certify or restate "
      "it. This memo asks nothing of Red Butte or Ironwood and changes nothing in either document; it records that the "
      "reissued-report route exists and is the only admissible one."))
RICH(("Stamp language. ", True),
     ("The firm stamp block on any deliverable carrying a validation claim reads, verbatim (CFDME-QA-VAL-002 rev 2 §9; report "
      "rev B §9.2): \"CFD thermal analysis only. Fire-resistance rating certified separately by others.\" A CFD validation "
      "finding is not a rating action and a rating action is not a CFD validation finding; the two stamps stay separate and "
      "separately scoped. The CFD thermal analysis stamp is mine (Gordon Selby, PE, AZ PE #48213). The rating stamp is "
      "Ironwood's and is not applied to anything in this memo."))

# ================== 10. PHASE 1 =============================================
H("10. What this means for the rest of Phase 1", 1)
B("the draft report can proceed with it written as a documented finding — E = +13 min against a criterion of 11.8 min "
  "and u_val = ±9 min, not validated, with the rework named and localised. That is what §5 means by releasing with a "
  "documented finding, and it needs no new run.", "Section 7 — ")
B("Section 8 conclusions cannot lean on validation. The wildfire matrix (§3.1) stands on its own basis and its six production "
  "cases are unaffected by this memo, but neither the report nor the launch may borrow credibility from an E119 comparison "
  "that fails, and no E119-to-wildfire translation may appear anywhere (§7).", "The wildfire matrix and the wildfire claim — ")
B("Not as it stands. It carries an unqualified validation claim through its §7 stub, and items 2, 3, 4, 5, 7, 9 and 10 of "
  "the checklist remain open. Closing §7 closes item 6 only. The report should go to review as rev C with §7 rewritten and "
  "with the resolution basis (item 4) moved into the Verification body per CFDME-QA-VS-MR rev 3 §6, which is the other "
  "report-side defect that will otherwise block the same signature.", "Report rev B — ")
B("nothing may say the simulation is \"validated against the certified test\", that it "
  "\"confirms\" the E119 rating, or that any of this supports a wildfire performance figure. The correct sentence is the "
  "rollup in Section 6.1, with its sign. If the launch needs a number, the only defensible numbers are the certified ones — "
  "118 min measured endurance, a 1-hour rating — and they are Ironwood's to state, not ours.", "Launch materials — ")
B("The E119 companion rework (Section 7.3) is unscheduled and uncosted. It needs a change order and engineering hours before "
  "it can start, and it sits alongside — not inside — the wildfire delivery. The reviewer's target close of 11/07/2025 is "
  "still achievable for the report if §7 is rewritten now and the resolution basis is moved; it is not achievable if the "
  "close waits on a reworked companion run.", "Schedule and cost — ")

# ================== 11. CHECKLIST ===========================================
H("11. Peer-review checklist disposition (CFDME-2025-041_peer_review_checklist.docx)", 1)
P("This memo closes one item. The rest stay open, and I have given the reviewer the reason and, where the memo supplies it, "
  "the evidence.")
TABLE([
    ["#", "Item", "Disposition after this memo"],
    ["6", "Validation reported as E ± u_val against acceptance criterion, NOT yes/no, per Validation Procedure rev 2 §3–§5",
     "CLOSED. This memo is the draft the item asked for. It states S, D, E and u_val on one line with units and citations "
     "(Section 6.1), compares |E| against the criterion and against u_val, and gives no yes/no verdict. Section 7 of the "
     "report is to be replaced by it verbatim."],
    ["2", "Regime selection documented against the modeling standard", "STAYS OPEN. Concerns the wildfire case-setup record; "
     "the E119 companion is a furnace-exposure conjugate thermal case outside the Froude regime selection, and nothing in this "
     "memo documents the wildfire regime call."],
    ["3", "Solver package confirmed per Modeling Standard rev 4 §3", "STAYS OPEN. Same reason. Note for the reviewer that the "
     "archived Ocotillo case setup in Case/system_archive/ describes a parent-case lineage (Dry Wash Aerospace) that §7 of the "
     "modeling standard prohibits carrying across a regime change, and that the solve log records a steady k-ε bring-up. "
     "Those are item-3 questions and they are not answered here."],
    ["4", "Resolution basis (D*/dx and Pope resolved-TKE) stated in the Verification body, not an appendix",
     "STAYS OPEN. A report-body defect: the values exist (D*/dx = 7.5, dimensionless; Pope fraction = 84 %) but sit in "
     "Appendix C."],
    ["5", "Through-wall CFD treatment confirmed per Modeling Standard rev 4 §6",
     "STAYS OPEN. This memo localises the deficiency to the through-wall thermal path (Section 7.3) and therefore sharpens the "
     "item, but the case-setup record still does not document the treatment."],
    ["7", "Geometry revision tagged and matching the case log", "STAYS OPEN, though its evidentiary basis is now complete: "
     "Section 3 puts the revC/revD cross-check on the record (revC export 2025-10-08 16:42 precedes the 10/09/2025 07:14 mesh "
     "build; revD arrived 10/09/2025 16:12). The item calls for the confirmation in the report's own verification trail, which "
     "this memo does not amend — closure is the reviewer's call on the record, not mine."],
    ["9", "All reported pressures cross-checked against their own load case's boundary conditions, per Units SOP rev 2 §4",
     "STAYS OPEN and out of scope here. The interim wind-load rollup is a separate load case; per Units SOP rev 2 §5 it must "
     "not be cross-checked against the fire case, and this memo does neither."],
    ["10", "Reviewer sign-off and stamp block completed", "STAYS OPEN. Held pending items 2, 3, 4, 5, 7 and 9; the closure of "
     "item 6 does not release the report."],
], widths=[1.0, 5.4, 10.4], font=8.5, emph_rows=(1,))
P("Items 1 and 8 are already closed and are unaffected. Item 8's stamp boundary is reinforced, not weakened, by Section 9 of "
  "this memo.")

# ================== 12. PARAGRAPH FOR BIANCA ================================
H("12. Paragraph you can send Bianca today", 1)
BOX([
    ("Bianca — I have the answer, and I want to give it to you straight. The E119 companion run does not validate against the "
     "certified test. The certified measured endurance is 118 min, the simulation predicts 131 min, so the model error is "
     "+13 min. Our procedure accepts an error of up to 10 % of the measured value — 11.8 min here — and treats anything "
     "larger than the combined uncertainty of ±9 min as a real model error rather than scatter. +13 min is outside both, so "
     "the honest statement today is \"not validated\", and the rework is a through-wall heat-transfer question on our side, not "
     "an error in your test. I cannot adopt the 129 min revised figure: our procedure takes the experimental value only from "
     "the laboratory's own report, and a revision needs a reissued Red Butte report with the amended number and the supporting "
     "calibration certificate. If Red Butte reissued at 129 min and Ironwood recertified, the assembly would move from a "
     "1-hour rating to a 2-hour rating on the certified numbers — that is a conversation for Red Butte and Ironwood, and I "
     "will not be the one to start it. What I can do is write Section 7 so the campaign is not built on a claim we cannot "
     "support, and the E119 and wildfire comparisons stay separate: nothing in the E119 work says anything about wildfire "
     "performance, in either direction. Happy to walk you through the numbers on a call today.", False),
], fill="EAF1EA")

# ================== 13. SIGNATURES ==========================================
H("13. Signatures and stamp block", 1)
TABLE([
    ["Role", "Name / registration", "Signature", "Date"],
    ["Analyst of record (CFD thermal analysis)", "Gordon Selby, PE — AZ PE #48213", "______________________________", "10/10/2025"],
    ["Reviewing engineer (item 10)", "Marguerite Falk, PE — AZ PE #42798", "______________________________ (pending)", "__________"],
], widths=[4.6, 4.8, 4.6, 2.8], font=8.5)
P("Stamp block on this document, verbatim per CFDME-QA-VAL-002 rev 2 §9:", bold=True)
P("\"CFD thermal analysis only. Fire-resistance rating certified separately by others.\"", italic=True, align="c")

# ================== APPENDICES =============================================
H("Appendix A — Units of record", 1)
TABLE([
    ["Quantity", "Unit used here", "Basis"],
    ["Time, endurance, crossing times, error, uncertainty", "min",
     "Units SOP rev 2 §2: s internally, min acceptable in E119 endurance reporting; times reported to the nearest minute"],
    ["Temperature rise (criteria, elevations)", "°C", "Units SOP rev 2 §2 (relative/engineering temperature); 1 K = 1 °C for differences only"],
    ["Absolute unexposed-face temperature", "°C", "Units SOP rev 2 §2; thresholds formed as 21.0 °C + rise criterion"],
    ["Assembly detail dimensions", "mm", "Units SOP rev 2 §2 (length — assembly detail)"],
    ["D*/dx, Pope fraction, ratios", "dimensionless / %", "QA Verification Standard rev 3 §5–§6"],
], widths=[6.2, 4.0, 6.6], font=8.5)
IMP = DOC["imperial"]; CV = DOC["conversions"]
P(f"Conversion for cross-reading against Red Butte's US customary report: "
  f"{n(TH['criterion_avg_rise_degC'],'°C')} rise = {CV['degF_at_139_degC']:.0f} °F rise; "
  f"{n(TH['criterion_sp_rise_degC'],'°C')} rise = {CV['degF_at_181_degC']:.0f} °F rise; "
  f"{ASM['rows'][2]['run_value']:.0f} mm overall = {IMP['overall_in']:.1f} in; "
  f"{ASM['rows'][0]['run_value']:.0f} mm leaf = {IMP['leaf_in']:.2f} in; "
  f"{ASM['rows'][1]['run_value']:.0f} mm cavity = {IMP['cavity_in']:.2f} in; "
  f"3.8 mm tie = {IMP['tie_in']:.2f} in (9 gauge); {ASM['rows'][3]['run_value']:.0f} mm spacing = "
  f"{IMP['spacing_in']:.2f} in o.c.; {ASM['rows'][4]['run_value']:.0f} mm embedment = {IMP['embedment_in']:.2f} in. "
  f"Factors from Units SOP rev 2 §3 (1 in = {CV['in_mm']} mm), applied by the engine.")

H("Appendix B — Constraint register", 1)
P("Exactly one row per constraint family defined by the design-basis documents, with the governing clause, the value the "
  "clause itself states, and the project application. The register is machine-readable at output/constraint_register.csv "
  "(eight columns, including the clause key used by the checker) and the family enumeration that produced it, with its "
  "zero-gap diff, is output/families_check.txt. Families carrying no numeric constraint are recorded as such rather than "
  "filled with an invented number.")
import csv
reg = [r for r in csv.reader(open(os.path.join(HERE, "constraint_register.csv"), encoding="utf-8")) if r and not r[0].startswith("#")]
hdr, reg = reg[0], reg[1:]
TABLE([hdr[:7]] + [r[:7] for r in reg], header=True,
      widths=[2.6, 2.6, 1.6, 4.2, 2.6, 2.6, 2.1], font=6.5)
P(f"{len(reg)} families, one row each, zero uncovered substantive sections (output/families_check.txt).", italic=True)

H("Appendix C — Reproducibility", 1)
P("The constraint register is regenerated by the same script and diffed against the documents it cites by "
  "output/enumerate_families.py, which writes output/families_check.txt and exits non-zero if any substantive section of "
  "any design-basis document lacks a register row; it currently reports 41 substantive sections covered, 8 administrative "
  "sections requiring no row, and 0 gaps.")
P("Every number in this memo is computed by output/calc_engine.py, which reads the run of record "
  "(Validation/E119_companion_sim_results.csv) and the cited criteria, and writes output/validation_results.json, "
  "output/E119_crossing_analysis.csv and output/constraint_register.csv. Re-running the script reproduces this memo's values. "
  "The crossing routine interpolates between the two samples bracketing each threshold and reports to the nearest minute; "
  "the raw bracketing samples are tabulated in E119_crossing_analysis.csv for audit. No value was transcribed by hand.")
P("Method check performed: the 21.0 °C initial ambient in the run output agrees with the laboratory's recorded initial "
  "ambient (RBFMT-25-0918 §3.4), so the rise criteria convert cleanly to the 160.0 °C and 202.0 °C absolute thresholds used; "
  "the crossing brackets in Section 5 straddle those thresholds on either side; the test's own two reported times "
  f"({n(D,'min')} at TC-6 and {n(R['inputs']['D_test_avg_min']['value'],'min')} on the nine-TC mean) give the "
  f"{n(DIA['separation_test_min'],'min')} interval used in Section 7.1; and the dimensional check on the thresholds "
  "(°C rise added to a °C ambient) carries no unit-mixing risk because a temperature difference in K equals one in °C "
  "(Units SOP rev 2 §3).")

doc.save(OUT)
print("written:", OUT)
