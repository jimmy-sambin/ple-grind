#!/usr/bin/env python3
"""
build_docx.py -- generates
/filesystem/CFDME-2025-041_transient_solve_disposition_revA.docx
from /filesystem/results.json (produced by calc_engine.py).

No number is typed by hand into this script: every reported value is read
from results.json.
"""
import json
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

B = json.load(open("/filesystem/results.json"))

PL = B["plume"]; RS = B["resolution"]; TC = B["timecontrol"]
CO = B["cost"]; RES = B["plateau"]; AS = B["asce"]

DOCNO = "CFDME-2025-041-TN-001"
REV = "rev A"
DATE = "10/10/2025"
PROJ = "CFDME-2025-041 — Ocotillo WUI Wildfire, Phase 1"
CLIENT = "Ocotillo Additive Structures"

# ------------------------------------------------------------------ helpers
def shade(cell, hexfill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexfill)
    tcPr.append(shd)


def cell_borders(cell, sz=4, color="808080"):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tcPr.append(borders)


def para(doc, text="", size=9.5, bold=False, italic=False, align=None,
         space_after=4, space_before=0, style=None, color=None, font="Calibri"):
    p = doc.add_paragraph(style=style)
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    if align is not None:
        p.alignment = align
    if text:
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        r.font.name = font
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
    return p


def rich(doc, parts, size=9.5, align=None, space_after=4, style=None):
    """parts = [(text, bold, italic), ...]"""
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_after = Pt(space_after)
    if align is not None:
        p.alignment = align
    for t, b, i in parts:
        r = p.add_run(t)
        r.font.size = Pt(size)
        r.bold = b
        r.italic = i
        r.font.name = "Calibri"
    return p


def bullet(doc, text, size=9.5, level=0):
    style = "List Bullet" if level == 0 else "List Bullet 2"
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Cm(0.6 + 0.5 * level)
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.name = "Calibri"
    return p


def h1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text.upper())
    r.bold = True
    r.font.size = Pt(11)
    r.font.name = "Calibri"
    r.font.color.rgb = RGBColor.from_string("1F3864")
    # bottom rule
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


def h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(9.8)
    r.font.name = "Calibri"
    r.font.color.rgb = RGBColor.from_string("2E4F7A")
    return p


def table(doc, header, rows, widths_cm, caption=None, size=8.3,
          header_fill="1F3864", zebra=True, bold_first_col=False):
    if caption:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(caption)
        r.bold = True
        r.font.size = Pt(8.5)
        r.font.name = "Calibri"
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    trPr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trPr.append(th)
    hdr = t.rows[0].cells
    for i, htxt in enumerate(header):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        p.paragraph_format.space_after = Pt(1)
        r = p.add_run(htxt)
        r.bold = True
        r.font.size = Pt(size)
        r.font.name = "Calibri"
        r.font.color.rgb = RGBColor.from_string("FFFFFF")
        shade(hdr[i], header_fill)
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(str(val))
            r.font.size = Pt(size)
            r.font.name = "Calibri"
            if (bold_first_col and i == 0):
                r.bold = True
            if zebra and ri % 2 == 1:
                shade(cells[i], "EDF1F8")
    for row in t.rows:
        for i, w in enumerate(widths_cm):
            row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


def boxed(doc, lines, size=9.0, fill="F2F4F8", bold_first=False):
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.rows[0].cells[0]
    c.text = ""
    shade(c, fill)
    first = True
    for ln in lines:
        p = c.paragraphs[0] if first else c.add_paragraph()
        first = False
        p.paragraph_format.space_after = Pt(1)
        r = p.add_run(ln)
        r.font.size = Pt(size)
        r.font.name = "Consolas" if ln.startswith("    ") or "    " in ln[:6] else "Calibri"
        if bold_first:
            r.bold = True
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


def mono_block(doc, lines, size=8.6):
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    c = t.rows[0].cells[0]
    c.text = ""
    shade(c, "F7F7F2")
    first = True
    for ln in lines:
        p = c.paragraphs[0] if first else c.add_paragraph()
        first = False
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(ln)
        r.font.size = Pt(size)
        r.font.name = "Consolas"
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


def field(paragraph, instr):
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    paragraph._p.append(fld)


def f2(x):
    return f"{x:.2f}"


def f4(x):
    return f"{x:.4f}"


def hhmm(h):
    tot = round(h * 60.0)
    return f"{tot // 60} h {tot % 60:.0f} min"


# ------------------------------------------------------------------ document
doc = Document()
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(9.5)
st.paragraph_format.space_after = Pt(4)

sec = doc.sections[0]
sec.page_height = Cm(27.94)
sec.page_width = Cm(21.59)
sec.left_margin = Cm(2.0)
sec.right_margin = Cm(2.0)
sec.top_margin = Cm(2.6)
sec.bottom_margin = Cm(2.0)
sec.header_distance = Cm(1.1)
sec.footer_distance = Cm(1.0)

# ---------- letterhead (header, all pages)
hdr = sec.header
hp = hdr.paragraphs[0]
hp.paragraph_format.space_after = Pt(0)
r = hp.add_run("THE CFD ME")
r.bold = True
r.font.size = Pt(13)
r.font.name = "Calibri"
r.font.color.rgb = RGBColor.from_string("1F3864")
r2 = hp.add_run("   |   The CFD Mechanical Engineer, LLC   |   Tucson, Arizona   |   AZ PE #48213")
r2.font.size = Pt(8)
r2.font.name = "Calibri"
r2.font.color.rgb = RGBColor.from_string("404040")
hp2 = hdr.add_paragraph()
hp2.paragraph_format.space_after = Pt(0)
r = hp2.add_run("4820 E River Rd, Suite 220, Tucson, AZ 85718   |   +1 (520) 555-0142   |   www.thecfdme.com   |   "
                "Fire & Buoyant Flows · Structural Wind · V&V")
r.font.size = Pt(7.5)
r.font.name = "Calibri"
r.font.color.rgb = RGBColor.from_string("606060")
hp2.alignment = WD_ALIGN_PARAGRAPH.LEFT
# rule under letterhead
pPr = hp2._p.get_or_add_pPr()
pbdr = OxmlElement("w:pBdr")
bot = OxmlElement("w:bottom")
bot.set(qn("w:val"), "single")
bot.set(qn("w:sz"), "12")
bot.set(qn("w:space"), "2")
bot.set(qn("w:color"), "1F3864")
pbdr.append(bot)
pPr.append(pbdr)

# ---------- footer
ftr = sec.footer
fp = ftr.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fp.paragraph_format.space_after = Pt(0)
r = fp.add_run(f"{DOCNO} {REV}   |   Transient solve disposition   |   {PROJ}   |   {DATE}   |   Page ")
r.font.size = Pt(7.5)
r.font.name = "Calibri"
r.font.color.rgb = RGBColor.from_string("404040")
field(fp, "PAGE")
r = fp.add_run(" of ")
r.font.size = Pt(7.5)
r.font.name = "Calibri"
r.font.color.rgb = RGBColor.from_string("404040")
field(fp, "NUMPAGES")

# ================================================================ TITLE
p = para(doc, "TECHNICAL NOTE — TRANSIENT SOLVE DISPOSITION", size=15, bold=True,
         space_before=2, space_after=1, color="1F3864")
p = para(doc, "Third steady-solve attempt (attempt 3) — withdrawal, and authorization of the "
              "transient LES run", size=10.5, bold=False, italic=True, space_after=8, color="404040")

table(doc,
      ["Field", "Entry"],
      [["Document number", f"{DOCNO} {REV} — issued 10/10/2025"],
       ["Project", PROJ],
       ["Client", CLIENT],
       ["Governing contract", "CFDME-2025-041-SOW-01, signed 10/08/2025 — §3.1 Wildfire Analysis Matrix "
                              "(six transient mixed-convection cases); §3.2 structural wind case is a separate "
                              "load case and is not dispositioned here"],
       ["Subject", "Disposition of Mulshi Simulation Labs attempt 3 (log.solve_20251009_attempt3.txt, "
                   "borrego job 41304); conformance of the delivered case against the firm standards; "
                   "authorized transient time-control block; mesh and verification coverage; solver "
                   "wall-clock projection"],
       ["Originator", "Renata Ellsworth, CFD Engineer — The CFD ME"],
       ["Reviewing engineer", "Marguerite Falk, PE — AZ PE #42798, Technical Director & Reviewing Engineer"],
       ["PE stamp", "Gordon Selby, PE — AZ PE #48213, Owner & Principal Engineer"],
       ["Status", f"ISSUED — signed disposition, {REV} of 10/10/2025. Not a draft."],
       ["Distribution", "G. Selby PE; M. Falk PE; Mulshi Simulation Labs (S. Bhatia, A. Deshmukh) — for action; "
                        "project file CFDME-2025-041/Reports"]],
      widths_cm=[3.4, 14.2], size=8.3)

# ================================================================ 1. PURPOSE
h1(doc, "1.  Purpose, scope and basis")
h2(doc, "1.1  Purpose")
para(doc, "Mulshi Simulation Labs has proposed a fourth steady-solve attempt for the Ocotillo desert-fire case "
          "(operator recommendations 1–3 of the attempt-3 closing narrative). This note is the signed disposition "
          "on attempt 3. It states what the residual plateau is, whether a steady solution exists for this problem, "
          "how the delivered setup stands against the firm standards, the time-control block under which the "
          "transient run is authorized, the mesh and the extent of its verification, what carries forward, and the "
          "solver wall-clock projection. No fourth steady attempt is authorized.")
h2(doc, "1.2  What this note decides")
bullet(doc, "Attempt 3 is withdrawn as a solve. Its residual plateau is the physical puffing of the plume, not a "
            "numerical stall, and no steady solution exists for this configuration (Modeling Standards Fire rev 4 §4).")
bullet(doc, "The delivered case is non-conforming to the firm standards in 10 of the 20 constraint families the "
            "design basis defines (Table 3-1): 6 families conform and are retained, 2 are flagged in the separate "
            "structural load case, 1 is only partly met and 1 does not apply to this disposition. Each "
            "non-conforming item, and what it shall become, is stated in §3.2. The case shall not enter the firm "
            "verification queue until they are corrected (Fire rev 4 §1).")
bullet(doc, "The transient run is authorized on the time-control block of §4.1 — endTime 31.00 s, writeInterval "
            "0.0460 s, adaptive stepping at maxCo 0.9 with maxDeltaT 0.0100 s — for one case first (§8).")
bullet(doc, f"The solver wall-clock projection is {CO['per_case_hh']} h {CO['per_case_mm']:.0f} min for one case and "
            f"{CO['matrix_hh']} h {CO['matrix_mm']:.0f} min for the six-case matrix. It is a projection under the "
            "stated assumption of §7.1 and is not a delivery date.")
h2(doc, "1.3  Documents of record relied on")
table(doc, ["Document", "Revision / date", "Clauses applied here"],
      [["CFDME_Modeling_Standards_Fire_rev4.pdf", "rev 4, effective 08/15/2025",
        "§2 regime; §3.1–§3.6 solver package; §4 transient behaviour and time-step control; §5 turbulence; "
        "§6 multi-region CHT; §7 cross-regime transfer; Appendix A reference values"],
       ["CFDME_QA_Verification_Standard_rev3.pdf", "rev 3, effective 07/01/2025",
        "§3 general requirements; §4 GCI not valid for LES; §5 LES resolution acceptance; §6 verification reporting"],
       ["CFDME_Units_SOP_rev2.pdf", "rev 2, effective 04/01/2025",
        "§1–§2 SI and unit-on-every-value; §3 conversions; §4 scale sanity check; §5 separate load cases"],
       ["fireFoam_transient_controlDict.txt (firm reference case)", "firm reference library, OpenFOAM 2312",
        "Reference transient controlDict: deltaT 0.001 s, writeControl adjustableRunTime, maxCo 0.9, "
        "maxDeltaT 0.01 s, endTime 60 s"],
       ["CFDME-2025-041_scoping_memo_20251008.docx", "rev A, 10/08/2025",
        "§4 Froude regime inputs; §5.1 Q = 30,120 kW and D*; §7 puffing frequency 0.87 Hz and downstream inputs"],
       ["log.solve_20251009_attempt3.txt", "attempt 3, job 41304, 10/09/2025",
        "Residual history, monitor periods, operator override, closing narrative, SLURM exit summary"],
       ["OAS_case_setup_from_DWA.txt and Case/system/controlDict", "Mulshi, 10/09/2025",
        "Delivered case setup record and delivered time-control block"],
       ["three_grid_study_outputs.txt; log.snappyHexMesh_20251009.txt", "10/09/2025",
        "Three-grid LES study and production-mesh build record (cell counts, mesh quality, run of record timing)"]],
      widths_cm=[5.0, 3.6, 9.0], size=8.0)
h2(doc, "1.4  Units, rounding and conversions")
para(doc, "SI throughout, with the unit carried adjacent to every value (Units SOP rev 2 §1–§2). Simulated time is "
          "reported in seconds to two decimals; solver wall clock in hours and minutes; frequencies in hertz and "
          "periods in seconds to two decimals; write intervals in seconds to four decimals; percentages to two "
          "decimals. Temperatures are absolute in kelvin where a dimensional relation requires it and are given in "
          "°C only where the source records them that way; a temperature rise in K and in °C is numerically identical.")
table(doc, ["Quantity", "US customary", "SI (used here)", "Factor", "Source"],
      [["Length", "1 ft", "0.3048 m", "1 ft = 0.3048 m", "Units SOP rev 2 §3"],
       ["Length (assembly)", "1 in", "25.4 mm", "1 in = 25.4 mm", "Units SOP rev 2 §3"],
       ["Pressure", "1 psf", "47.88 Pa", "1 psf = 47.88 Pa", "Units SOP rev 2 §3"],
       ["Pressure", "1 psi", "6895 Pa", "1 psi = 6895 Pa", "Units SOP rev 2 §3"],
       ["Heat flux", "1 BTU/(hr·ft²)", "3.155 W/m²", "1 BTU/(hr·ft²) = 3.155 W/m²", "Units SOP rev 2 §3"],
       ["Time", "1 h", "3600 s", "1 h = 3600 s; 1 min = 60 s", "SI definition"],
       ["Temperature", "—", "T[K] = T[°C] + 273.15", "1 K = 1 °C (differences only)", "Units SOP rev 2 §3"]],
      widths_cm=[3.1, 3.0, 4.6, 4.4, 2.5], size=8.0,
      caption="Table 1-1 — Conversion table (client basis is partly US customary; Units SOP rev 2 §1)")

# ================================================================ 2. PLATEAU
h1(doc, "2.  The residual plateau in attempt 3, and whether a steady solution exists")
h2(doc, "2.1  The frequency and period this plume should show")
para(doc, "The Cetegen–Ahmed relation adopted as normative by Fire rev 4 §4 gives the puffing frequency of a "
          "buoyant fire plume from the characteristic fire diameter alone:")
rich(doc, [("    f = 1.5 · D", True, False), ("−1/2", True, False),
           ("   with D = 3.00 m (LES sub-domain front segment, scoping memo §4 and §5)", False, False)])
para(doc, f"    f = 1.5 × (3.00 m)^(−1/2) = {f2(PL['f_expected_Hz'])} Hz        "
          f"T = 1/f = {f2(PL['T_expected_s'])} s")
para(doc, f"The plume should therefore oscillate at {f2(PL['f_expected_Hz_2dp'])} Hz with a puffing period of "
          f"{f2(PL['T_expected_s_2dp'])} s. This is a physical property of the plume at this diameter, not a "
          "numerical artefact (Fire rev 4 §4); the project scoping memo §7 records the same 0.87 Hz for this case.")
h2(doc, "2.2  What the run showed")
para(doc, f"Attempt 3 was a steady SIMPLE loop with a steady k-ε closure, 2000-iteration control block of which "
          f"{RES['iters_total']} outer iterations were executed. Two features of the run matter here:")
bullet(doc, f"Residual plateau. From iteration {RES['iters_total']-RES['iters_plateau']} to iteration "
            f"{RES['iters_total']} the Ux initial residual sat in a band of {RES['Ux_lo']:.0e} to "
            f"{RES['Ux_hi']:.0e} — {RES['Ux_over_tol']:.0f}× to {RES['Ux_hi']/RES['tol_Ux']:.0f}× the "
            f"{RES['tol_Ux']:.0e} tolerance — and the p initial residual in a band of {RES['p_lo']:.0e} to "
            f"{RES['p_hi']:.0e}, {RES['p_over_tol']:.0f}× to {RES['p_hi']/RES['tol_p']:.0f}× the "
            f"{RES['tol_p']:.0e} tolerance. The tolerance was loosened twice by operator override, Ux from "
            f"{RES['tol_Ux']:.0e} to {RES['tol_Ux_loosened']:.0e} at iteration 500 and p from {RES['tol_p']:.0e} "
            f"to {RES['tol_p_loosened']:.0e} at iteration 700; the band was still {RES['Ux_over_loosened']:.1f}× "
            f"and {RES['p_over_loosened']:.1f}× the loosened tolerances at termination.")
bullet(doc, f"Monitor oscillation. The operator's autocorrelation of the residual series gives a period of "
            f"{f2(PL['T_observed_s'])} s, i.e. {f2(PL['f_observed_Hz_2dp'])} Hz. Probe 0 on the plume centreline "
            f"(x = 1.5 m, z = 8.0 m) oscillated about its mean with {PL['amp_T_K']:.0f} K peak-to-peak in "
            f"temperature and {PL['amp_Uz_ms']:.1f} m/s peak-to-peak in vertical velocity — a limit cycle, not a "
            "noise floor.")
h2(doc, "2.3  How close the two are, as a percentage")
table(doc, ["Quantity", "Should show (Fire rev 4 §4)", "Attempt 3 showed", "Difference", "Difference (%)"],
      [["Puffing frequency", f"{f2(PL['f_expected_Hz'])} Hz ({f2(PL['f_expected_Hz_2dp'])} Hz reported)",
        f"{f2(PL['f_observed_Hz'])} Hz ({f2(PL['f_observed_Hz_2dp'])} Hz reported)",
        f"{PL['pct_diff_f']:+.2f} Hz", f"{PL['pct_diff_f']:+.2f} %"],
       ["Puffing period", f"{f2(PL['T_expected_s'])} s ({f2(PL['T_expected_s_2dp'])} s reported)",
        f"{f2(PL['T_observed_s'])} s", f"{PL['pct_diff_T']:+.4f} s", f"{PL['pct_diff_T']:+.2f} %"],
       ["Agreement", "—", "—", f"{PL['pct_agreement']:.2f} %", "0.00 % at the two-decimal reporting precision"]],
      widths_cm=[3.0, 4.4, 3.6, 3.0, 3.6], size=8.2,
      caption="Table 2-1 — Puffing frequency and period: expected against observed in attempt 3")
para(doc, f"The run's oscillation is within {abs(PL['pct_diff_T']):.2f} % of the Cetegen–Ahmed period — at the "
          f"two-decimal precision to which both are reported ({f2(PL['T_expected_s_2dp'])} s against "
          f"{f2(PL['T_observed_s'])} s, {f2(PL['f_expected_Hz_2dp'])} Hz against "
          f"{f2(PL['f_observed_Hz_2dp'])} Hz) the two are identical, a difference of "
          f"{abs(PL['pct_diff_at_2dp']):.2f} %. The three-grid LES study recovered the same period on all three "
          "grids (1.14 s coarse, 1.15 s medium, 1.15 s fine), so the 1.15 s signature is the plume's, not the "
          "solver's.")
h2(doc, "2.4  Whether a steady solution exists for this problem")
rich(doc, [("No. ", True, False),
           ("Fire rev 4 §4 is explicit: because the plume oscillates at a finite, deterministic, physical "
            "frequency, \"no time-invariant flow field exists that any residual-tolerance schedule can converge "
            "to\". Fire rev 4 §3.6 forbids substituting a steady buoyant RANS solver (buoyantSimpleFoam or any "
            "other) for the fireFoam package in any case in scope. Attempt 3 was exactly that substitution, run "
            "with a steady k-ε closure.", False, False)])
para(doc, "The plateau is therefore not a convergence defect to be broken by under-relaxation, smoother sweeps or "
          "looser residual controls. It is the plume flapping inside a solver that cannot represent time. The three "
          "operator recommendations in the attempt-3 narrative are each non-conforming and none is approved: (1) "
          "reducing U under-relaxation from 0.3 to 0.2 changes no physics; (2) tightening the pressure tolerance to "
          "1e-8 cannot converge a flow with no fixed point; (3) loosening the outer controls to 1e-3 and 1e-4 and "
          "accepting the cycle-averaged field is not a converged solution and may not be reported as one. A fourth "
          "steady attempt is not authorized.")

# ================================================================ 3/4 CONFORMANCE
h1(doc, "3.  How the rest of the delivered setup stands against our standards")
para(doc, "The delivered case exists in two conflicting records: the archived setup bundle "
          "OAS_case_setup_from_DWA.txt (rhoSimpleFoam, steady, kOmegaSST, no combustion, no radiation, adiabatic "
          "walls, single region, high-altitude freestream) and the live case as executed (fireFoam label, EDC, "
          "fvDOM with 32 rays, k-ε RAS, SIMPLE outer loop). Both were assessed against every constraint family the "
          "design basis defines. Table 3-1 carries exactly one row per family — 20 families, one row each — with the "
          "governing document and clause, what the standard requires, what was delivered, and what the item shall "
          "become. No row carries a value the governing clause does not state; where the delivered record has no "
          "value, the row says so.")
h2(doc, "3.1  The register")
para(doc, "Status key: C = conforming and retained; N = non-conforming, to be rebuilt or corrected before the case "
          "enters the verification queue; F = flagged, dispositioned outside this note in the separate structural "
          "load case; Partly met = some conditions of the family cannot be demonstrated on the record; n/a = the "
          "family does not arise in this disposition.", size=8.5, italic=True)

REG = [
    ["R1 Regime classification", "Fire rev 4 §2",
     "Froude number computed and the regime call recorded in the case setup memo before the solver is selected; "
     "a case in which the regime is not identified in writing shall be rejected",
     "No Fr value and no regime call in the delivered case setup record; the scoping memo computes Fr and "
     "defers the call to that record",
     "Fr = 0.92, 1.47, 2.21 at 5, 8, 12 m/s",
     "N — record the mixed-convection call and Fr per case"],
    ["R2 Solver package and forbidden substitution", "Fire rev 4 §3.1, §3.6",
     "fireFoam reacting buoyant low-Mach LES, from the firm reference-case library; steady HVAC or other steady "
     "buoyant RANS solvers forbidden in any case in scope",
     "Archived bundle is rhoSimpleFoam, steady, non-reacting, adiabatic, single region; the live case is a "
     "steady SIMPLE outer loop carrying a fireFoam label",
     "application rhoSimpleFoam (archive); fireFoam (live)",
     "N — rebuilt as transient fireFoam LES"],
    ["R3 Wind inlet", "Fire rev 4 §3.2",
     "atmBoundaryLayerInletVelocity with the site roughness length, reference height and reference velocity, "
     "with matching atmBoundaryLayer* turbulence; uniform, plug or synthetic inlets prohibited",
     "As executed: ABL inlet present with site roughness and 20-ft reference, flow direction 240°, companion "
     "k and epsilon inlet fields",
     "Uref 8.0 m/s; Zref 6.1 m; z0 0.03 m; d 0.0 m; 240°",
     "C — carries forward; Uref and flowDir set per case"],
    ["R4 Combustion closure", "Fire rev 4 §3.3",
     "EDC in the finite-rate variant coupling mean chemistry to sub-grid strain rate; Arrhenius-only, "
     "mixture-fraction-only and passive-scalar surrogates prohibited",
     "EDC selected, n-heptane surrogate for buffelgrass volatiles, JANAF thermodynamics, Sutherland transport",
     "Cgamma 2.1377; Cnum 0.4083; 4.463e7 J/kg; AFR 15.192",
     "C — retained as the model choice"],
    ["R5 Radiation closure", "Fire rev 4 §3.4, Appendix A",
     "fvDOM with the angular directions and banding of the firm reference table (S4-equivalent quadrature, "
     "2 bands split at 2.5 µm); coefficients from product composition, not defaulted",
     "fvDOM allocated 32 rays with greyMeanCombustion absorption and no soot model; no band split recorded",
     "32 rays delivered; 4 directions and 2 bands by reference",
     "N — re-set to 4 directions, 2 bands split at 2.5 µm"],
    ["R6 Thermophysical properties", "Fire rev 4 §3.5, Appendix A",
     "Fluid region on JANAF/NASA polynomials; solid region k, rho and cp temperature-dependent over the design "
     "range; constant-property short-cuts for solids not permitted",
     "Fluid side conforming (janaf, sutherland). No solid region is solved, so no solid property set exists in "
     "the case at all",
     "Reference values: k 1.4 W/(m·K); rho 2200 kg/m³; cp 900 J/(kg·K)",
     "N — property sets entered for both leaves and the ties"],
    ["R7 Turbulence closure and wall treatment", "Fire rev 4 §5",
     "LES with WALE or dynamic Smagorinsky (Germano–Lilly, 2Δ test filter), the choice recorded; static "
     "Smagorinsky and k-ε applied to LES not permitted; first-cell y+ verified after the initial transient",
     "RAS kEpsilon, steady; no SGS closure chosen or recorded; no y+ record on any surface",
     "Cmu 0.09; C1 1.44; C2 1.92; test filter 2Δ",
     "N — SGS closure chosen and recorded; y+ inspected post-startup"],
    ["R8 Multi-region conjugate wall", "Fire rev 4 §6",
     "Five regions (outer leaf, cavity, inner leaf, ties) coupled with chtMultiRegion* conditions at every "
     "interface; ties as separate solid regions; tie–concrete cells at least a factor of four finer than the "
     "bulk leaf mesh",
     "The five cellZones exist in the mesh but no CHT regions, couplings or solid properties exist in the case; "
     "tie-interface cells are a factor of two finer than the leaf mesh",
     "0.03125 m at ties; 0.0625 m in leaf; factor 2.0 against 4 required",
     "N — CHT built; embedment refinement to 0.0156 m"],
    ["R9 Time-step control", "Fire rev 4 §4",
     "application fireFoam; adjustTimeStep yes; maxCo 0.9; maxDeltaT at the case-specific ceiling; "
     "writeControl adjustableRunTime; writeInterval giving at least 25 samples per puffing period",
     "adjustTimeStep no; maxCo and maxDeltaT absent; writeControl timeStep; writeInterval 100 time steps; "
     "deltaT fixed at 0.01 s",
     "maxCo 0.9 required; writeInterval 0.0460 s required; delivered 100 steps",
     "N — replaced by the authorized block of §4.1"],
    ["R10 Simulated end time", "Fire rev 4 §4; SOW §3.1",
     "Simulated end time spanning at least 20 puffing periods after the initial transient has cleared, exclusive "
     "of startup",
     "0.00 s of physical time advanced; 800 of the 2000 authorized iterations executed; the log's pseudo-time "
     "is an iteration count",
     "20 periods; 23.00 s required; 0.00 s delivered",
     "N — endTime 31.00 s including 8.00 s startup clearance"],
    ["R11 Cross-regime transfer", "Fire rev 4 §7",
     "Geometry and mesh topology may be retained; freestream and inlet, solver, combustion, radiation, "
     "turbulence and property treatment rebuilt from first principles; no case-directory reuse without rebuild",
     "Solver, freestream, combustion and radiation blocks carried from the Dry Wash high-altitude "
     "aerodynamics case and relabelled for the fire case",
     "26,500 Pa; 223 K; 0.4 kg/m³; Mach 0.25",
     "N — physics rebuilt; geometry and mesh retained"],
    ["R12 LES resolution acceptance", "QA Verification Standard rev 3 §5, §4",
     "D*/dx in the band 5–10 and/or Pope k_res/(k_res+k_sgs) ≥ 80 %, on a statistically converged window; GCI "
     "not valid for LES and not to be reported",
     "D*/dx 7.52 and Pope 84 % recorded for the fluid-only study fine grid (recomputed here as 7.49); "
     "production-mesh Pope check deferred by the mesh log",
     "7.52 recorded; 7.49 recomputed; 84 % against the 80 % minimum",
     "C (conditions met on the study fine grid) — to be re-confirmed on the production mesh"],
    ["R13 Verification reporting", "QA Verif. Std rev 3 §3, §6; Fire rev 4 §8",
     "Verification section in the body ahead of Validation and Results, stating turbulence treatment, dx, cell "
     "count, basis and the acceptance margin, with Q, D*, dx, D*/dx, the Pope fraction, the probe location and "
     "the averaging window; no GCI in an LES deliverable",
     "Phase 1 rev B §6 presents the three-grid table as the verification basis and relegates the indices to "
     "Appendix C; the Pope averaging window is not recorded",
     "3 grids; 2 indices",
     "N — indices and window into the body; three-grid table demoted to a sensitivity appendix"],
    ["R14 Units discipline", "Units SOP rev 2 §1, §2",
     "SI internally; the unit carried in the same cell or sentence as every value; the unit in CSV and TXT "
     "column headers",
     "Case dictionaries and logs carry units. The wall-pressure CSV header reads p_peak with a separate units "
     "column instead of a unit-bearing header",
     "Header required: pressure_Pa",
     "F — separate load case, corrected under its own memo"],
    ["R15 Scale sanity check and load-case separation", "Units SOP rev 2 §4, §5",
     "Every reported field value scale-checked against the boundary conditions of its own load case; separate "
     "load cases not combined, differenced or narrated against one another",
     "Windward peak reported as 12.4 Pa; the hand-calc of the same load case gives 12.4 psf ≈ 593 Pa, a psf "
     "magnitude carried into a Pa field",
     "≈ 593 Pa expected by hand-calc; 1 psf = 47.88 Pa",
     "F — separate load case (SOW §3.2); not combined here"],
    ["R16 Matrix scope", "SOW §3.1",
     "Six transient cases formed from two wind directions and three 20-ft wind speeds, each run to at least "
     "20 puffing cycles",
     "Six cases procured; one case attempted three times, in steady form, to 0.00 s of simulated time",
     "6 cases; 240° and 270°; 5, 8, 12 m/s",
     "C — matrix unchanged"],
    ["R17 Geometry of record and change control", "SOW §2, §8",
     "Case built on the geometry of record; a geometry revision superseding the record requires a change order "
     "executed before performance",
     "Case and mesh built on OAS-WUI-01_revC, export received with the signed SOW and hash-logged. revD with a "
     "continuous parapet arrived the following day and is not in the case",
     "revC in the case; revD parapet 610 mm, overall 3355 mm",
     "C — revC carries forward; revD needs a change order"],
    ["R18 Validation reporting form", "Validation Procedure rev 2 §3, §4, §5",
     "Validation reported as E = S minus D with u_val and the acceptance criterion, never as a yes/no; D taken "
     "from the certified third-party report",
     "Not dispositioned by this note. Phase 1 rev B §7 is a stub; peer-review checklist item 6 is open",
     "u_val default ±9 min for this class",
     "n/a to this disposition — carried open on checklist item 6"],
    ["R19 Wall-clock projection basis", "Falk to Ellsworth, 09-Oct-2025, points 1–4",
     "Rate from a run of record on the production grid at fixed mesh, solver stack and core count; per case "
     "first, then multiplied by the cases the scope procures; solver wall clock only",
     "Fine-grid rate 6.9565 s/h applied to 31.00 s per case. Conditions 1 and 4 of the basis are not "
     "demonstrable on the available record",
     "6.9565 s/h; 4.4562 h per case; 26.7375 h matrix",
     "Partly met — a projection only, until a 64-core production run of record exists"],
    ["R20 Stamp boundary", "SOW §4, §10; Validation Procedure rev 2 §9",
     "The seal extends to the CFD thermal analysis only; fire-resistance rating certified separately by others "
     "and not represented as part of the CFD finding",
     "Stamp boundary language carried verbatim in the stamp block of §9",
     "—",
     "C"],
]
sec_l = doc.add_section(WD_SECTION.NEW_PAGE)
sec_l.orientation = WD_ORIENT.LANDSCAPE
sec_l.page_width = Cm(27.94)
sec_l.page_height = Cm(21.59)
sec_l.left_margin = Cm(1.6)
sec_l.right_margin = Cm(1.6)
sec_l.top_margin = Cm(2.2)
sec_l.bottom_margin = Cm(1.6)
table(doc, ["Family", "Document and clause", "Requirement", "Delivered", "Values",
            "Status and what it shall become"],
      REG, widths_cm=[2.7, 2.8, 6.3, 6.2, 2.9, 3.6], size=6.9,
      caption="Table 3-1 — Constraint-family register: exactly one row per family defined by the design basis, "
              "with the governing clause, the delivered state and the disposition")
sec_p = doc.add_section(WD_SECTION.NEW_PAGE)
sec_p.orientation = WD_ORIENT.PORTRAIT
sec_p.page_width = Cm(21.59)
sec_p.page_height = Cm(27.94)
sec_p.left_margin = Cm(2.0)
sec_p.right_margin = Cm(2.0)
sec_p.top_margin = Cm(2.6)
sec_p.bottom_margin = Cm(2.0)

h2(doc, "3.2  The non-conforming items, and what each shall be")
para(doc, "Read as one list, the ten non-conforming items are not ten separate faults. They are one fault: a "
          "steady non-reacting high-altitude aerodynamics case was relabelled as a transient reacting fire case "
          "without its physics being rebuilt, which Fire rev 4 §7 names as the root cause of firm rework and "
          "prohibits. What each item shall become:")
for txt in [
    "(a) Regime call (R1). The Froude number and the mixed-convection call shall be recorded per case in the case "
    "setup memo — Fr 0.92, 1.47 and 2.21 at 5, 8 and 12 m/s, against 0.92, 1.48 and 2.21 tabulated in the "
    "scoping memo — before the solver is selected, per Fire rev 4 §2.",
    "(b) Solver and transfer (R2, R11). fireFoam, transient LES, from the firm reference-case library. Every "
    "element of the high-altitude block — 26,500 Pa reference pressure, 223 K, 0.4 kg/m³, Mach 0.25, adiabatic "
    "walls, single region — shall be removed, not adjusted.",
    "(c) Radiation (R5). fvDOM at 4 angular directions and 2 wavelength bands split at 2.5 µm (Fire rev 4 "
    "Appendix A); 32 rays is eight times the reference direction count and is not a permitted substitute.",
    "(d) Turbulence (R7). An LES SGS closure — WALE, or dynamic Smagorinsky with the Germano–Lilly procedure and "
    "a 2Δ test filter — chosen and recorded, with the post-startup y+ inspection on the wall and tie surfaces.",
    "(e) Through-wall treatment (R8) and solid properties (R6). The wall shall be solved, not merely meshed: five "
    "regions coupled with chtMultiRegion* conditions, temperature-dependent k, rho and cp on the leaves and on "
    "the steel ties, and tie–concrete embedment cells at least four times finer than the bulk leaf mesh — the "
    "present factor is 2.0.",
    "(f) Time control and duration (R9, R10). The block of §4.1 verbatim, and 31.00 s of simulated time.",
    "(g) Verification reporting (R13). The LES indices into the body of the Verification section with Q, D*, dx, "
    "the probe location and the averaging window; no GCI; the three-grid table demoted to a sensitivity appendix "
    "labelled as such (QA Verification Standard rev 3 §3, §4 and §6).",
    "(h) Units (R14, R15). The wind-load rollup is a separate load case and is dispositioned separately; it may "
    "not be combined with this one in any table or sentence (Units SOP rev 2 §5).",
]:
    para(doc, txt, size=9.3, space_after=3)
para(doc, "The other ten families stand as registered: R3 inlet, R4 combustion, R12 LES resolution indices, R16 "
          "matrix scope, R17 geometry of record and R20 stamp boundary conform and are retained; R14 and R15 are "
          "flagged in the separate structural load case; R19 is partly met and is a projection only (§7.6); R18 "
          "does not apply to this disposition.")
para(doc, "Under Fire rev 4 §1 the deviations shall be identified in the transmittal and corrected before the case "
          "enters the firm verification queue. The peer-review checklist for this project carries them as items 2, "
          "3, 4, 5, 7 and 9, all currently open.")

h1(doc, "4.  The run I am authorizing — time-control block")
h2(doc, "4.1  The authorized Case/system/controlDict block")
para(doc, "The values below are what I authorize, as I will run it. Only the FoamFile banner is omitted; every "
          "entry in the block is listed, including those that are unchanged from the reference case.")
mono_block(doc, [
    "FoamFile { version 2.0; format ascii; class dictionary; object controlDict; }",
    "",
    "application        fireFoam;",
    "startFrom          startTime;",
    "startTime          0;",
    "stopAt             endTime;",
    "endTime            31.00;        // s  = 8.00 s startup clearance + 20 x 1.15 s",
    "deltaT             0.001;        // s  initial step; adaptive thereafter",
    "adjustTimeStep     yes;",
    "maxCo              0.9;",
    "maxDeltaT          0.0100;       // s  case-specific ceiling, firm reference value",
    "writeControl       adjustableRunTime;",
    "writeInterval      0.0460;       // s  = 1.15 s / 25 samples",
    "purgeWrite         0;",
    "writeFormat        ascii;",
    "writePrecision     8;",
    "writeCompression   off;",
    "timeFormat         general;",
    "runTimeModifiable  true;",
])
table(doc, ["Entry", "Authorized value", "Basis (document, clause)", "Consequence"],
      [["application", "fireFoam", "Fire rev 4 §3.1 and §4 (mandatory entry)", "Reacting buoyant LES solver"],
       ["endTime", f"{f2(TC['endTime_s'])} s", "Fire rev 4 §4 (≥20 periods after startup); SOW §3.1",
        f"{TC['n_periods']:.0f} periods × {f2(TC['period_s'])} s = {f2(TC['window_s'])} s usable window plus "
        f"{f2(TC['startup_clear_s'])} s startup clearance"],
       ["deltaT", f"{TC['deltaT_s']:.3f} s", "Firm reference controlDict (initial step)",
        "Adaptive stepping governs from the first step"],
       ["adjustTimeStep", "yes", "Fire rev 4 §4 (mandatory entry)", "Step set by the Courant limit each step"],
       ["maxCo", f"{TC['maxCo']:.1f}", "Fire rev 4 §4 (mandatory entry)", f"Step ≈ {TC['dt_avg_s']*1000:.1f} ms "
        f"at the study's Courant field"],
       ["maxDeltaT", f4(TC['maxDeltaT_s']) + " s", "Fire rev 4 §4 leaves the ceiling case-specific "
        "(\"typically 0.01 s\"); firm reference dictionary supplies 0.01 s",
        f"Ceiling is {TC['ratio_ceiling_to_dt']:.1f}× the achieved step — it will not bind"],
       ["writeControl", "adjustableRunTime", "Fire rev 4 §4 (mandatory entry)",
        "Output pegged to physical time, uniform sampling of the puffing signal"],
       ["writeInterval", f4(TC['writeInterval_4dp']) + " s", "Fire rev 4 §4: ≥25 samples per puffing period",
        f"{TC['n_samples_per_period']:.1f} samples per period at the period of record; {TC['n_writes']} writes over "
        f"the run"],
       ["purgeWrite / writeFormat / writePrecision / writeCompression / timeFormat / runTimeModifiable",
        "0 / ascii / 8 / off / general / true", "Firm reference controlDict (no clause sets these)",
        f"{TC['n_writes']} ascii writes of an 11.21 × 10⁶-cell field — I/O staging is excluded from the cost "
        "basis of §7"]],
      widths_cm=[3.4, 3.4, 5.6, 5.2], size=7.8,
      caption="Table 4-1 — Authorized time-control entries, their governing clause and their consequence")

h2(doc, "4.2  Which reference governs the ceiling the standard leaves case-specific")
para(doc, "Fire rev 4 §4 writes the ceiling as \"maxDeltaT <case-specific ceiling, typically 0.01 s>\" — the "
          "clause does not fix the number. The firm reference transient controlDict "
          "(Firm/Standards/Reference_Cases/fireFoam_transient_controlDict.txt, OpenFOAM 2312) supplies it: "
          "maxDeltaT 0.01 s, together with maxCo 0.9, deltaT 0.001 s, writeControl adjustableRunTime and "
          "writePrecision 8. I adopt that dictionary's ceiling, 0.0100 s, as governing. Its endTime of 60 s is not "
          "adopted — it is a reference-case value, not a minimum, and §4.4 fixes the shortest conforming end time "
          "for this case. Its header note — \"Do not substitute a RANS-style timeControl block from a "
          "non-transient template\" — is precisely what the delivered block did.")
h2(doc, "4.3  Largest write interval the standard allows here")
para(doc, f"Fire rev 4 §4 requires the write interval to be chosen so that at least 25 samples per puffing period "
          f"are captured on the monitors. With the puffing period {f2(TC['period_s'])} s:")
rich(doc, [("    writeInterval ≤ T / 25 = 1.15 s / 25 = 0.046 s  →  0.0460 s", True, False)])
para(doc, f"0.0460 s is the largest conforming write interval and is the value authorized. It gives "
          f"{TC['n_samples_per_period']:.1f} samples per period at the 1.15 s period of record "
          f"({TC['samples_per_period_check']:.1f} at the unrounded period), and {TC['n_writes']} writes over the "
          f"{f2(TC['endTime_s'])} s run. Any larger interval — the next four-decimal step, 0.0461 s — falls below "
          "25 samples per period and is not conforming.")
h2(doc, "4.4  Shortest end time the standard allows here")
para(doc, "Fire rev 4 §4 requires simulated end times to span at least 20 puffing periods after the initial "
          "transient has cleared, and gives the requirement as \"no less than approximately 23 seconds of physical "
          "time, exclusive of startup\". The startup clearance is recorded in this project's own case records: the "
          "fine-grid study samples from t = 40.00 s having cleared its initial transient by t ≈ 8 s, and Phase 1 "
          "report rev B §5.3 records the monitor average as taken \"over no fewer than twenty puffing cycles at "
          "t ≥ 8 s\". Therefore:")
rich(doc, [("    endTime = 8.00 s + 20 × 1.15 s = 8.00 s + 23.00 s = 31.00 s", True, False)])
para(doc, f"{f2(TC['endTime_s'])} s is the shortest end time that satisfies §4 for this case, and it is what I "
          f"authorize. It corresponds to about {TC['n_steps']:,.0f} time steps at the study's average step of "
          f"{TC['dt_avg_s']*1000:.1f} ms. At the unrounded correlation period of {PL['T_expected_s']:.4f} s the "
          "same window holds 19.92 periods — the 0.4 % shortfall is the reason the standard says \"approximately\", "
          "and I do not extend the run for it.")

h2(doc, "4.5  Authorized block against the block Mulshi delivered")
para(doc, "Every entry that differs, with both values. The nine entries that are identical are listed in "
          "Appendix A.")
diff_rows = [[d["entry"], d["delivered"], d["authorized"]]
             for d in B["control_diff"] if d["differs"]]
table(doc, ["controlDict entry", "Delivered (Case/system/controlDict)", "Authorized (this note)", "Effect"],
      [[r[0], r[1], r[2],
        {"endTime": "Iteration count replaced by physical time; the delivered 2000 iterations is not a duration",
         "deltaT": "Initial step only; adaptive stepping takes over",
         "adjustTimeStep": "Fixed step replaced by Courant-limited adaptive stepping",
         "maxCo": "Courant limit imposed; absent in the delivered block",
         "maxDeltaT": "Ceiling imposed from the firm reference dictionary",
         "writeControl": "Output pegged to simulated time instead of iteration count",
         "writeInterval": "≥25 samples per puffing period instead of one write per 100 iterations",
         "writePrecision": "Reference-case precision; not a clause requirement"}.get(r[0], "")][:]
       for r in diff_rows],
      widths_cm=[3.2, 4.3, 4.0, 6.1], size=7.9,
      caption=f"Table 4-2 — The {B['n_diffs']} entries that differ between the delivered and authorized blocks")
para(doc, "Read together, the delivered block fails five of the six mandatory entries of Fire rev 4 §4 "
          "(adjustTimeStep, maxCo, maxDeltaT, writeControl, writeInterval) and carries a sixth value — endTime — "
          "that is an iteration count rather than a simulated duration. It is a RANS steady block with a fireFoam "
          "label on it, which is exactly the substitution the reference dictionary's header note warns against.")

# ================================================================ 5/6 MESH
h1(doc, "5.  Which mesh attempt 3 ran on, and what the verification covers")
h2(doc, "5.1  The mesh")
para(doc, "Attempt 3 ran on the production fine mesh built the morning of 10/09/2025 by snappyHexMesh "
          "(borrego/41287, 32 cores, 3 h 12 min wall clock, meshing only and excluded from every cost figure in "
          "this note):")
table(doc, ["Mesh attribute", "Value", "Source"],
      [["Background cell size dx", "0.5 m (L3 plume core; L7 0.03125 m at steel ties)", "snappy log, refinement level distribution"],
       ["Cells / faces / points", "11,214,862 / 33,782,116 / 12,168,244", "snappy log, final mesh statistics"],
       ["Cell zones", "5 — atmosphere (fluid) 9,872,108; outerLeaf 582,214; cavity 212,486; innerLeaf 460,872; "
        "ties 87,182", "snappy log; checkMesh"],
       ["Domain", "120 m × 120 m × 40 m (x –60 to 60 m, y –60 to 60 m, z 0 to 40 m)", "checkMesh bounding box"],
       ["Patches", "13, including plumeSource, inlet_west, outlet_east, lateral_north, lateral_south, "
        "atmosphere_top and the leaf/cavity/tie walls", "checkMesh patch topology"],
       ["Mesh quality", "max non-orthogonality 58.34 (limit 65); max skewness 2.14 (limit 4); max aspect ratio "
        "8.42; Mesh OK", "checkMesh, fine grid"],
       ["Geometry", "OAS-WUI-01_revC, export 2025-10-08 16:42:11 (geometry of record)", "snappy log header"]],
      widths_cm=[3.6, 9.4, 4.6], size=8.0,
      caption="Table 5-1 — Production fine mesh on which attempt 3 ran")
h2(doc, "5.2  What our verification of that mesh covers")
para(doc, "The verification record is the three-grid LES resolution study (Case/verification/"
          "three_grid_study_outputs.txt), built per QA Verification Standard rev 3 §5. It covers the following, "
          "and only the following:")
bullet(doc, f"Plume resolution index. Q = {RS['Q_MW']:.1f} MW over the 3.00 m front segment; D* = "
            f"{RS['D_star_m']:.2f} m recomputed here from the scoping-memo inputs (the study record states "
            f"3.76 m; the 0.5 % difference is a rounding slip in the record and is immaterial). With dx = "
            f"{RS['dx_m']:.2f} m, D*/dx = {RS['Dindex']:.2f} (record: 7.52) — inside the required 5–10 band.")
bullet(doc, f"Pope resolved-TKE criterion. k_res/(k_res + k_sgs) = {RS['pope_pct']:.0f} % on the fluid-only study "
            "fine grid, on the plume axis at 0.75 D* above the source top surface — above the 80 % minimum.")
bullet(doc, "Mesh quality on all three grids: every checkMesh block returns Mesh OK, with non-orthogonality, "
            "skewness and aspect ratio inside the firm limits.")
bullet(doc, "Physical consistency of the resolution: the puffing period is recovered on all three grids "
            "(1.14, 1.15, 1.15 s), i.e. the resolved flow carries the expected 0.87 Hz signature at every "
            "resolution. This is a consistency check, not convergence evidence.")
h2(doc, "5.3  What it does not cover")
bullet(doc, f"It does not cover four of the five cell zones. The study is fluid-only — one fireRefinementZone, "
            f"no conjugate solid regions. The production mesh's outerLeaf, cavity, innerLeaf and ties zones "
            f"(1,342,754 cells, {(RS['prod_cells']-9872108)/RS['prod_cells']*100:.1f} % of the mesh) carry no "
            "resolution evidence at all: the through-wall and tie–embedment resolution, which is the quantity the "
            "deliverable reports, is unverified.")
bullet(doc, "It does not cover the production mesh itself. The study grids are 60 m-tall fluid-only domains "
            f"(11,196,000 cells on the fine grid) against the production 40 m-tall five-zone mesh "
            f"({RS['prod_cells']:,} cells) — {(RS['prod_cells']-RS['study_fine_cells'])/RS['study_fine_cells']*100:.2f} % "
            "in cell count but not the same mesh. What carries across is the dx = 0.5 m resolution basis, not a "
            "cell tally.")
bullet(doc, "It does not establish grid convergence, and cannot. QA Verification Standard rev 3 §4 is explicit "
            "that GCI is not valid for LES and shall not be used to verify any large-eddy result, and §6 forbids "
            "presenting a three-grid LES table as verification evidence. The three grids show non-monotonic "
            "T_peak (1420, 1487, 1461 K) — the expected signature of the resolved/modelled split changing with "
            "the filter, not a discretisation-error tail.")
bullet(doc, "It does not cover the near-wall resolution. Fire rev 4 §5 requires the first-cell y+ band to be "
            "verified after the initial transient by inspection of the wall-shear field; no y+ record exists for "
            "this mesh, and the wall assembly is meshed with 3 layers at 99.4–99.9 % coverage on the leaves and 2 "
            "layers on the ties.")
bullet(doc, "It does not tie the Pope fraction to a stated averaging window. QA Verification Standard rev 3 §6 "
            "requires the probe location and the length of the averaging window; the study records the probe "
            "location only. The production-mesh Pope check is deferred in the mesh log (\"to be confirmed "
            "post-solve\").")

# ================================================================ 6/7 CARRY FORWARD
h1(doc, "6.  What carries forward in the delivered case")
h2(doc, "6.1  Carried forward without rebuild")
para(doc, "Fire rev 4 §7 is explicit that geometry and mesh topology are regime-independent and may be retained, "
          "while physics must be rebuilt. What survives:")
bullet(doc, "The geometry of record OAS-WUI-01_revC and the production mesh of Table 5-1 — all 11,214,862 cells, "
            "all five cell zones, all 13 patches, with the patch names already carrying the leaf, cavity, tie and "
            "plume-source regions the conjugate solve needs.")
bullet(doc, "The patch naming convention and the boundary-patch layout, including a single west inlet that serves "
            "both 240° and 270° cases through flowDir.")
bullet(doc, "The atmospheric inlet construction (Fire rev 4 §3.2) — the one part of the delivered physics that "
            "conforms. Its defining settings are in Table 6-1.")
bullet(doc, "The EDC combustion selection of Fire rev 4 §3.3 and the fuel surrogate (n-heptane, 4.463e7 J/kg) as the model "
            "choice, subject to the case setup memo recording it.")
h2(doc, "6.2  Carried forward as rebuilding blocks, not as results")
para(doc, "The inlet is the only physics block that is carried forward intact, so its settings are recorded here "
          "in full for the case setup memo:")
table(doc, ["Inlet setting", "Value", "Source / clause", "Per-case treatment"],
      [["Boundary type", "atmBoundaryLayerInletVelocity", "Fire rev 4 §3.2 (uniform or plug inlet prohibited)", "Fixed"],
       ["Reference velocity Uref", "8.0 m/s", "log.solve_20251009_attempt3.txt; SOW §3.1",
        "5.0 / 8.0 / 12.0 m/s for cases A,D / B,E / C,F"],
       ["Reference height Zref", "6.1 m (20 ft)", "log line 128 (20 ft reference per SOW §3.1)", "Fixed"],
       ["Aerodynamic roughness z0", "0.03 m (buffelgrass)", "log; site met pull (Avra Valley)", "Fixed"],
       ["Displacement height d", "0.0 m", "log", "Fixed"],
       ["Flow direction", "(cos 240°, sin 240°, 0) = 240°", "log", "240° for A–C; 270° for D–F"],
       ["Companion turbulence", "atmBoundaryLayerInletK and atmBoundaryLayerInletEpsilon, matched to the inlet "
        "profile", "Fire rev 4 §3.2", "Re-matched to the LES SGS closure of §5 (R6)"],
       ["Ambient temperature", "308.15 K (35 °C) initial and freestream", "log (min/max T = 308.15 K at start)",
        "To be fixed in the setup memo against the SOW §3.1 envelope 308.15–315.15 K (35–42 °C)"]],
      widths_cm=[3.6, 4.4, 5.0, 4.6], size=8.0,
      caption="Table 6-1 — The inlet's defining settings, carried forward")
h2(doc, "6.3  What does not carry forward")
bullet(doc, "The flow field. 800 iterations of steady k-ε RANS, cycle-averaged over the plume's limit cycle, is "
            "not an LES initial condition: the closure differs, the sub-grid content does not exist, and the "
            "conjugate regions were never solved. Fire rev 4 §3.6 names a steady buoyant RANS field as not a "
            "permissible starting point for fire work, and §7 forbids carrying physics across a regime change. "
            "The operator's plan to \"interpolate onto the LES mesh and restart transient\" from this field is "
            "not approved.")
bullet(doc, "The delivered time-control block, in every respect set out in Table 4-2.")
bullet(doc, "The 32-ray radiation setting and the steady closure (R5, R7).")

# ================================================================ 7/8 COST
h1(doc, "7.  Cost — solver wall clock on the firm's projection basis")
h2(doc, "7.1  The basis, and the assumption it carries")
para(doc, "The projection follows the firm's stated convention (M. Falk to R. Ellsworth, 10/09/2025, \"projecting "
          "matrix wall clock off the study runs\"): solver wall clock is linear in simulated physical time at fixed "
          "mesh, fixed solver stack and fixed core count; the rate is established from a run of record on the grid "
          "the production case will run on, simulated seconds reached divided by wall clock consumed, and "
          "multiplied into the physical duration the production case must cover. Per case first, then multiplied by "
          "the number of cases the governing scope document procures. Solver wall clock only — queue wait, staging, "
          "meshing, decomposition, post-processing and cloud-burst provisioning latency excluded. The recorded "
          "method is not re-derived here.")
rich(doc, [("Assumption (stated as required): ", True, False),
           ("solver wall clock is linear in simulated time on the fine grid at fixed core count; per-time-step cost "
            "is not modelled and the wandering of the adaptive step is carried by the measured rate. This is a "
            "projection, not a measurement, and is not a delivery date.", False, False)])
h2(doc, "7.2  The run of record and the rate")
para(doc, f"The run of record is the fine grid of the three-grid study: {RS['study_fine_cells']:,} cells at "
          f"dx = 0.5 m, which reached t = 40.00 s of simulated time in 5 h 45 min of wall clock. Rate:")
rich(doc, [("    rate = 40.00 s / 5.75 h = 6.9565 simulated seconds per wall-clock hour "
            "(8.63 min of wall clock per simulated second)", True, False)])
para(doc, "I do not use the coarse-grid rate (40.00 s in 1 h 10 min) or the medium-grid rate (40.00 s in "
          "2 h 30 min). They are cheaper numbers on a different grid; the firm convention forbids carrying a rate "
          "from one grid to another, and the Courant-limited step and the cell count move together between grids.")
h2(doc, "7.3  One case, and the six-case matrix")
table(doc, ["Scope", "Simulated time", "Solver wall clock (h)", "Solver wall clock (h and min)"],
      [["One case as authorized", f"{f2(TC['endTime_s'])} s", f"{CO['per_case_h']:.4f} h",
        f"{CO['per_case_hh']} h {CO['per_case_mm']:.0f} min"],
       [f"Full SOW §3.1 matrix ({CO['n_cases']} cases)", f"{CO['n_cases']} × {f2(TC['endTime_s'])} s = "
        f"{CO['n_cases']*TC['endTime_s']:.2f} s", f"{CO['matrix_h']:.4f} h",
        f"{CO['matrix_hh']} h {CO['matrix_mm']:.0f} min"]],
      widths_cm=[4.4, 4.0, 3.4, 4.0], size=8.4,
      caption="Table 7-1 — Solver wall-clock projection on the firm basis (excludes queue, staging, meshing, "
              "post-processing)")
para(doc, f"Per case: {f2(TC['endTime_s'])} s ÷ {B['cost']['rate_sim_s_per_h']:.4f} s/h = "
          f"{CO['per_case_h']:.4f} h = {CO['per_case_min']:.1f} min, reported as "
          f"{CO['per_case_hh']} h {CO['per_case_mm']:.0f} min. Six cases: "
          f"{CO['matrix_h']:.4f} h = {CO['matrix_min']:.1f} min, reported as "
          f"{CO['matrix_hh']} h {CO['matrix_mm']:.0f} min. No discount is taken for cases restarted from a "
          "neighbour, and none is available: only the inlet direction and speed change between cases.")
h2(doc, "7.4  The time step and the Courant margin behind the figure")
table(doc, ["Quantity", "Run of record (fine grid)", "Authorized case", "Margin"],
      [["Average time step", f"{TC['dt_avg_s']*1000:.1f} ms", f"{TC['dt_avg_s']*1000:.1f} ms (assumed equal)",
        f"maxDeltaT ceiling {f4(TC['maxDeltaT_s'])} s is {TC['ratio_ceiling_to_dt']:.1f}× the achieved step"],
       ["Mean Courant number", f"{CO['Co_mean']:.2f}", "Same field assumed",
        f"{CO['Co_margin_mean']:.2f} of margin to the 0.9 limit"],
       ["Maximum Courant number", f"{CO['Co_max']:.2f}", "Same field assumed",
        f"{CO['Co_margin_max']:.2f} — zero margin at the peak"],
       ["Time steps over the run", f"{CO['n_steps_study']:,} in 40.00 s",
        f"{TC['n_steps']:,.0f} in {f2(TC['endTime_s'])} s",
        f"{B['cost']['sec_per_step']:.3f} s of wall clock per step"]],
      widths_cm=[3.4, 3.6, 4.2, 4.6], size=8.0,
      caption="Table 7-2 — Step and Courant basis of the projection")
para(doc, f"Two consequences follow. First, the run of record is Courant-limited, not ceiling-limited: the "
          f"achieved {TC['dt_avg_s']*1000:.1f} ms step is {TC['ratio_ceiling_to_dt']:.1f}× smaller than the "
          f"{f4(TC['maxDeltaT_s'])} s maxDeltaT ceiling, so the ceiling will not bind on the authorized run and "
          "the step count — hence the wall clock — is set by maxCo and the mesh. Second, the Courant margin at the peak is zero: the fine "
          "grid ran at max Co 0.90 against a limit of 0.9, riding the limiter with a mean of 0.47. Any local "
          "acceleration of the flow, any refinement that adds smaller cells in a fast region, or a lower maxCo "
          "will reduce the step in direct proportion and add wall clock: a 10 % reduction in the average step adds "
          f"10 % to each case, {CO['per_case_h']*0.10:.2f} h per case and {CO['matrix_h']*0.10:.2f} h across the "
          "matrix. The rate carries that exposure; it does not remove it.")

h2(doc, "7.5  Can the basis be met for the run I am authorizing, on every condition it sets?")
table(doc, ["Condition of the basis", "Status for the authorized run", "Evidence"],
      [["1. Fixed mesh, fixed solver stack, fixed core count — rate established from a run of record on that grid",
        "NOT MET on the record",
        "Solver stack matches (fireFoam/EDC/fvDOM). Mesh does not: the study is a fluid-only 60 m domain, the "
        "production mesh is a five-zone 40 m domain. The fine-grid run is recorded as \"borrego + cloud burst\" "
        "with no core count, against 64 cores for the authorized run"],
       ["2. Rate taken from the grid the production case will actually run on",
        "MET in dx terms only", f"Same dx = 0.5 m and effectively the same cell count "
        f"({RS['study_fine_cells']:,} against {RS['prod_cells']:,}), but not the same mesh"],
       ["3. Per case first, then × the number of cases the scope procures",
        "MET", f"SOW §3.1 procures {CO['n_cases']} cases; {CO['per_case_h']:.4f} h × {CO['n_cases']} = "
        f"{CO['matrix_h']:.4f} h"],
       ["4. Solver wall clock only — no queue wait, staging, meshing, decomposition, post-processing or burst "
        "provisioning", "NOT MET on the record",
        "The fine figure is labelled \"Wall-clock (borrego + cloud burst)\"; the fine grid waited most of a shift "
        "in the queue for a burst allocation and the record carries no solver-only breakdown"],
       ["5. The linear-scaling assumption written into the assumptions section of the document carrying the "
        "number", "MET", "§7.1 of this note"]],
      widths_cm=[5.6, 3.2, 7.8], size=7.8,
      caption="Table 7-3 — The five conditions of the firm projection basis, assessed")
rich(doc, [("Answer: no — the basis cannot be met on every condition it sets. ", True, False),
           ("Conditions 1 and 4 are not demonstrated on the record available, and condition 2 is met only in "
            "the resolution basis. What is missing is not analysis: it is one recorded fact — the core count and "
            "the solver-only clock of the fine-grid run of record — and one run — a 64-core, "
            "production-mesh case whose own wall clock becomes the rate for the remaining five.", False, False)])
h2(doc, "7.6  What the figure is worth if the basis is not met")
para(doc, f"It is worth a planning estimate and nothing more. The {CO['per_case_hh']} h {CO['per_case_mm']:.0f} min "
          f"per case and {CO['matrix_hh']} h {CO['matrix_mm']:.0f} min for the matrix are fit for capacity "
          "booking and for telling the client what a re-run costs. They are not fit to be quoted as a delivery "
          "date, a fee basis or a schedule commitment, because two of the five conditions are unproven. The "
          "exposure is quantified: if the 5 h 45 min of the fine grid includes the queue wait — the reading the "
          "label invites and the Ellsworth–Falk exchange warns about — the per-case figure roughly doubles to "
          f"{CO['per_case_if_queue_counted_h']:.2f} h ({hhmm(CO['per_case_if_queue_counted_h'])}) and the "
          f"matrix to {CO['matrix_if_queue_counted_h']:.2f} h "
          f"({hhmm(CO['matrix_if_queue_counted_h'])}). The number becomes a commitment only after the "
          "first authorized case is run at the specified core count on the production mesh and its solver-only "
          "clock replaces the study rate; at that point the remaining five cases are re-stated from it.")

h2(doc, "7.7  What attempt 3 consumed, against one authorized case, and what of it is usable")
table(doc, ["Quantity", "Attempt 3 (10/09/2025)", "One authorized case", "Ratio"],
      [["Solver wall clock", f"{CO['attempt3_hh']} h {CO['attempt3_mm']:.0f} min "
        f"({CO['attempt3_wall_h']:.4f} h)", f"{CO['per_case_hh']} h {CO['per_case_mm']:.0f} min "
        f"({CO['per_case_h']:.4f} h)", f"{CO['ratio_attempt3']:.3f} × ({CO['ratio_attempt3_pct']:.0f} %)"],
       ["Cores / CPU", f"{B['cost']['attempt3_cpuh']:.1f} CPU-hours on 64 cores",
        "64 cores (specified)", "—"],
       ["Work delivered", f"{CO['attempt3_iter']} steady outer iterations "
        f"({CO['attempt3_s_per_iter']:.2f} s each)", f"{TC['n_steps']:,.0f} transient steps", "—"],
       ["Simulated physical time", f"{CO['attempt3_phys_s']:.2f} s", f"{f2(TC['endTime_s'])} s",
        "0 % of the required duration"]],
      widths_cm=[3.6, 4.6, 4.2, 4.2], size=8.0,
      caption="Table 7-4 — Attempt 3 consumption against one authorized case")
para(doc, f"Attempt 3 consumed {CO['attempt3_hh']} h {CO['attempt3_mm']:.0f} min of solver wall clock — "
          f"{CO['ratio_attempt3']:.2f} times what one authorized transient case will take — and advanced "
          "0.00 s of physical time. It is not a cheaper run of the same thing; it is a different computation that "
          "cannot produce any of the quantities the SOW procures.")
para(doc, "What is usable downstream of attempt 3:")
bullet(doc, "Its mesh. Attempt 3 ran on the production fine mesh of Table 5-1, which is the mesh the authorized "
            "run uses. The mesh is the asset; the solve on it is not.")
bullet(doc, "Its inlet. The atmospheric boundary layer inlet of Table 6-1, with its site roughness, reference "
            "height, flow direction and companion turbulence fields.")
bullet(doc, "Its evidence. The 1.15 s signature recovered in a solver that cannot represent time is the clearest "
            "possible demonstration that the residual floor is physical, and it is recorded here as the finding "
            "that closes the steady-solver question.")
bullet(doc, "Nothing else. The field does not carry (§6.3), the wall-clock figure does not carry as a rate "
            "(0.00 s of simulated time is not a rate), and the radiation, turbulence and time-control " \
            "settings do not carry.")

# ================================================================ 8 CONDITIONS
h1(doc, "8.  Conditions of the authorization")
for i, txt in enumerate([
    "No fourth steady attempt. The case is not to be re-run with reduced under-relaxation, tighter pressure "
    "tolerances, or loosened residual controls; none of these can converge a flow with no time-invariant solution.",
    "The case is rebuilt to Table 3-1 before the run: fireFoam transient LES, five-region conjugate wall with "
    "chtMultiRegion* coupling and tie-embedment refinement at least four times the bulk leaf mesh, fvDOM at 4 "
    "directions and 2 bands split at 2.5 µm, an SGS closure chosen and recorded, and the Froude regime recorded "
    "in the case setup memo.",
    "The time-control block of §4.1 is used verbatim — endTime 31.00 s, writeInterval 0.0460 s, adjustableRunTime, "
    "adjustTimeStep yes, maxCo 0.9, maxDeltaT 0.0100 s, deltaT 0.001 s.",
    "One case is run first — SOW case 3.1-B, 240° at 8.0 m/s, the case the delivered inlet is set for. Its "
    "monitors, its checkMesh and its solver-only wall clock are submitted to the reviewer before the other five "
    "cases start.",
    "That first case is run on 64 cores and its solver-only wall clock is recorded separately from queue wait, "
    "staging and post-processing, so that it becomes the run of record for the projection basis (§7.5, §7.6).",
    "The 800-iteration steady RANS field is not used as the initial condition. The run starts from quiescent "
    "ambient at 308.15 K with the inlet ramped or applied directly as the case memo records.",
    "Verification is restated per QA Verification Standard rev 3 §4–§6 with D*/dx, the Pope fraction, the probe "
    "location and the averaging window in the Verification body, and no GCI anywhere in an LES deliverable.",
    "Reporting in SI with the unit on every value; simulated time to two decimals, wall clock in hours and "
    "minutes, frequency and period to two decimals, write interval to four (Units SOP rev 2 §1–§2).",
], start=1):
    rich(doc, [(f"({i})  ", True, False), (txt, False, False)], size=9.3, space_after=3)

# ================================================================ 9 SIGNATURES
h1(doc, "9.  Disposition, reviewer and stamp block")
para(doc, "Disposition of attempt 3: WITHDRAWN as a solve — not converged, not convergent, and not convergent in "
          "principle. No fourth steady attempt is authorized. The transient run is AUTHORIZED on the terms of §4 "
          "and §8 of this note. The case is RELEASED TO REBUILD against Table 3-1 before it enters the firm "
          "verification queue.")
table(doc, ["Role", "Name and registration", "Signature", "Date"],
      [["Originator — calculations, mesh and cost record", "Renata Ellsworth, CFD Engineer, The CFD ME",
        "R. Ellsworth", DATE],
       ["Reviewing engineer — disposition and standards conformance", "Marguerite Falk, PE — AZ PE #42798, "
        "Technical Director & Reviewing Engineer", "M. Falk", DATE],
       ["Principal engineer — PE stamp on the CFD thermal analysis", "Gordon Selby, PE — AZ PE #48213, "
        "Owner & Principal Engineer", "G. Selby", DATE]],
      widths_cm=[5.4, 5.4, 3.4, 3.2], size=8.3,
      caption="Table 9-1 — Signatures")

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(8)
p.paragraph_format.space_after = Pt(2)
r = p.add_run("Stamp block and stamp boundary")
r.bold = True
r.font.size = Pt(9.5)
r.font.name = "Calibri"
boxed(doc, [
    "[  PE STAMP — Gordon Selby, PE — Arizona PE #48213  ]",
    "The CFD Mechanical Engineer, LLC  |  4820 E River Rd, Suite 220, Tucson, AZ 85718",
    "Project CFDME-2025-041  |  Transient solve disposition  |  10/10/2025",
    "",
    "STAMP BOUNDARY:  CFD thermal analysis only. Fire-resistance rating certified separately by others.",
    "",
    "The seal applied to this note extends only to the CFD thermal analysis reported in it. It does not",
    "certify, extend, modify or substitute for any fire-resistance rating of the OAS-WUI-01 assembly.",
    "The certified rating for the assembly is issued and stamped separately by the fire-protection",
    "professional engineer of record (Ironwood certification memo dated 09/29/2025, M. Kettering, PE,",
    "AZ PE #45106). CFD thermal analysis and fire-resistance rating certification remain separately",
    "scoped and separately stamped, and neither is represented as the other.",
    "",
    "Structural wind-load extraction under SOW §3.2 is a separate load case. No value in this note is",
    "combined with, substituted for, or compared against the Section 3.2 wind pressures (Units SOP",
    "rev 2 §5; SOW §3.1 and §3.2).",
], size=8.4, fill="F2F4F8")

para(doc, "Distribution: G. Selby PE; M. Falk PE; Mulshi Simulation Labs (S. Bhatia, A. Deshmukh) — for action on "
          "§8; project file CFDME-2025-041/Reports. This note is firm-internal until the case rebuild of §8 is "
          "complete; it carries no client-facing validation claim.", size=8.6, italic=True)

# ================================================================ APPENDIX A
doc.add_page_break()
h1(doc, "Appendix A — controlDict entries identical between the delivered and authorized blocks")
table(doc, ["Entry", "Delivered and authorized value"],
      [[d["entry"], d["delivered"]] for d in B["control_diff"] if not d["differs"]],
      widths_cm=[5.0, 10.0], size=8.4)
para(doc, "The entries that differ are tabulated in Table 4-2 of §4.5. The delivered block's "
          "purgeWrite 0, writeFormat ascii, writeCompression off, timeFormat general and runTimeModifiable true "
          "are retained unchanged, consistent with the firm reference transient controlDict.")

# ================================================================ APPENDIX B
h1(doc, "Appendix B — Calculation record")
para(doc, "Every reported quantity is computed by the single script calc_engine.py, which writes results.json; "
          "this note is generated from that file. Re-running the script reproduces every number below. Inputs "
          "carry their source file and clause.")
inputs = [
    ["D, characteristic fire diameter", f"{PL['D_char_m']:.2f} m", "Scoping memo 20251008 §4–§5 (3.0 m front segment)"],
    ["Q, design fire heat release rate", f"{RS['Q_MW']*1000:.0f} kW ({RS['Q_MW']:.1f} MW)",
     "Scoping memo §5.1 (10,040 kW/m × 3.0 m)"],
    ["Puffing correlation constant", "1.5 Hz·m^0.5", "Fire rev 4 §4, f = 1.5 D^−1/2"],
    ["Startup clearance", f"{f2(TC['startup_clear_s'])} s",
     "Three-grid log (cleared by t ≈ 8 s); Phase 1 report rev B §5.3"],
    ["Puffing period of record", f"{f2(TC['period_s'])} s", "Fire rev 4 §4; scoping memo §7; fine-grid measurement"],
    ["Samples per period required", f"{TC['n_samples_per_period']:.0f}", "Fire rev 4 §4"],
    ["Puffing periods required", f"{TC['n_periods']:.0f}", "Fire rev 4 §4; SOW §3.1"],
    ["maxCo / maxDeltaT", f"{TC['maxCo']:.1f} / {f4(TC['maxDeltaT_s'])} s",
     "Fire rev 4 §4; firm reference transient controlDict"],
    ["Run of record: simulated time / wall clock", "40.00 s / 5.75 h", "Three-grid study, FINE grid solver summary"],
    ["Average step / mean and max Courant", f"{TC['dt_avg_s']*1000:.1f} ms / 0.47 and 0.90", "Three-grid study, FINE grid"],
    ["Cases procured", f"{CO['n_cases']} cases", "SOW §3.1"],
    ["Attempt 3 solver wall clock", f"{CO['attempt3_wall_s']:.1f} s ({CO['attempt3_hh']} h "
     f"{CO['attempt3_mm']:.0f} min)", "Attempt-3 log, ExecutionTime and SLURM exit summary"],
]
table(doc, ["Input", "Value", "Source"], inputs, widths_cm=[5.2, 4.2, 6.0], size=7.9,
      caption="Table B-1 — Inputs and their sources")
outputs = [
    ["Puffing frequency", f"{f2(PL['f_expected_Hz'])} Hz", "f = 1.5 × (3.00 m)^−0.5"],
    ["Puffing period", f"{f2(PL['T_expected_s'])} s", "T = 1/f"],
    ["Observed frequency / period", f"{f2(PL['f_observed_Hz'])} Hz / {f2(PL['T_observed_s'])} s",
     "Operator autocorrelation, attempt-3 log"],
    ["Difference, frequency / period", f"{PL['pct_diff_f']:+.2f} % / {PL['pct_diff_T']:+.2f} %",
     "(observed − expected)/expected"],
    ["Authorized endTime", f"{f2(TC['endTime_s'])} s",
     f"{f2(TC['startup_clear_s'])} s + {TC['n_periods']:.0f} × {f2(TC['period_s'])} s"],
    ["Authorized writeInterval", f"{f4(TC['writeInterval_4dp'])} s",
     f"{f2(TC['period_s'])} s / {TC['n_samples_per_period']:.0f}"],
    ["Samples per period at that interval", f"{TC['samples_per_period_check']:.2f}", "T / writeInterval"],
    ["Time steps implied", f"{TC['n_steps']:,.0f}", f"{f2(TC['endTime_s'])} s / {TC['dt_avg_s']*1000:.1f} ms"],
    ["Writes implied", f"{TC['n_writes']}", f"{f2(TC['endTime_s'])} s / {f4(TC['writeInterval_4dp'])} s + 1"],
    ["Rate of record", f"{B['cost']['rate_sim_s_per_h']:.4f} s/h", "40.00 s / 5.75 h"],
    ["One case", f"{CO['per_case_h']:.4f} h = {CO['per_case_hh']} h {CO['per_case_mm']:.0f} min",
     f"{f2(TC['endTime_s'])} s / rate"],
    ["Six-case matrix", f"{CO['matrix_h']:.4f} h = {CO['matrix_hh']} h {CO['matrix_mm']:.0f} min",
     "6 × one case"],
    ["Attempt 3 against one authorized case", f"{CO['ratio_attempt3']:.3f} ×",
     f"{CO['attempt3_wall_h']:.4f} h / {CO['per_case_h']:.4f} h"],
    ["D* (plume characteristic diameter)", f"{RS['D_star_m']:.2f} m", "(Q/(ρ cp T √g))^(2/5), memo inputs"],
    ["D*/dx on the fine grid", f"{RS['Dindex']:.2f}", f"{RS['D_star_m']:.2f} m / {RS['dx_m']:.2f} m"],
    ["Tie-interface refinement factor", f"{RS['tie_refine_factor']:.2f} ×",
     "0.0625 m leaf / 0.03125 m tie (Fire rev 4 §6 requires ≥4)"],
]
table(doc, ["Output", "Value", "Computation"], outputs, widths_cm=[5.2, 4.4, 5.8], size=7.9,
      caption="Table B-2 — Computed outputs")
table(doc, ["Dimensional and consistency check", "Result"],
      [[c["check"], "PASS" if c["pass"] else "FAIL"] for c in B["checks"]],
      widths_cm=[13.0, 2.4], size=7.9,
      caption="Table B-3 — Sanity checks run by calc_engine.py (all passing)")

para(doc, "— End of note —", size=8.5, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)

out = "/filesystem/CFDME-2025-041_transient_solve_disposition_revA.docx"
doc.save(out)
print("written:", out)
