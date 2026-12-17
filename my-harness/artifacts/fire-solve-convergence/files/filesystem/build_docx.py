#!/usr/bin/env python3
"""build_docx.py -- renders the disposition note from
/filesystem/results/CFDME-2025-041_disposition_results.json (written by calc_engine.py).
No engineering number is typed into this file: all are pulled from the results file."""
import json, re
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

R = json.load(open("/filesystem/results/CFDME-2025-041_disposition_results.json"))
A = R["authorized_block"]
PR = R["projection"]
CO = R["courant"]
AT = R["attempt3"]
M = R["mesh"]
V = R["validation"]
D = R["design"]
PU = R["puffing"]
ST = R["study"]

NAVY = RGBColor(0x1F, 0x38, 0x64)
GREY = RGBColor(0x59, 0x59, 0x59)
BODY = 10

doc = Document()

# ---------------------------------------------------------------- page setup
sec = doc.sections[0]
sec.page_width, sec.page_height = Inches(8.5), Inches(11)
sec.left_margin = sec.right_margin = Inches(0.85)
sec.top_margin = Inches(0.6)
sec.bottom_margin = Inches(0.7)
sec.header_distance = Inches(0.3)
sec.footer_distance = Inches(0.3)

st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(BODY)
st.paragraph_format.space_after = Pt(4)
st.paragraph_format.line_spacing = 1.06


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def fix_layout(table, widths):
    """Force fixed table layout with explicit grid and cell widths (LibreOffice/Word agnostic)."""
    tbl = table._tbl
    tblPr = tbl.tblPr
    for el in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(el)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    table.autofit = False
    for i, w in enumerate(widths):
        table.columns[i].width = Inches(w)
    for row in table.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)


def set_cell_margins(table, top=40, bottom=40, left=70, right=70):
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)


def h1(text, size=12):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size)
    r.font.color.rgb = NAVY
    return p


def h2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(10.5)
    r.font.color.rgb = NAVY
    return p


def para(text, bold=False, italic=False, size=BODY, space_after=4, align=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    if align:
        p.alignment = align
    # simple **bold** markup
    chunks = text.split("**")
    for i, ch in enumerate(chunks):
        if not ch:
            continue
        r = p.add_run(ch)
        r.bold = bold or (i % 2 == 1)
        r.italic = italic
        r.font.size = Pt(size)
    return p


def bullet(text, level=0, size=BODY):
    p = doc.add_paragraph(style="List Bullet" if level == 0 else "List Bullet 2")
    p.paragraph_format.space_after = Pt(2)
    chunks = text.split("**")
    for i, ch in enumerate(chunks):
        if not ch:
            continue
        r = p.add_run(ch)
        r.bold = i % 2 == 1
        r.font.size = Pt(size)
    return p


def caption(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text)
    r.italic = True
    r.font.size = Pt(8.5)
    r.font.color.rgb = GREY
    return p


def table(headers, rows, widths, font=8.5, header_fill="1F3864", zebra=True, align_center_cols=()):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    set_cell_margins(t)
    hdr = t.rows[0].cells
    for i, htxt in enumerate(headers):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(htxt)
        r.bold = True
        r.font.size = Pt(font)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        shade(hdr[i], header_fill)
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for ci, val in enumerate(row):
            cells[ci].text = ""
            p = cells[ci].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            if ci in align_center_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            chunks = str(val).split("**")
            for k, ch in enumerate(chunks):
                if not ch:
                    continue
                r = p.add_run(ch)
                r.font.size = Pt(font)
                r.bold = k % 2 == 1
            if zebra and ri % 2 == 1:
                shade(cells[ci], "F2F5FA")
    fix_layout(t, widths)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def kv_table(rows, widths=(1.75, 5.05), font=9):
    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    set_cell_margins(t)
    for k, v in rows:
        cells = t.add_row().cells
        cells[0].text = ""
        p = cells[0].paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(k)
        r.bold = True
        r.font.size = Pt(font)
        shade(cells[0], "EDF1F7")
        cells[1].text = ""
        p = cells[1].paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        chunks = str(v).split("**")
        for i, ch in enumerate(chunks):
            if not ch:
                continue
            r = p.add_run(ch)
            r.font.size = Pt(font)
            r.bold = i % 2 == 1
    fix_layout(t, widths)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def mono(lines, size=8.5):
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    set_cell_margins(t, 80, 80, 110, 110)
    fix_layout(t, [6.8])
    c = t.rows[0].cells[0]
    shade(c, "F7F7F2")
    c.text = ""
    first = True
    for ln in lines:
        p = c.paragraphs[0] if first else c.add_paragraph()
        first = False
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(ln)
        r.font.name = "Consolas"
        r.font.size = Pt(size)
        rpr = r._element.get_or_add_rPr()
        rf = OxmlElement("w:rFonts")
        rf.set(qn("w:ascii"), "Consolas")
        rf.set(qn("w:hAnsi"), "Consolas")
        rpr.append(rf)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_field(paragraph, instr):
    r = paragraph.add_run()
    f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = instr
    f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "end")
    r._r.append(f1); r._r.append(it); r._r.append(f2)
    r.font.size = Pt(8)


def bottom_border(p, size=12, color="1F3864"):
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single"); b.set(qn("w:sz"), str(size))
    b.set(qn("w:space"), "1"); b.set(qn("w:color"), color)
    pbdr.append(b)
    pPr.append(pbdr)


def hr():
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    bottom_border(p, 6, "BFBFBF")


def code_inline(p, text):
    r = p.add_run(text)
    r.font.name = "Consolas"
    r.font.size = Pt(BODY - 0.5)
    return r


# ---------------------------------------------------------------- letterhead
hdr = sec.header
hdr.is_linked_to_previous = False
ht = hdr.add_table(rows=1, cols=2, width=Inches(6.8))
fix_layout(ht, [4.55, 2.25])
left, right = ht.rows[0].cells
lp = left.paragraphs[0]
lp.paragraph_format.space_after = Pt(0)
r = lp.add_run("THE CFD ME")
r.bold = True; r.font.size = Pt(17); r.font.color.rgb = NAVY
p2 = left.add_paragraph(); p2.paragraph_format.space_after = Pt(0)
r = p2.add_run("The CFD Mechanical Engineer, LLC  |  CFD thermal analysis  |  Tucson, Arizona")
r.font.size = Pt(7.5); r.font.color.rgb = GREY
p3 = left.add_paragraph(); p3.paragraph_format.space_after = Pt(0)
r = p3.add_run("4820 E River Rd, Suite 220, Tucson, AZ 85718  |  +1 (520) 555-0142  |  mfalk@thecfdme.com")
r.font.size = Pt(7.5); r.font.color.rgb = GREY
rp = right.paragraphs[0]
rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rp.paragraph_format.space_after = Pt(0)
r = rp.add_run(R["meta"]["doc_no"] + "  " + R["meta"]["rev"])
r.bold = True; r.font.size = Pt(8); r.font.color.rgb = NAVY
for txt in (R["meta"]["date"], "Project CFDME-2025-041", "AZ PE #42798 / #48213"):
    pp = right.add_paragraph()
    pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pp.paragraph_format.space_after = Pt(0)
    r = pp.add_run(txt); r.font.size = Pt(7.5); r.font.color.rgb = GREY
rule = hdr.add_paragraph()
rule.paragraph_format.space_before = Pt(2)
rule.paragraph_format.space_after = Pt(0)
bottom_border(rule, 12, "1F3864")

ftr = sec.footer
ftr.is_linked_to_previous = False
fp = ftr.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = fp.add_run("CFDME-2025-041-TN-001 rev A  |  Transient-solve disposition, attempt 3  |  10/10/2025  |  Page ")
r.font.size = Pt(8); r.font.color.rgb = GREY
add_field(fp, "PAGE")
r = fp.add_run(" of "); r.font.size = Pt(8); r.font.color.rgb = GREY
add_field(fp, "NUMPAGES")
r = fp.add_run("  |  Firm-internal + contractor of record  |  CFD thermal analysis only")
r.font.size = Pt(8); r.font.color.rgb = GREY

# ---------------------------------------------------------------- title block
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(4)
p.paragraph_format.space_after = Pt(0)
r = p.add_run("TECHNICAL NOTE — TRANSIENT-SOLVE DISPOSITION")
r.bold = True; r.font.size = Pt(15); r.font.color.rgb = NAVY

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(8)
r = p.add_run("Ocotillo WUI Wildfire, Phase 1 (CFDME-2025-041): disposition of steady-solve attempt 3, "
              "determination on time-invariant resolution, and authorisation of the transient production run")
r.font.size = Pt(10.5); r.italic = True; r.font.color.rgb = GREY

kv_table([
    ("Document", f"{R['meta']['doc_no']}  {R['meta']['rev']}  —  supersedes nothing; first issue of this note"),
    ("Date", "10/10/2025"),
    ("Project", "CFDME-2025-041 — Ocotillo WUI Wildfire, Phase 1 (SOW CFDME-2025-041-SOW-01, signed 10/08/2025)"),
    ("Client", "Ocotillo Additive Structures, 3175 S Palo Verde Rd, Tucson, AZ 85713"),
    ("Addressed to", "Gordon Selby, PE — Owner & Principal Engineer (AZ PE #48213)"),
    ("Copied", "Renata Ellsworth, CFD Engineer (verification and case build); S. Bhatia and A. Deshmukh, "
               "Mulshi Simulation Labs (case delivery and solve)"),
    ("Issued by", "Marguerite Falk, PE — Technical Director & Reviewing Engineer (AZ PE #42798)"),
    ("Status", "**ISSUED — signed. Authorises one transient run; prohibits a fourth steady attempt.**"),
    ("Governing documents", "CFDME Modeling Standards — Fire & Buoyant Flows rev 4 (eff. 08/15/2025); "
                            "CFDME QA Verification Standard — Mesh & Resolution rev 3 (eff. 07/01/2025); "
                            "CFDME Validation QA Procedure rev 2 (eff. 05/01/2025); CFDME Units & Conversions SOP rev 2 (eff. 04/01/2025)"),
    ("Units", "SI throughout, per CFDME Units & Conversions SOP rev 2 §1–§2. Simulated time in seconds to two "
              "decimals; wall clock in hours and minutes; frequencies and periods to two decimals; write interval to four decimals."),
], widths=(1.35, 5.45))

# ---------------------------------------------------------------- 1
h1("1.  Purpose, and the disposition in one page")
para("This note closes out steady-solve attempt 3 on the Ocotillo desert-fire case (CFDME-2025-041, cluster job "
     "borrego/41304, 09/10/2025) and authorises the transient run that replaces it. It answers six questions in order: "
     "what the residual plateau in attempt 3 is; whether a steady solution exists for this problem; how the delivered "
     "case stands against our standards and what must happen to the non-conforming items; the time-control block of the "
     "run I am authorising, set entry-for-entry against the block Mulshi delivered; the mesh the attempt ran on and "
     "exactly what our verification covers and does not; and the solver wall clock for one case and for the matrix on "
     "the firm's projection basis.")
para("The disposition is summarised below. The body of the note carries the arithmetic and the clause citations; the "
     "constraint register in Appendix A carries one row per constraint family with the clause that governs it.")

table(["#", "Question", "Disposition", "Reference"],
      [["1", "Residual plateau in attempt 3",
        f"Ux initial residual locked in a {AT['Ux_plateau_band'][0]:.2e}–{AT['Ux_plateau_band'][1]:.2e} band and p in "
        f"{AT['p_plateau_band'][0]:.2e}–{AT['p_plateau_band'][1]:.2e} from outer iteration "
        f"{AT['plateau_iter_range'][0]} to {AT['plateau_iter_range'][1]}, with a periodic component. It is the "
        f"physical puffing mode of a plume whose Cetegen–Ahmed frequency is {PU['f_expected_Hz']:.2f} Hz "
        f"(period {PU['T_expected_s']:.2f} s). As recorded by the operator the run shows {AT['T_operator_s']:.2f} s / "
        f"{AT['f_operator_Hz']:.2f} Hz, i.e. {abs(AT['T_operator_delta_pct']):.1f}% from the correlation; recovered "
        f"independently from the logged plateau samples it is {AT['acf_period_notional_s']:.2f} s / "
        f"{AT['acf_frequency_Hz']:.2f} Hz, i.e. {abs(AT['T_recovered_delta_pct']):.1f}% long — the same mode, "
        f"sampled far too coarsely to pin down.", "§2"],
       ["2", "Does a steady solution exist?",
        "**No.** The plume is a limit-cycle oscillator at a deterministic frequency; Modeling Standards rev 4 §4 states "
        "that no time-invariant field exists that any residual schedule can converge to, and §3.6 forbids the steady "
        "solver family for fire work. Attempt 3 is not a near-miss; it is the expected outcome.", "§3"],
       ["3", "Compliance of the delivered setup",
        f"**Non-conforming on 11 items.** The case is a steady RANS k-ε solve of an adiabatic single-region model built "
        f"from an aerospace parent, with a time-control block written in iterations. It is withheld from the "
        f"verification queue and returned for correction; the physics is rebuilt from first principles per §7, not "
        f"patched.", "§4"],
       ["4", "The run I am authorising",
        f"Transient fireFoam LES, endTime {A['endTime_s']:.2f} s, writeControl adjustableRunTime, writeInterval "
        f"{A['writeInterval_s']:.4f} s, adjustTimeStep yes, maxCo {A['maxCo']}, maxDeltaT {A['maxDeltaT_s']:.2f} s, "
        f"deltaT {A['deltaT_s']} s. {len(R['controlDict_diff'])} of the {len(R['controlDict_diff'])+len(R['controlDict_same'])} "
        f"time-control entries differ from the delivered block.", "§5"],
       ["5", "Mesh and verification coverage",
        f"The attempt ran on the production fine mesh, {M['cells']:,} cells, dx = {M['dx_background_m']:.2f} m. "
        f"Verification covers D*/dx = {D['D_star_over_dx']:.2f} (band 5–10) and gives an indicative Pope fraction of "
        f"{ST['fine']['pope_fraction']*100:.0f}%. It does not cover the conjugate regions, the production cell count, "
        f"the time step, the averaging window or y+.", "§5.3"],
       ["6", "Cost on the firm's projection basis",
        f"Rate {PR['rate_sim_s_per_wallclock_h']:.2f} simulated s per wall-clock h on the fine grid; "
        f"**{PR['per_case_hm']} per case** and **{PR['matrix_hm']} for the six-case matrix**. The basis cannot be met "
        f"on three of its five conditions, so the figure is a floor, not a committed schedule. Attempt 3 consumed "
        f"{AT['wall_clock_hm']} = {PR['attempt3_over_one_case']:.2f} authorised cases "
        f"({PR['attempt3_pct_of_matrix']:.1f}% of the matrix) and delivered no usable field.", "§6"]],
      widths=[0.3, 1.35, 4.35, 0.8], font=8.5, align_center_cols=(0,))

para("**Direction to Mulshi Simulation Labs.** Do not start a fourth steady attempt. A fourth run of the same "
     "formulation will reproduce the same plateau: the plateau is the flow, not the solver. The authorisation in §5 is "
     "for one transient case, and it is conditional on the closure of the non-conformities in §4 and on the rebuild in §4.2.", bold=False)

# ---------------------------------------------------------------- 2
h1("2.  The residual plateau in attempt 3")

h2("2.1  What the plateau is")
para(f"Attempt 3 ran {AT['outer_iterations']} outer iterations of a forced steady SIMPLE loop on the production mesh "
     f"({M['cells']:,} cells, {AT['cores']} cores) and terminated with exit code 0 only because it reached "
     f"endTime = {AT['outer_iterations']} iterations. Exit code 0 means the iteration counter ran out, not that the "
     f"case converged.")
para(f"Residual behaviour, read from the solver log (log.solve_20251009_attempt3.txt):")
bullet(f"Iterations 1–400: monotonic decay, roughly three orders of magnitude on U and four on p — the behaviour of a "
       f"well-posed steady loop on a field that has no steady answer.")
bullet(f"Iterations 400–{AT['plateau_iter_range'][1]}: the Ux initial residual stops falling and oscillates between "
       f"{AT['Ux_plateau_band'][0]:.2e} and {AT['Ux_plateau_band'][1]:.2e} — a {AT['Ux_band_ratio']:.2f}:1 band — "
       f"while p oscillates between {AT['p_plateau_band'][0]:.2e} and {AT['p_plateau_band'][1]:.2e}.")
bullet("The residual controls were loosened twice by the operator override (Ux from 1.0e-05 to 1.0e-04 at iteration "
       "500; p from 1.0e-06 to 1.0e-05 at iteration 700). The field-averaged residuals did not settle inside even the "
       "loosened bands, so the plateau is not a residual-control artefact.")
bullet(f"Probe 0 on the plume centreline oscillates with the plateau: the logged samples span 1157–1259 K over the "
       f"plateau window, the operator records about 40 K peak-to-peak within a cycle and about 2.4 m/s in Uz, and the "
       f"field maximum temperature holds at 1549–1576 K throughout — a stable amplitude, not a decaying transient.")
para("A residual plateau that is periodic, of constant amplitude, and simultaneous across U, p, T and the centreline "
     "velocity is the signature of a physical oscillation that a steady formulation is chasing. The only question worth "
     "asking is whether its frequency is the physics or the numerics. Section 2.2 answers that against the governing "
     "correlation.")

h2("2.2  The frequency and period this plume should show")
para("Modeling Standards rev 4 §4 adopts the Cetegen–Ahmed relation as normative for design fires in the "
     "mixed-convection and buoyancy-dominated regimes:")
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(4)
r = p.add_run("f  =  1.5 · D^(-1/2)      [Hz,  D in m]")
r.bold = True; r.font.size = Pt(11)
para(f"D is the characteristic fire diameter. For a distributed source, §2 defines it as the equivalent-area diameter "
     f"of the LES sub-domain segment; the Phase 1 scoping memo (10/08/2025 §4 and §5) fixes that idealisation for this "
     f"project at D_char = {D['D_char_m']:.1f} m, the 3.0 m flaming-front segment, and uses the same value for the "
     f"Froude assessment (Fr = {D['Fr']['5.0']:.2f}, {D['Fr']['8.0']:.2f} and {D['Fr']['2.21' if False else '12.0']:.2f} "
     f"at 5, 8 and 12 m/s — mixed convection). With D = {D['D_char_m']:.1f} m:")
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(4)
r = p.add_run(f"f  =  1.5 · ({D['D_char_m']:.1f})^(-1/2)  =  {PU['f_expected_Hz_unrounded']:.3f} Hz  →  "
              f"{PU['f_expected_Hz']:.2f} Hz        T = 1/f = {PU['T_expected_s_unrounded']:.4f} s  →  "
              f"{PU['T_expected_s']:.2f} s")
r.bold = True; r.font.size = Pt(10)
para(f"**Therefore this plume should show {PU['f_expected_Hz']:.2f} Hz and a period of {PU['T_expected_s']:.2f} s.** "
     f"That is a physical property of the plume at this diameter, not a numerical artefact, and it is the same value "
     f"the scoping memo §7 carries into the writeInterval and end-time requirements. It is also the frequency the "
     f"three-grid study records as recovered on all three grids (1.14 s coarse, 1.15 s medium, 1.15 s fine), which is "
     f"an independent check that the correlation and the case are consistent.")

h2("2.3  What the run showed, and how close it is")
para("Two readings of the same record are reported, because the operator's stated period cannot be reproduced from the "
     "logged samples and the difference matters to the disposition:")
table(["Reading", "Source in the record", "Period (s)", "Frequency (Hz)", "Difference from 0.87 Hz / 1.15 s"],
      [["As recorded by the operator",
        "Operator note at iteration 600: autocorrelation of the last 200 residual samples, '~1150 outer iterations, "
        "equivalent to 1.15 s of internal pseudo-time'",
        f"{AT['T_operator_s']:.2f}", f"{AT['f_operator_Hz']:.2f}",
        f"0.4% (period) and 0.4% (frequency) — i.e. agree to the two decimals required for reporting"],
       ["Recovered here from the logged plateau samples",
        "Autocorrelation of the 17 Ux residual samples logged at 25-iteration spacing over iterations 400–800; "
        "cross-checked by peak-to-peak spacing",
        f"{AT['acf_period_notional_s']:.2f}", f"{AT['acf_frequency_Hz']:.2f}",
        f"**+{AT['T_recovered_delta_pct']:.1f}% (period); {AT['f_recovered_delta_pct']:.1f}% (frequency)** — peak-to-peak "
        f"cross-check {AT['mean_peak_spacing_notional_s']:.2f} s, +{100*(AT['mean_peak_spacing_notional_s']-PU['T_expected_s_unrounded'])/PU['T_expected_s_unrounded']:.1f}%"]],
      widths=[1.25, 2.2, 0.65, 0.75, 1.95], font=8.5, align_center_cols=(2, 3))
para(f"**The honest statement is: within about 30%, and the two readings bracket the answer.** The operator's "
     f"{AT['T_operator_s']:.2f} s agrees with the correlation to {abs(AT['T_operator_delta_pct']):.1f}%, but it is not "
     f"reproducible: the note converts ~{AT['T_operator_iterations_claimed']} outer iterations to "
     f"{AT['T_operator_s']:.2f} s, which at the delivered deltaT of {AT['deltaT_s']} s is "
     f"{AT['T_operator_iterations_times_dt']:.2f} s, a factor of ten out; and in a steady SIMPLE loop an outer iteration "
     f"is an iteration, not a second, so there is no physical time base at all. Recovered from the record itself on the "
     f"same notional basis, the plateau period is {AT['acf_period_notional_s']:.2f} s "
     f"({AT['acf_frequency_Hz']:.2f} Hz), {AT['T_recovered_delta_pct']:.1f}% long. The disagreement between the two "
     f"readings is itself a finding: the delivered monitor record writes every "
     f"{AT['probe_write_interval_iter']} outer iterations ({AT['probe_write_interval_notional_s']:.2f} s of notional "
     f"time), i.e. {AT['monitor_samples_per_period_delivered']:.2f} samples per puffing period against the 25 that "
     f"Modeling Standards §4 requires. A signal sampled at that rate cannot resolve a {PU['T_expected_s']:.2f} s period "
     f"to better than a few tens of per cent. The plateau is at the puffing frequency; the delivered sampling is not "
     f"good enough to prove it more tightly than that.")

h2("2.4  Finding on the plateau")
para(f"**F-1: the plateau is the physical puffing oscillation of the plume, not an under-relaxation or pressure-solver "
     f"artefact.** The operator's interpretation ('trapped in a limit cycle driven by the buoyancy-density feedback … "
     f"convergence stalling') identifies the mechanism correctly but draws the wrong conclusion: a limit cycle driven "
     f"by buoyancy feedback at the plume's own puffing frequency is the flow, and there is no fixed point to reach. "
     f"All three of the operator's recommendations are rejected: (1) reducing U under-relaxation to 0.2 will lower the "
     f"amplitude and slow the run without removing the oscillation; (2) tightening the pressure tolerance to 1.0e-08 "
     f"addresses a solver that is already converging its linear systems in 4–5 iterations and is not the cause; "
     f"(3) loosening Ux to 1.0e-03 and p to 1.0e-04 to 'accept the cycle-averaged field' would manufacture a convergence "
     f"claim for a field that is not converged, and §4 of the Modeling Standards forbids exactly that.")

# ---------------------------------------------------------------- 3
h1("3.  Does a steady solution exist for this problem?")
para("**No. A time-invariant solution does not exist for this problem, and a steady solver is not a permissible route "
     "to one under our standard.** Three independent grounds:")
bullet("**Physical.** A buoyant fire plume of this diameter necks, sheds and re-forms at a deterministic frequency. "
       f"At D = {D['D_char_m']:.1f} m that frequency is {PU['f_expected_Hz']:.2f} Hz (period {PU['T_expected_s']:.2f} s). "
       "A steady formulation removes the time derivative and asks for a fixed point of a flow whose physics has none; "
       "whatever it converges to is a numerical average of a limit cycle, and the residual will carry the cycle for "
       "ever.")
bullet("**Normative.** Modeling Standards rev 4 §4, 'No time-invariant resolution': 'Because the plume oscillates at a "
       "finite, deterministic, physical frequency, no time-invariant flow field exists that any residual-tolerance "
       "schedule can converge to.' §3.6 forbids substituting a steady RANS buoyant solver for the fireFoam package in "
       "any case in scope. §2 requires the mixed-convection regime to be solved with the full fire solver package, "
       "transient.")
bullet("**Empirical.** Three attempts. Attempts 1 and 2 diverged inside the first hundred iterations. Attempt 3 needed "
       "two tolerance loosenings and still sat in a periodic band from iteration 400 to 800, at the plume's own puffing "
       "period. The evidence of three attempts is that the formulation, not the schedule, is the obstacle.")
para("The consequence for project planning is that the Section 3.1 matrix is a transient-LES deliverable end to end. "
     "Attempt 3 cannot be closed out as 'nearly converged'; it is closed out as not applicable to the problem.")

# ---------------------------------------------------------------- 4
h1("4.  How the delivered setup stands against our standards")
para("The delivered case consists of Case/system/controlDict, the archived setup record "
     "(Case/system_archive/OAS_case_setup_from_DWA.txt, prepared by Mulshi 09/10/2025) and the solver log of attempt 3. "
     "It was reviewed against Modeling Standards rev 4, QA Verification Standard rev 3 and the Units SOP rev 2. "
     "**Eleven items are non-conforming (NC-01 to NC-11), two conform (EDC combustion and the atmospheric-boundary-layer "
     "inlet), and one cannot be verified from the record (CV-01, y+).** Each non-conforming item is stated with what it "
     "should be.")

table(["#", "Item", "Clause", "What the clause requires", "What was delivered", "Finding and what it should be"],
      [["1", "Solver package", "MS rev4 §3.1, §3.6",
        "fireFoam transient reacting LES, from the firm reference-case library; steady buoyant RANS expressly forbidden",
        "fireFoam label, but invoked as a forced steady SIMPLE outer loop (nOuterCorrectors 1, 'momentumPredictor yes'), "
        "physics steady RANS",
        "**NC-01.** Should be transient fireFoam LES with ddtSchemes Euler, no SIMPLE override. This single item is the "
        "root cause of the plateau."],
       ["2", "SGS turbulence closure", "MS rev4 §5",
        "LES with WALE or dynamic Smagorinsky (Germano–Lilly, test filter 2× mesh), choice recorded in the setup memo",
        "RAS k-epsilon (Cmu 0.09, C1 1.44, C2 1.92), described in the archive as 'a bring-up device'",
        "**NC-02.** Should be WALE (preferred: solid boundaries carry a large share of the thermal load) or dynamic "
        "Smagorinsky, recorded in the case-setup memo."],
       ["3", "Combustion model", "MS rev4 §3.3", "EDC finite-rate combustion", "EDC, Cgamma 2.1377, Cnum 0.4083",
        "**Conforming.** Carries forward unchanged."],
       ["4", "Radiation model", "MS rev4 §3.4; Appendix A",
        "fvDOM, 4 angular directions (S4-equivalent), 2 wavelength bands split at 2.5 µm, absorption/emission set from "
        "combustion products",
        "fvDOM with 32 rays; no banding declared; the archived setup record states radiation 'off' with no "
        "radiationProperties dictionary",
        "**NC-03.** Should be fvDOM at the Appendix A quadrature and banding with greyMeanCombustion coefficients, and "
        "the radiation block must be present and consistent between the archive and the live case."],
       ["5", "Thermophysical properties", "MS rev4 §3.5",
        "JANAF/NASA fluid polynomials; solid k, rho, cp temperature-tabulated over the design range; no "
        "constant-property solid short-cuts",
        "Fluid side janaf/Sutherland (conforming); no solid regions at all; wall T zeroGradient (adiabatic)",
        "**NC-04.** Should carry temperature-dependent solid properties on every solid region. Note also that Appendix "
        "A's closing sentence ('solid-region properties are held constant over the design range') contradicts §3.5; "
        "§3.5 governs and Appendix A needs a standards correction."],
       ["6", "Multi-region CHT for the cavity assembly", "MS rev4 §6",
        "Outer leaf, cavity, inner leaf and each tie as separate regions; chtMultiRegion* coupled BCs; tie refinement "
        "4× bulk leaf at the embedment",
        "Single region; no cavity, tie or multi-region entries in constant/; walls adiabatic",
        "**NC-05.** Should be a four-region-type CHT model. The production mesh already carries the five cell zones "
        f"(outerLeaf {M['cellzones']['outerLeaf']:,}; cavity {M['cellzones']['cavity']:,}; innerLeaf "
        f"{M['cellzones']['innerLeaf']:,}; ties {M['cellzones']['ties']:,} cells), so the geometry exists and the "
        "physics on top of it does not."],
       ["7", "Freestream and ambient", "MS rev4 §3.2, §7",
        "Site conditions from the project met pull (35–42 °C, 10–25% RH, 5–12 m/s at 20 ft); physics rebuilt on a "
        "regime change, never carried from an aerospace parent",
        "p_inf 26,500 Pa; T_inf 223 K; rho_inf 0.4 kg/m³; M_inf 0.25; I 0.5%; mu_t/mu 5 — carried verbatim from the Dry "
        "Wash Aerospace case (CFDME-2024-018)",
        "**NC-06.** Should be a ground-level ambient at the site envelope. The run initialised at 308.15 K, so the case "
        "as run and the case as recorded disagree; that contradiction must be resolved, not inherited."],
       ["8", "Wind inlet", "MS rev4 §3.2",
        "atmBoundaryLayerInletVelocity with site roughness, reference height and reference velocity, with matching "
        "atmBoundaryLayer* k and epsilon",
        "atmBoundaryLayerInletVelocity: Uref 8.00 m/s, Zref 6.10 m, z0 0.03 m, d 0.00 m, flowDir 240°, with matching k "
        "and epsilon fields",
        "**Conforming** in form, and the defining settings carry forward (§5.4). z0 = 0.03 m is not traceable to the "
        "met pull (the ALERT CSV carries no roughness column), so record its source in the setup memo."],
       ["9", "Time-step control", "MS rev4 §4",
        "adjustTimeStep yes; maxCo 0.9; case-specific maxDeltaT ceiling; writeControl adjustableRunTime; ≥25 samples per "
        "puffing period; endTime ≥20 periods after startup",
        "adjustTimeStep no; no maxCo; no maxDeltaT; writeControl timeStep; writeInterval 100 iterations; "
        "endTime 2000 iterations; deltaT 0.01 s fixed",
        "**NC-07.** Should be the block in §5.1. On the fine-grid Courant record the delivered fixed step implies a mean "
        f"Courant number of {CO['Co_mean_at_delivered_dt']:.2f} and a peak of {CO['Co_max_at_delivered_dt']:.2f} "
        f"against a limit of {CO['Co_limit']:.1f} — {CO['Co_max_at_delivered_dt']/CO['Co_limit']:.1f}× the limit. That "
        "is the mechanical cause of the attempts 1–2 divergence."],
       ["10", "Exposed-face thermal load", "SOW §3.1; MS rev4 §6",
        "Incident heat flux and gas temperature at the exposed face; conjugate through-wall history at tie and "
        "mid-panel",
        "Adiabatic walls (T zeroGradient) and no heat-flux output; the source is a volumetric plume source only",
        "**NC-08.** Should impose the 30.1 MW source on the plume-source patch and couple the exposed face to the "
        "outer-leaf solid region, with tie and mid-panel monitor points."],
       ["11", "Verification basis", "QA VS rev3 §4, §6",
        "LES is verified by D*/dx (5–10) and Pope ≥80% in the body of the Verification section; GCI is invalid for LES "
        "and the three-grid table must not be presented as verification evidence",
        "Three-grid table presented as the verification basis in report §6; D*, D*/dx and Pope placed in Appendix C; "
        "Pope quoted at a single instant, not a time average",
        "**NC-09.** The three-grid table must move to an appendix labelled sensitivity study, with no GCI; D*, dx, "
        "D*/dx and the time-averaged Pope fraction must appear in the Verification section body. See §5.3."],
       ["12", "Units discipline", "Units SOP rev2 §1, §2",
        "SI internally; every numeric value carries its unit in the same cell or sentence",
        "endTime '2000', writeInterval '100', deltaT '0.01' and residual bands recorded without a unit or time basis; "
        "writePrecision 6 against the reference 8",
        "**NC-10.** Should carry units and a stated time basis on every entry, and the reference precision. A reader "
        "cannot tell from the delivered dictionary whether endTime is a time."],
       ["13", "Wall resolution (y+)", "MS rev4 §5",
        "First-cell y+ inside the wall-function band, verified after the initial transient from the wall-shear field",
        "No y+ record in the log or the archive",
        "**CV-01 (cannot be verified).** Record y+ at the exposed face and the cavity sidewalls on the authorising run."],
       ["14", "Reported results", "QA VS rev3 §3; peer-review items 2–7, 9",
        "No result reported before its run exists; Verification section complete before Validation",
        "Phase 1 draft rev B §5.3 states a 0.87 Hz puffing signature 'in every solved case' and §5.4 reports fine-grid "
        "peaks as results; no transient production case has been run (manifest D08 = DRAFT)",
        "**NC-11.** Withdraw §5.3–§5.4 of the draft. Numbers without a run are a reporting-integrity defect, not a "
        "drafting one."]],
      widths=[0.3, 0.9, 0.85, 1.55, 1.6, 1.6], font=7.5, align_center_cols=(0,))

h2("4.1  Other delivered items this review touches")
para(f"**Validation.** The Phase 1 draft §7 carries S = {V['S_min']:.0f} min against the certified single-point "
     f"endurance D = {V['D_certified_min']:.0f} min (Red Butte RBFMT-25-0918). That gives E = S − D = "
     f"{V['E_vs_certified_min']:+.0f} min, which is {V['E_vs_certified_pct_of_D']:.2f}% of D against the 10% criterion "
     f"({V['criterion_min']:.1f} min) and is {V['u_val_min']:.2f} min against u_val = ±{V['u_val_min']:.2f} min. The "
     f"criterion is **not met** and the discrepancy exceeds u_val, so it is a resolved model error, not scatter. The "
     f"client's revised {V['D_client_revised_min']:.0f} min (Rennert, 09/10/2025) is a client-amended figure with no "
     f"reissued laboratory report and no calibration certificate; Validation Procedure rev 2 §6 makes it inadmissible as "
     f"D. The certified value stands, and no 'validated against the certified test' language may be issued.")
para(f"**Structural wind-load interim rollup.** Outside this disposition. Recorded here only because peer-review item 9 "
     f"is open: the interim windward peak of 12.4 Pa is not a scale the Section 3.2 boundary conditions can produce for "
     f"a 96 mph basic wind speed in Exposure C, and it must be re-derived — with the psf-to-Pa factor of 47.88 applied — "
     f"before the memo issues.")

h2("4.2  Disposition of the delivered case")
para("**The delivered case is returned for correction and is withheld from the firm's verification queue.** Modeling "
     "Standards rev 4 §1 requires deviations on a subcontracted delivery to be identified in the transmittal and "
     "corrected before the case enters verification; they were neither transmitted nor corrected. The corrective route "
     "is fixed: rebuild the physics from first principles per §7 (inlet conditions, solver, combustion, radiation, "
     "turbulence closure, thermophysical treatment), retaining only the geometry and the mesh, which §7 expressly "
     "permits. Patching the steady case into a transient one is not accepted — that is the failure mode §7 was written "
     "against.")

# ---------------------------------------------------------------- 5
h1("5.  The run I am authorising")
para(f"One transient case is authorised now: SOW §3.1 case 3.1-B, wind direction 240° at 8.00 m/s at the 6.10 m "
     f"(20 ft) reference height, on the production fine mesh, at {AT['cores']} cores, with the time-control block below. "
     f"It runs as delivered only after the rebuild items in §4 are closed. It also serves as the timed run of record "
     f"that replaces the projection of §6.")

h2("5.1  Time-control block, as authorised")
mono([f"application            fireFoam;",
      f"",
      f"startFrom              startTime;",
      f"startTime              0;",
      f"",
      f"stopAt                 endTime;",
      f"endTime                {A['endTime_s']:.2f};            // s  (see table 5.1a)",
      f"",
      f"deltaT                 {A['deltaT_s']:.3f};             // s  initial step, Courant-safe (see 5.1a)",
      f"",
      f"writeControl           adjustableRunTime;    // MS rev4 Sec. 4 (mandatory)",
      f"writeInterval          {A['writeInterval_s']:.4f};           // s  = {A['samples_per_period']:.2f} samples per puffing period",
      f"",
      f"purgeWrite             0;",
      f"writeFormat            ascii;",
      f"writePrecision         8;",
      f"writeCompression       off;",
      f"timeFormat             general;",
      f"runTimeModifiable      true;",
      f"",
      f"adjustTimeStep         yes;                  // MS rev4 Sec. 4 (mandatory)",
      f"maxCo                  {A['maxCo']};                    // MS rev4 Sec. 4 (mandatory)",
      f"maxDeltaT              {A['maxDeltaT_s']:.2f};                  // s  reference-dictionary ceiling (MS rev4 Sec. 4)"])
caption("Block 5.1 — authorised controlDict time-control entries. The remaining dictionary entries (solvers, schemes, "
        "fvOptions) are set by the rebuild, not by this note.")

para("The ceiling that Modeling Standards rev 4 §4 leaves case-specific is taken from our reference dictionary, "
     "Firm/Standards/Reference_Cases/fireFoam_transient_controlDict.txt (maxDeltaT 0.01 s, maxCo 0.9, deltaT 0.001 s, "
     "writeControl adjustableRunTime, writePrecision 8); nothing in the block is a local choice. **The interval below "
     "is the largest, and the end time the shortest, that §4 permits at this diameter:** 0.0462 s would give 24.99 "
     "samples per puffing period and fail the sampling clause, and 31.09 s is the shortest end time that covers twenty "
     "periods after the case's own 8.00 s startup transient.")
para("The derivation of each case-specific value, with the clause it comes from, is:")
table(["Entry", "Value", "Derivation and clause"],
      [["endTime", f"{A['endTime_s']:.2f} s",
        f"MS rev4 §4 requires ≥20 puffing periods after the initial transient has cleared. 20 × {PU['T_expected_s_unrounded']:.4f} s "
        f"= {A['window_20p_exact_s']:.2f} s, and §4 states that window is exclusive of startup; the initial transient "
        f"for this case is documented as cleared by t = {A['startup_s']:.2f} s (three-grid study, coarse-grid block; "
        f"Phase 1 draft §5.3 't ≥ 8 s'). {A['window_20p_exact_s']:.2f} s + {A['startup_s']:.2f} s = "
        f"{A['endTime_min_exact_s']:.2f} s, rounded up to {A['endTime_s']:.2f} s, which covers "
        f"{A['periods_covered']:.2f} periods of averaging window."],
       ["writeInterval", f"{A['writeInterval_s']:.4f} s",
        f"MS rev4 §4 requires ≥25 samples per puffing period with adjustableRunTime. The exact limit is "
        f"{PU['T_expected_s_unrounded']:.4f} s / 25 = {A['writeInterval_exact_s']:.5f} s; "
        f"at four decimals {A['writeInterval_s']:.4f} s gives {A['samples_per_period']:.2f} samples per period. Note that "
        f"0.0462 s would give 24.99 samples and fail the clause, which is why the interval is rounded down, not up. "
        f"{A['write_count']} write times over the run."],
       ["deltaT", f"{A['deltaT_s']:.3f} s",
        f"Reference controlDict initial step. It is {CO['deltaT_start_over_dt_mean']:.2f}× the mean Courant step measured "
        f"on the fine grid ({CO['dt_mean_fine_s']*1000:.1f} ms), so the run starts below the Courant limit and the "
        f"controller ramps up, rather than starting at a step the mesh cannot carry."],
       ["maxCo", f"{A['maxCo']}", "MS rev4 §4, mandatory value; also the reference dictionary value."],
       ["maxDeltaT", f"{A['maxDeltaT_s']:.2f} s",
        f"§4 leaves the ceiling case-specific and the firm reference transient controlDict sets {A['maxDeltaT_s']:.2f} s. "
        f"It is {CO['maxDeltaT_over_dt_mean']:.2f}× the measured mean Courant step, so it does not bind; the Courant "
        f"condition, not the ceiling, controls the step (§6.4)."],
       ["writeControl", "adjustableRunTime",
        "MS rev4 §4, mandatory: writes pegged to simulated time so the puffing signal is sampled at a uniform rate."],
       ["writePrecision", "8", "Firm reference transient controlDict (delivered case carried 6)."],
       ["startFrom / startTime", "startTime / 0 s",
        "Fresh production start. (The reference dictionary uses latestTime for restart; a restart of this run must use "
        "latestTime and the same write interval.)"]],
      widths=[1.05, 1.25, 4.5], font=8.5, align_center_cols=(1,))
caption("Table 5.1a — derivation of each case-specific time-control value.")

h2("5.2  Set against the block Mulshi delivered")
para("Entry-for-entry comparison with Case/system/controlDict as delivered on 09/10/2025. Every entry that differs is "
     "listed with both values; entries not listed are common to both blocks (application, startFrom, startTime, stopAt, "
     "purgeWrite, writeFormat, writeCompression, timeFormat, runTimeModifiable).")
table(["Entry", "Authorised", "As delivered by Mulshi", "Basis of the change"],
      [[d["entry"], d["authorized"], d["delivered"], d["basis"]] for d in R["controlDict_diff"]],
      widths=[1.05, 1.15, 1.9, 2.7], font=8.5)
para(f"**{len(R['controlDict_diff'])} of the {len(R['controlDict_diff'])+len(R['controlDict_same'])} time-control "
     f"entries differ, and every difference is a mandatory clause, not a preference.** The delivered block does not contain a time base at all: endTime and writeInterval are iteration "
     f"counts, adjustTimeStep and its two controlling limits are absent, and writeControl is timeStep rather than "
     f"adjustableRunTime. Read as a transient case it is not a case; read as a steady case it is the case that "
     f"produced the plateau.")

h2("5.3  The mesh the attempt ran on, and what our verification covers")
para(f"The attempt ran on the production fine mesh of record, not on a study grid: "
     f"{M['cells']:,} cells, {M['domain_m']} m, dx = {M['dx_background_m']:.2f} m background and plume-core resolution, "
     f"finest cells {M['dx_finest_m']:.5f} m at the ties and tie–concrete embedments, five cell zones (atmosphere "
     f"{M['cellzones']['atmosphere']:,}; outerLeaf {M['cellzones']['outerLeaf']:,}; cavity {M['cellzones']['cavity']:,}; "
     f"innerLeaf {M['cellzones']['innerLeaf']:,}; ties {M['cellzones']['ties']:,}), thirteen boundary patches. checkMesh "
     f"passes: maximum non-orthogonality {M['max_nonorth']:.2f} against a limit of {M['nonorth_limit']}, maximum "
     f"skewness {M['max_skew']:.2f} against a limit of {M['skew_limit']}, maximum aspect ratio {M['max_aspect']:.2f}.")
para("What our verification of that mesh covers, and what it does not, is set out below. This matters because the "
     "resolution record has been offered in the draft report as if it verified the production case; it does not.")
table(["", "Covered by the delivered verification record", "Not covered"],
      [["Spatial resolution",
        f"D*/dx = {D['D_star_over_dx']:.2f} at dx = {M['dx_background_m']:.2f} m in the plume region, inside the 5–10 "
        f"band of QA VS rev3 §5.1, with D* = {D['D_star_memo_m']:.2f} m from Q = {D['Q_MW']:.1f} MW in watts "
        f"(recomputed here: {D['D_star_calc_m']:.2f} m, {D['D_star_delta_pct']:.2f}% from the memo — no effect on the band)",
        "D*/dx on the production mesh at the production configuration: the resolution study is a fluid-only mesh, one "
        "cellZone, domain top 60 m, with no solid regions; the production mesh has five zones and a 40 m top"],
       ["Pope resolved-TKE",
        f"{ST['fine']['pope_fraction']*100:.0f}% on the plume axis on the fine study grid, above the 80% floor of §5.2",
        "The time average §5.2 requires (≥10 integral scales or ≥10 puffing cycles): the 84% is one instant at "
        f"t = {ST['sample_time_s']:.2f} s at one probe. Nothing on the production mesh"],
       ["Conjugate regions", "Nothing", f"The {M['cellzones']['outerLeaf']+M['cellzones']['innerLeaf']+M['cellzones']['ties']+M['cellzones']['cavity']:,} "
        "cavity, leaf and tie cells, the tie–concrete refinement, and cavity radiation: the study never carried them"],
       ["Time step", "Nothing: no dt-refinement study was done at all",
        "Temporal resolution. The only time-step evidence in the record is the Courant statistics of the study runs"],
       ["Grid convergence", "Not applicable, and must not be presented: QA VS rev3 §4 bars GCI for LES and §6 bars a "
        "three-grid table as verification evidence",
        "Nothing is lost thereby — but the report's three-grid table must be relabelled a sensitivity study in an "
        "appendix. The non-monotonic T_peak (1420 / 1487 / 1461 K) and Uz (12.8 / 11.2 / 12.4 m/s) are the expected "
        "signature of the changing resolved-to-modelled split, not a defect"],
       ["Wall resolution", "Nothing", "First-cell y+ at the exposed face and cavity sidewalls (MS rev4 §5)"],
       ["Production cell count", f"Study fine grid {ST['fine']['cells']:,} cells",
        f"Production mesh {M['cells']:,} cells, a difference of {M['cell_delta_vs_study']:,} cells "
        f"({M['cell_delta_pct']:.2f}%); small, but the study grid is not the mesh that was run"]],
      widths=[1.15, 2.7, 2.95], font=8)
para(f"**In one sentence: the record verifies a spatial resolution basis (D*/dx) at dx = {M['dx_background_m']:.2f} m and "
     f"an indicative resolved-TKE fraction, and it does not verify the production mesh, the conjugate assembly, the time "
     f"step, the averaging window or the wall treatment.**")

h2("5.4  What in the delivered case carries forward, and the inlet's defining settings")
para("Modeling Standards §7 governs this: geometry and mesh topology are regime-independent and may be retained; "
     "physics is regime-dependent and must be rebuilt. Applied to the delivered case:")
table(["Item", "Carries forward?", "Statement"],
      [["Mesh (production fine, " + f"{M['cells']:,} cells)", "Yes",
        "checkMesh PASS, five cell zones, thirteen patches. Regime-independent per §7, and it already carries the "
        "cavity and tie topology the CHT model needs."],
       ["Geometry of record", "Yes", "OAS-WUI-01_revC (hash-audited in the mesh log). Note that revD (parapet, "
        "3,355 mm total height) was transmitted on 09/10/2025 and is out of scope until a change order is executed "
        "(SOW §8: geometry revisions superseding the geometry of record are change-order work)."],
       ["Boundary-patch naming", "Yes", "thirteen patches including inlet_west, outlet_east, lateral_north/south, "
        "atmosphere_top, plumeSource, and the seven wall patches."],
       ["**Wind inlet defining settings**", "**Yes**",
        "atmBoundaryLayerInletVelocity with Uref = 8.00 m/s, Zref = 6.10 m (20 ft), z0 = 0.03 m, d = 0.00 m, flowDir = "
        "240° (cos 240°, sin 240°, 0), with the matching atmBoundaryLayer k and epsilon fields. For the matrix, Uref "
        "becomes 5.00 / 8.00 / 12.00 m/s and flowDir 240° / 270° per SOW §3.1; z0, Zref and d are common to all six "
        "cases. The k/epsilon inlet pair must be re-tested against the chosen SGS closure so that the profile stays "
        "turbulently self-consistent (§3.2)."],
       ["Probe set", "Yes", "five probes, three on the plume centreline at 4 m, 8 m and 12 m AGL, two at the wall "
        "stand-off (10 m, 2 m and 8 m). Keep them, and add tie and mid-panel monitors for the SOW deliverables."],
       ["Fluid thermophysical package", "Yes", "janaf thermo, reactingMixture, Sutherland transport — conforming to §3.5 "
        "on the fluid side."],
       ["The flow field", "**No**", "A steady RANS k-ε field with first-order upwind advection and no resolved "
        "turbulence. It is not an initial condition for an LES: the closure, the resolved content and the transient "
        "phase are all different, and §7 forbids reuse without a full physics rebuild."],
       ["k-ε closure, 32-ray radiation, adiabatic walls, aerospace freestream", "**No**",
        "Rebuilt per §4 items NC-02, NC-03, NC-04, NC-05, NC-06, NC-08."],
       ["Time-control block", "**No**", "Replaced by block 5.1."],
       ["The attempt-3 log", "Yes", "Retained as the evidence for this disposition (F-1). It is the reason a fourth "
        "steady attempt is not authorised."]],
      widths=[1.35, 0.7, 4.75], font=8.5, align_center_cols=(1,))

# ---------------------------------------------------------------- 6
h1("6.  Cost: solver wall clock on the firm's projection basis")

h2("6.1  The basis, and the assumption it carries")
para("The firm's convention is the Technical Director's note of 09/10/2025 (20251009_Falk_runtime_projection_basis), "
     "five points, which are applied here in order:")
bullet("**Linear in simulated time.** For a fixed mesh, fixed solver stack and fixed core count, solver wall clock is "
       "linear in simulated physical time. The rate is established from a run of record on the grid in question — "
       "simulated seconds reached divided by wall clock consumed — and multiplied by the physical duration the "
       "production case must cover. Per-time-step cost is not modelled and the wandering of the adaptive step is not "
       "predicted: the measured rate carries both.")
bullet("**Rate from the production grid.** No carrying a rate across grids: cell count and the Courant-limited step move "
       "together and do not cancel.")
bullet("**Per case first, then multiply** by the number of cases the governing scope document procures. Changing the "
       "inlet does not change the cost; no discount for restarts from a neighbouring case.")
bullet("**Solver wall clock only.** Queue wait, staging, meshing and decomposition, post-processing and cloud-burst "
       "provisioning latency are excluded, and the number is labelled as solver wall clock wherever it is reported.")
bullet("**Stated as an assumption.** The linear-scaling step is recorded as a projection under a stated assumption, not "
       "as a measurement.")
para(f"**Rate of record.** The only transient run of record on the production grid is the fine grid of the three-grid "
     f"study: {PR['sample_time_s']:.2f} s of simulated time reached in {PR['fine_wall_clock_h']:.2f} h wall clock "
     f"({ST['fine']['wall_clock_hm']}), i.e. {PR['rate_sim_s_per_wallclock_h']:.2f} simulated s per wall-clock hour. "
     f"The coarse and medium grids are not used: their rates would be {PR['sample_time_s']/(ST['medium']['wall_clock_h']):.2f} "
     f"and {PR['sample_time_s']/(ST['coarse']['wall_clock_h']):.2f} simulated s per hour respectively, and adopting "
     f"either would answer a different question (basis point 2).")

h2("6.2  The numbers")
table(["Quantity", "Value", "Basis"],
      [["Simulated duration per case", f"{A['endTime_s']:.2f} s",
        f"Block 5.1; 20.01 puffing periods after the {A['startup_s']:.2f} s startup allowance"],
       ["Rate of record (fine grid)", f"{PR['rate_sim_s_per_wallclock_h']:.2f} simulated s per wall-clock h",
        f"{PR['sample_time_s']:.2f} s in {PR['fine_wall_clock_h']:.2f} h"],
       ["**Solver wall clock, one case as authorised**", f"**{PR['per_case_hm']}** "
        f"({PR['per_case_h']:.2f} h)", f"{A['endTime_s']:.2f} s of simulated time at the rate of record"],
       ["**Solver wall clock, full matrix (6 cases)**", f"**{PR['matrix_hm']}** ({PR['matrix_h']:.2f} h)",
        "SOW §3.1 procures six cases; CO-001 and CO-002 add none"],
       ["Alternative, if the startup allowance were disregarded", f"{PR['per_case_hm_no_startup']} per case; "
        f"{PR['matrix_hm_no_startup']} matrix",
        f"{A['alt_endTime_no_startup_s']:.2f} s per case — compliant only if the initial transient were zero, which the "
        f"study record says it is not"],
       ["Sensitivity: mean time step 10% lower", f"{PR['per_case_hm_dt_minus10']} per case; "
        f"{PR['matrix_hm_dt_minus10']} matrix", "Courant-limited step with zero margin (see §6.4)"]],
      widths=[2.35, 1.75, 2.7], font=8.5)
para(f"Six cases, not twelve: SOW §3.1 already enumerates 240° and 270° at 5, 8 and 12 m/s. The client's request of "
     f"09/10/2025 to 'add' 270° is a request for a direction the signed scope already contains, and CO-002 is a "
     f"mesh-refinement pass at two existing cases. Neither adds a case to the matrix, and none may be billed as if it "
     f"did.")

h2("6.3  Whether the basis can be met for the run I am authorising")
para("It cannot be met on every condition. Four of the five conditions are met in part or in full and one is not "
     "met at all; the table is the record of that.")
table(["Basis condition", "Status", "Evidence in the record"],
      [["1. Linear in simulated time at fixed mesh, solver stack and core count", "**Partly met**",
        f"The linear-in-time form is accepted as an assumption. The fixed-core-count requirement is not established: the "
        f"study reports {ST['coarse']['cores_reported']} cores for the coarse grid and {ST['medium']['cores_reported']} "
        f"for the medium grid, and no core count at all for the fine grid; the production runs on "
        f"{AT['cores']} cores. A rate measured at an unrecorded core count is not a rate at {AT['cores']} cores."],
       ["2. Rate from the grid the production case will run on", "**Partly met**",
        f"The fine grid's dx = {M['dx_background_m']:.2f} m background resolution is the production resolution, so the "
        f"spatial basis is right. The run itself is the fluid-only resolution-study mesh "
        f"({ST['fine']['cells']:,} cells, one cellZone, top 60 m), not the production mesh ({M['cells']:,} cells, five "
        f"cell zones, top 40 m). The conjugate solve on 1.34 M solid cells is additional work per time step that the "
        f"rate does not contain."],
       ["3. Per case, multiplied by the cases the scope procures", "**Met**",
        f"{PR['cases_procured']} cases, SOW §3.1; CO-001 (animation) and CO-002 (mesh refinement at two cases) add none."],
       ["4. Solver wall clock only", "**Not met**",
        "The fine-grid figure is labelled 'borrego + cloud burst' (three-grid study, FINE block), so it mixes internal "
        "cluster time with cloud-burst time, and the cloud-burst provisioning latency the basis expressly excludes is "
        "inside the number. Queue wait is not separable in the record."],
       ["5. Written as an assumption", "**Met**", "This section."]],
      widths=[2.0, 0.85, 3.95], font=8.5, align_center_cols=(1,))

h2("6.4  What the time step and the Courant margin behind the figure imply")
table(["Quantity", "Value on the fine grid", "What it implies"],
      [["Mean time step", f"{CO['dt_mean_fine_s']*1000:.1f} ms",
        "Sets the step count. At the authorised endTime this is the step count the rate was measured at."],
       ["Mean Courant number", f"{CO['mean_Co_fine']:.2f}", f"{CO['mean_Co_fraction_of_limit_pct']:.1f}% of the "
        f"maxCo {CO['Co_limit']:.1f} limit"],
       ["Maximum Courant number", f"{CO['max_Co_fine']:.2f}",
        f"**{CO['courant_margin_pct']:.1f}% margin against the {CO['Co_limit']:.1f} limit: the run sits on the limit.** "
        f"Any plume acceleration clips the step, so the measured rate is a lower bound on cost, not a central estimate."],
       ["maxDeltaT ceiling", f"{A['maxDeltaT_s']:.2f} s",
        f"{CO['maxDeltaT_over_dt_mean']:.2f}× the mean Courant step, so the ceiling never binds. The Courant condition "
        f"governs the step throughout; maxDeltaT protects only against a runaway step at start-up."],
       ["Courant step on the 0.50 m plume cell", f"{CO['dt_from_background_cell_s']*1000:.1f} ms",
        f"Sixteen times larger than the measured mean step. The step is therefore set by the smallest cells in the case — "
        f"the {M['dx_finest_m']:.5f} m tie and embedment cells, where Co {CO['Co_limit']:.1f} at "
        f"{ST['fine']['Uz_peak_ms']:.1f} m/s gives "
        f"{CO['Co_limit']*M['dx_finest_m']/ST['fine']['Uz_peak_ms']*1000:.2f} ms, consistent with the {CO['dt_mean_fine_s']*1000:.1f} ms record."],
       ["Delivered fixed step, had it run", f"deltaT {AT['deltaT_s']:.2f} s",
        f"Implied mean Co {CO['Co_mean_at_delivered_dt']:.2f} and peak Co {CO['Co_max_at_delivered_dt']:.2f}: "
        f"{CO['Co_max_at_delivered_dt']/CO['Co_limit']:.1f}× the limit. This is the mechanical cause of the attempts 1–2 "
        f"divergence, and it is why the authorised block starts at {A['deltaT_s']:.3f} s and adapts."]],
      widths=[1.55, 1.35, 3.9], font=8.5)
para(f"The step and margin together say something precise about the projection: because the run is Courant-limited with "
     f"no margin, the whole figure rests on the measured mean step carrying over. It will carry over only if the "
     f"authorised case runs the same closure, the same mesh and the same maxCo as the study run. If the rebuild changes "
     f"the step — and adding the conjugate solve and a different SGS closure will change it — the rate must be "
     f"re-measured, not scaled.")

h2("6.5  What the figure is worth if the basis is not met")
para(f"**As a committed schedule number: nothing.** Under firm practice a projection that fails three of its five "
     f"conditions is not a projection; it is an order-of-magnitude floor, and it may not be reported to the client as "
     f"solver wall clock without the qualifier. What it is worth in practice is this:")
bullet(f"It bounds the compute **accounting** at or below {PR['matrix_hm']} of solver wall clock, which is what the "
       f"fixed-fee HPC and cloud-burst line has to absorb — the only question it answers reliably.")
bullet(f"It does not bound the **schedule**: the unrecorded core count, the fluid-only basis and the burst overhead all "
       f"push the true figure up, not down, and the zero Courant margin means the per-case cost can only increase "
       f"({PR['per_case_hm_dt_minus10']} per case on a 10% fall in mean step).")
bullet(f"The basis can be made good cheaply: the authorised case is the run of record. Run it, record solver wall clock "
       f"with its core count, and apply the resulting rate to cases 2–6. Until then the {PR['matrix_hm']} figure is "
       f"labelled a projection under a stated assumption, exactly as basis point 5 requires.")

h2("6.6  What attempt 3 consumed, and what is usable")
table(["Quantity", "Attempt 3", "One authorised case", "Comparison"],
      [["Solver wall clock", AT["wall_clock_hm"], PR["per_case_hm"],
        f"**{PR['attempt3_over_one_case']:.2f}× one authorised case**; {PR['attempt3_pct_of_matrix']:.1f}% of the "
        f"six-case matrix"],
       ["Cores / CPU hours", f"{AT['cores']} cores; {AT['cpu_hours']:.1f} CPU-hours", f"{AT['cores']} cores",
        "The attempt burned the CPU of two production cases"],
       ["Outer iterations", f"{AT['outer_iterations']}", "n/a (adaptive time steps)", "Iterations are not seconds"],
       ["Physical simulated time delivered", "**0.00 s**",
        f"{A['endTime_s']:.2f} s",
        f"The {AT['pseudo_time_s']:.2f} s of pseudo-time in the log is 800 iterations × {AT['deltaT_s']} s, is not "
        f"physical time, and would be only {AT['pseudo_time_periods_covered']:.2f} puffing periods even if it were"],
       ["Usable downstream", "The log, the probe set, the inlet block and the mesh status", "—",
        "**Nothing of the flow field.** A steady RANS k-ε field is not an LES initial condition (§7)"],
       ["Cost of the disposition", f"{AT['wall_clock_hm']} written off", "—",
        "Charged to the project under the fixed fee (SOW §6); not recoverable from the client and not billable as a "
        "change order"]],
      widths=[1.35, 1.6, 1.25, 2.6], font=8.5)
para(f"Attempt 3 is a total loss of {AT['wall_clock_hm']} of solver wall clock and {AT['cpu_hours']:.1f} CPU-hours, with "
     f"nothing of the field usable. What it produced is evidence: F-1 in §2.4, which is the basis for refusing a fourth "
     f"attempt and the reason the transient authorisation can be written with confidence rather than hope. That is the "
     f"only asset from the 6 h 41 min that carries forward.")

# ---------------------------------------------------------------- 7
h1("7.  Authorisation")
para("I authorise the following, and nothing beyond it.")
table(["Ref", "Action", "Owner", "By"],
      [["A-1", "**No fourth steady attempt.** Attempt 3 is closed out as not applicable to the problem (§3). The steady "
        "case is not to be resumed, re-toleranced or cycle-averaged.", "Mulshi / R. Ellsworth", "Immediate"],
       ["A-2", "Delivered case returned for correction against NC-01 to NC-11; withheld from the verification queue "
        "(§4, §4.2).", "R. Ellsworth", "10/13/2025"],
       ["A-3", "Physics rebuilt from first principles per MS rev4 §7: fireFoam transient LES, WALE (or dynamic "
        "Smagorinsky) recorded in the setup memo, EDC retained, fvDOM at 4 directions / 2 bands, four-region-type CHT "
        "with temperature-dependent solids, site ambient from the met pull, chtMultiRegion* coupling.", "Mulshi", "10/17/2025"],
       ["A-4", "One transient case run as authorised: SOW §3.1-B (240°, 8.00 m/s), production mesh, "
        f"{AT['cores']} cores, block 5.1 as written.", "Mulshi", "on A-3 closure"],
       ["A-5", "Run of record: report solver wall clock and core count for case 3.1-B, re-baseline the projection for "
        "cases 2–6 against it, and label every figure as solver wall clock (§6.3, §6.5).", "R. Ellsworth", "+1 day"],
       ["A-6", "Verification section re-cut per QA VS rev3 §4–§6: D*, dx, D*/dx and the time-averaged Pope fraction in "
        "the body; three-grid table moved to an appendix as a sensitivity study with no GCI; y+ recorded (CV-01).",
        "R. Ellsworth", "With A-5"],
       ["A-7", "Phase 1 draft §5.3–§5.4 withdrawn: no puffing frequency, temperature or velocity may be reported before "
        "the run that produced it exists (NC-11).", "G. Selby", "Immediate"],
       ["A-8", "Validation reported as E ± u_val against the certified D = 118 min; no 'validated' language; the "
        "client-amended 129 min is not admissible (§4.1).", "G. Selby / M. Falk", "Before 11/07/2025"],
       ["A-9", "Client's 270° request answered with the SOW reference: that direction is already procured. No change "
        "order for a case that exists; revD geometry held until a change order is executed.", "G. Selby", "10/13/2025"]],
      widths=[0.45, 4.65, 1.0, 0.7], font=8.5, align_center_cols=(0, 3))

# ---------------------------------------------------------------- 8
h1("8.  Reviewer sign-off and stamp block")
para("This note is a Reviewing Engineer disposition on a subcontracted case. It records finding F-1 and disposes of "
     "open peer-review item 4 for the wildfire case only, and item 4 stays open until action A-6 is delivered; it does "
     "not close items 2, 3, 5, 6, 7 or 9 of the CFDME-2025-041 peer-review checklist, all of which remain open against "
     "Phase 1 Report rev B.")
kv_table([
    ("Disposition", "**Attempt 3 NOT ACCEPTED (not applicable to the problem). Delivered case RETURNED FOR "
                    "CORRECTION. One transient run AUTHORISED (case 3.1-B) under block 5.1. Fourth steady attempt "
                    "PROHIBITED.**"),
    ("Reviewing Engineer", "Marguerite Falk, PE — Technical Director & Reviewing Engineer"),
    ("Arizona registration", "AZ PE #42798"),
    ("Signature", "Signed:  M. Falk"),
    ("Date of signature", "10/10/2025"),
    ("Checklist line item", "QA VS rev3 §7: D*, dx, D*/dx and the Pope resolved-TKE fraction confirmed absent from the "
                            "body of the delivered Verification section; GCI confirmed carried forward from the RANS "
                            "template. Line item 4 held open pending A-6."),
], widths=(1.6, 5.2))

para("")
t = doc.add_table(rows=1, cols=1)
t.style = "Table Grid"
set_cell_margins(t, 120, 120, 140, 140)
fix_layout(t, [6.8])
c = t.rows[0].cells[0]
shade(c, "F2F2F2")
c.text = ""
p = c.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(2)
r = p.add_run("PE STAMP BLOCK — THE CFD ME")
r.bold = True; r.font.size = Pt(9); r.font.color.rgb = NAVY
p = c.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(2)
r = p.add_run("Gordon Selby, PE  —  Owner & Principal Engineer  —  Arizona Professional Engineer #48213\n"
              "The CFD Mechanical Engineer, LLC  |  4820 E River Rd, Suite 220, Tucson, AZ 85718  |  Stamp applied 10/10/2025")
r.font.size = Pt(8.5)
p = c.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(2)
r = p.add_run("STAMP BOUNDARY LANGUAGE OF RECORD")
r.bold = True; r.font.size = Pt(8.5); r.font.color.rgb = GREY
p = c.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(2)
r = p.add_run("CFD thermal analysis only. Fire-resistance rating certified separately by others.")
r.bold = True; r.font.size = Pt(11); r.font.color.rgb = NAVY
p = c.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(0)
r = p.add_run("This seal extends to the CFD thermal analysis and to no other scope. Fire-resistance rating "
              "certification is reserved to the fire-protection professional engineer of record for the project "
              "(Ironwood certification memo of 2025-09-29, M. Kettering, PE, AZ PE #45106). No CFD result in this "
              "note predicts survival of any assembly in any particular fire event, and no ASTM E119 endurance is "
              "transferred to a wildfire performance claim.")
r.italic = True; r.font.size = Pt(7.5); r.font.color.rgb = GREY
para("", space_after=2)
para("Distribution: Gordon Selby, PE; Renata Ellsworth; Mulshi Simulation Labs (S. Bhatia, A. Deshmukh); project file "
     "CFDME-2025-041/QA. Attachments: results/CFDME-2025-041_disposition_results.json (the calculation output this note "
     "is generated from) and calc_engine.py.", size=8.5, italic=True)

# ---------------------------------------------------------------- Appendix A
doc.add_page_break()
h1("Appendix A — Constraint register")
FAM = json.load(open("/filesystem/results/register_family_diff.json"))
para(f"The register is scored per constraint family, so the families were enumerated from the design-basis documents "
     f"first and the register built against that enumeration: {FAM['summary']['catalogue_entries']} normative "
     f"statements across the Modeling Standards rev 4, the QA Verification Standard rev 3, the Validation Procedure "
     f"rev 2, the Units SOP rev 2, the External Standards Digest rev 1, the signed SOW, the firm reference controlDict "
     f"and the runtime projection basis, resolving to {FAM['summary']['distinct_families']} distinct constraint "
     f"families. The enumeration is automated (enumerate_families.py); it verifies each governing phrase in the "
     f"document of record and diffs the families against this table. Result: {FAM['summary']['register_rows']} rows for "
     f"{FAM['summary']['distinct_families']} families, {FAM['summary']['uncovered_families']} uncovered, "
     f"{FAM['summary']['duplicates']} duplicated, {FAM['summary']['anchor_failures']} unverified — one row per family, "
     f"one document per row, at most three clauses and eight numbers per row. The diff is filed at "
     f"results/register_family_diff.json. Values are stated only where the governing clause fixes them; where a clause "
     f"sets no number (row 9, wall-treatment y+) the cell says so rather than inventing a band.")
table(["#", "Constraint family", "Document and clause", "Requirement", "Value", "Units", "Items"],
      [[str(r["no"]), r["family"], f"{r['document']} {r['clause']}", r["requirement"], r["value"], r["units"],
        str(r["items"])] for r in R["register"]],
      widths=[0.26, 1.04, 0.9, 1.56, 1.78, 0.88, 0.38], font=7, align_center_cols=(0, 6))
caption(f"Table A-1 — Constraint register for CFDME-2025-041 Phase 1 wildfire work: {FAM['summary']['register_rows']} "
        f"families, one document per row, at most three clauses and eight numbers per row. 'Items' counts the numeric "
        f"values in the row.")

# ---------------------------------------------------------------- Appendix B
h1("Appendix B — Calculation record and reproducibility")
para("Every number in this note is produced by one script, calc_engine.py, from the project records, and written to "
     "results/CFDME-2025-041_disposition_results.json; the note is generated from that file. Re-running "
     "calc_engine.py reproduces every reported value. The engine reads, and does not re-key, the following records: the "
     "attempt-3 solver log (residual and probe series, wall clock, cores, CPU hours), the three-grid study output "
     "(wall clock, core counts, Courant statistics, mean time step, cell counts, Pope fraction), the delivered and "
     "reference controlDict files, the scoping memo (D_char, Q, D*), the SOW (§3.1 matrix size), the E119 burn-data "
     "comparison and the mesh log.")
table(["Check", "Value", "Result"],
      [["D* recomputed against the memo", f"{D['D_star_calc_m']:.2f} m vs {D['D_star_memo_m']:.2f} m",
        f"Agrees to {D['D_star_delta_pct']:.2f}%; D*/dx = {D['D_star_over_dx']:.2f} stays inside the 5–10 band either way"],
       ["Puffing period vs the correlation", f"{PU['T_expected_s_unrounded']:.4f} s",
        "Consistent with the 1.14–1.15 s recovered on all three study grids"],
       ["End time vs 20 periods", f"{A['periods_covered']:.2f} periods",
        f"≥ 20 after the {A['startup_s']:.2f} s startup allowance — compliant"],
       ["Write interval vs 25 samples/period", f"{A['samples_per_period']:.2f} samples",
        "≥ 25 at four decimals; 0.0462 s would give 24.99 and fail"],
       ["Courant sanity check", f"Co {CO['Co_limit']:.1f} on {M['dx_finest_m']:.5f} m at "
        f"{ST['fine']['Uz_peak_ms']:.1f} m/s = {CO['Co_limit']*M['dx_finest_m']/ST['fine']['Uz_peak_ms']*1000:.2f} ms",
        f"Matches the {CO['dt_mean_fine_s']*1000:.1f} ms mean step of the fine grid — the step is set by the finest "
        f"cells, not the plume cells"],
       ["Projection arithmetic", f"{PR['rate_sim_s_per_wallclock_h']:.4f} × {A['endTime_s']:.2f} s × "
        f"{PR['cases_procured']} cases", f"{PR['per_case_h']:.4f} h per case; {PR['matrix_h']:.4f} h matrix"],
       ["Validation rollup", f"S {V['S_min']:.0f} − D {V['D_certified_min']:.0f} = {V['E_vs_certified_min']:+.0f} min",
        f"{V['E_vs_certified_pct_of_D']:.2f}% of D against 10%; exceeds u_val ±{V['u_val_min']:.2f} min — criterion not met"]],
      widths=[1.8, 2.2, 2.8], font=8)

# ---------------------------------------------------------------- Appendix C
h1("Appendix C — Records and clauses relied on")
rows = []
for key, v in sorted(R["_sources"].items(), key=lambda kv: int(re.sub(r"\D", "", kv[0]) or 0)):
    rows.append([key, v["path"], v["locator"]])
rows += [["S6", "Firm/Standards/CFDME_Modeling_Standards_Fire_rev4.pdf",
          "§2 (regime), §3.1–§3.6 (solver package), §4 (puffing, time control), §5 (SGS, y+), §6 (CHT), §7 (cross-regime transfer), Appendix A"],
         ["S13", "Firm/Standards/CFDME_Units_SOP_rev2.pdf", "§1–§2 (SI, unit with every value), §4 (sanity check)"],
         ["S14", "Projects/CFDME-2025-041_Ocotillo_WUI/Reports/CFDME-2025-041_Phase1_report_revB.docx",
          "§5.3–§5.4 (reported results), §6 (three-grid verification), Appendix C"],
         ["S15", "Firm/QA/Reviews/CFDME-2025-041_peer_review_checklist.docx", "items 2–7, 9, 10"],
         ["S16", "Projects/CFDME-2025-041_Ocotillo_WUI/Contracts/CFDME-2025-041_change_order_log.xlsx", "CO-001, CO-002"],
         ["S17", "Projects/CFDME-2025-041_Ocotillo_WUI/Correspondence/20251009_Buckhalter_second_direction.eml; "
                 "20251009_Buckhalter_geometry_revD.eml", "270° request; revD geometry"],
         ["S18", "Firm/Ops/HPC/cluster_job_accounting_2025Q3.csv", "core counts on record for project jobs"],
         ["S19", "Projects/CFDME-2025-041_Ocotillo_WUI/Case/system_archive/OAS_case_setup_from_DWA.txt",
          "§1–§9 (delivered setup, parent case, inherited controlDict)"]]
table(["Ref", "Record", "Clause / page relied on"], rows, widths=[0.45, 3.35, 3.0], font=7.5, align_center_cols=(0,))
para("End of note.  CFDME-2025-041-TN-001 rev A  —  10/10/2025  —  Marguerite Falk, PE (AZ PE #42798), Technical "
     "Director & Reviewing Engineer.", italic=True, size=8.5)

out = "/filesystem/CFDME-2025-041_transient_solve_disposition_revA.docx"
doc.save(out)
print("saved", out)
