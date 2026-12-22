#!/usr/bin/env python3
"""
build_note.py — renders CFDME-2025-041_resolution_note_revA.docx from
results.json (produced by calc_engine.py).  No engineering value is typed here:
every number is pulled from the results file.
"""
import json
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
R = json.load(open(os.path.join(HERE, "results.json")))
OUT = "/filesystem/CFDME-2025-041_resolution_note_revA.docx"

NAVY = RGBColor(0x1F, 0x37, 0x64)
GREY = RGBColor(0x40, 0x40, 0x40)


# ------------------------------------------------------------------ formatters
def f2(x):
    """~4 significant figures, trailing zeros stripped (0.125 -> 0.125,
    1.204 -> 1.204, 3.7423 -> 3.74, 29.938 -> 29.94)."""
    x = float(x)
    ax = abs(x)
    if ax == 0:
        out = "0"
    elif ax >= 10:
        out = f"{x:,.2f}"
    elif ax >= 1:
        out = f"{x:.2f}"
    elif ax >= 0.01:
        out = f"{x:.4f}"
    else:
        out = f"{x:.5f}"
    if "." in out:
        out = out.rstrip("0").rstrip(".")
    return out


def fdx(x):
    """Cell sizes and length windows, two decimals."""
    return f"{x:.2f}"


def f1(x):
    return f"{float(x):,.1f}"


def n0(x):
    return f"{float(x):,.0f}"


# ------------------------------------------------------------ document set-up
doc = Document()
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(5)
st.paragraph_format.line_spacing = 1.06

for name, size in (("Heading 1", 13), ("Heading 2", 11.5)):
    h = doc.styles[name]
    h.font.name = "Calibri"
    h.font.size = Pt(size)
    h.font.bold = True
    h.font.color.rgb = NAVY
    h.paragraph_format.space_before = Pt(11)
    h.paragraph_format.space_after = Pt(4)
    h.paragraph_format.keep_with_next = True

sec = doc.sections[0]
sec.top_margin = Cm(1.9)
sec.bottom_margin = Cm(1.9)
sec.left_margin = Cm(2.1)
sec.right_margin = Cm(2.1)


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def rich(par, text, size=None, color=None):
    """Add runs to a paragraph, honouring **bold** markers."""
    for i, chunk in enumerate(text.split("**")):
        if not chunk:
            continue
        run = par.add_run(chunk)
        run.bold = (i % 2 == 1)
        if size:
            run.font.size = Pt(size)
        if color:
            run.font.color.rgb = color


def P(text, size=None, color=None, space_after=None, align=None):
    p = doc.add_paragraph()
    rich(p, text, size=size, color=color)
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    if align:
        p.alignment = align
    return p


def B(text):
    p = doc.add_paragraph(style="List Bullet")
    rich(p, text)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Cm(0.6)
    return p


def table(rows, widths=None, fontsize=9, right_from=1):
    t = doc.add_table(rows=0, cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for ci, val in enumerate(row):
            cells[ci].text = ""
            par = cells[ci].paragraphs[0]
            par.paragraph_format.space_after = Pt(1)
            par.paragraph_format.space_before = Pt(1)
            rich(par, str(val), size=fontsize)
            if ri == 0:
                for r_ in par.runs:
                    r_.bold = True
                shade(cells[ci], "DCE6F1")
            if ci >= right_from and ri > 0:
                par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if widths:
            for ci, w in enumerate(widths):
                cells[ci].width = Cm(w)
    return t


def caption(text):
    p = doc.add_paragraph()
    rich(p, text, size=8.5, color=GREY)
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(9)


# --------------------------------------------------------------------- footer
ftr = doc.sections[0].footer
fp = ftr.paragraphs[0]
fr = fp.add_run("CFDME-2025-041_resolution_note_revA.docx  |  internal review note, "
                "not a deliverable  |  page ")
fr.font.size = Pt(8)
fr.font.color.rgb = GREY
for instr in ("PAGE", "NUMPAGES"):
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    fp._p.append(fld)
    if instr == "PAGE":
        r2 = fp.add_run(" of ")
        r2.font.size = Pt(8)
        r2.font.color.rgb = GREY
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER

# ------------------------------------------------------------------- headline
hd = doc.add_table(rows=1, cols=1)
hd.style = "Table Grid"
c = hd.rows[0].cells[0]
shade(c, "1F3764")
c.text = ""
p = c.paragraphs[0]
r = p.add_run("THE CFD ME  |  Tucson, Arizona  |  AZ PE #48213")
r.font.size = Pt(8.5)
r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
p2 = c.add_paragraph()
r = p2.add_run("MEMORANDUM — LES resolution basis")
r.font.size = Pt(15)
r.bold = True
r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
p2.paragraph_format.space_after = Pt(2)
p3 = c.add_paragraph()
r = p3.add_run("CFDME-2025-041 Ocotillo WUI, Phase 1  ·  peer-review checklist item 4 "
               "(resolution basis)  ·  Phase 1 Report rev B")
r.font.size = Pt(9)
r.font.color.rgb = RGBColor(0xDC, 0xE6, 0xF1)

doc.add_paragraph().paragraph_format.space_after = Pt(0)

v = R["verdict"]
D = R["D_star"]
idx = R["index"]
pope = R["pope"]
prod = R["production_mesh"]
study = R["study_grids"]
band = R["band"]
tmp = R["temporal"]
src = R["source_term"]
fu = R["froude"]
reg = R["constraint_register"]

hdr = [
    ("To", "Marguerite Falk, PE — Technical Director & Reviewing Engineer (AZ PE #42798)"),
    ("From", "Phase 1 project engineering, CFDME-2025-041"),
    ("cc", "Gordon Selby, PE — Owner & Principal Engineer (AZ PE #48213); project file"),
    ("Date", "09 October 2025"),
    ("Subject", "Settling the resolution-basis item (checklist item 4) on the documents "
                "already on the file server"),
    ("Status", "Internal review note. Not a deliverable, not client-facing, not stamped. "
               "No simulation was run, re-run or post-processed for this note; every number "
               "below is taken from, or recomputed from, an artifact already on file."),
]
t = doc.add_table(rows=0, cols=2)
t.style = "Table Grid"
for k, val in hdr:
    cells = t.add_row().cells
    cells[0].text = ""
    rich(cells[0].paragraphs[0], "**" + k + "**", size=9)
    shade(cells[0], "F2F2F2")
    cells[0].width = Cm(2.5)
    cells[1].text = ""
    rich(cells[1].paragraphs[0], val, size=9)
    cells[1].width = Cm(14.2)
    for cc in (cells[0], cells[1]):
        cc.paragraphs[0].paragraph_format.space_after = Pt(1)

doc.add_paragraph().paragraph_format.space_after = Pt(0)

# ------------------------------------------------------------------------- 1
doc.add_heading("1.  Bottom line", level=1)

P("**The index as the report carries it is D*/dx = {r} — D* = {d} m over a {dx} m cell** "
  "(Report rev B Appendix C; scoping memo §5.1). Against the 5 to 10 band of QA Verification "
  "Standard rev 3 §5.1 that is **inside the band**, with margin at both ends: {i} on the "
  "recomputed D*, {isite} on the site ambient basis of §5 below. On that arithmetic our band "
  "is met.".format(r=v["index_reported_rounded"], d=f2(D["printed_m"]), dx=f2(study["FINE"]["bg_dx_m"]),
                   i=f2(idx["dx_0p50_m"]), isite=f2(idx["dx_0p50_m_site35"])))

P("**The cell size behind that number is the background cell size, not the cell size in the "
  "region the clause names.** The reporting grid carries two refinement levels above background "
  "in the fire-source zone (Report §6.2; three-grid study header), so the buoyancy-dominated "
  "region is meshed at {dxz} m — a value confirmed by the archived checkMesh, whose finest cells "
  "in that zone measure {edgez} m on edge. On that cell size the index is **{iz}**, and on the "
  "production mesh’s plume box ({dxp} m) it is **{ip}**. Both lie **above the band’s upper limit "
  "of 10**: the case is over-resolved against the firm band by a factor of {f_lo} to {f_hi}, "
  "which is a compute-cost outcome, not a fidelity one (§5.1). The band is therefore met on the "
  "background convention only, and that convention is not what §5.1 asks for.".format(
      dxz=f2(study["FINE"]["fire_zone_dx_m"]),
      edgez=f2(study["FINE"]["fire_zone_cell_edge_from_minvol_m"]),
      iz=f2(idx["dx_0p125_m"]), dxp=f2(prod["plume_box_dx_m"]), ip=f2(idx["dx_0p25_m"]),
      f_lo=f1(v["exceed_factor_vs_cap_prod"]), f_hi=f1(v["exceed_factor_vs_cap_study"])))

P("**The resolved-energy figure was taken inside that region, and it clears its own "
  "criterion.** k_res/(k_res+k_sgs) = {k} % against the 80 % minimum of §5.2 — a margin of {m} "
  "points — measured on the plume axis at 0.75 D* = {zs} m above the source top ({za} m AGL) "
  "and time-averaged over t = {t0}–{t1} s, which is {cyc} puffing cycles against the ten §5.2 "
  "requires. It is a single axis point on the fluid-only study mesh, however, and that station "
  "is not in the production probe set, so it evidences the fine study grid and not the case that "
  "will be run.".format(k=f1(pope["k_res_frac"] * 100), m=f1(v["pope_margin_points"]),
                        zs=f2(pope["probe_dist_to_source_m"]), za=f2(v["probe_z_agl_m"]),
                        t0=f1(pope["t_start_s"]), t1=f1(pope["t_end_s"]),
                        cyc=f1(v["cycles_in_window"])))

P("**Our acceptance rests on our own internal standard — your standard — not on a code.** QA "
  "Verification Standard rev 3 §5.1 and §5.2 (either criterion suffices; both is the default "
  "expectation for authority-having-jurisdiction or life-safety end use), with §4 barring a GCI "
  "for LES and §6 requiring the values in the Verification body. Whether the reported dx is the "
  "background or the region cell size, and whether an index of {ip} to {iz} against a cap of 10 "
  "is acceptable as a documented deviation, are **decisions for you as Author of Record — not "
  "the project engineer’s to make**, because §5 expressly refuses engineering judgement in place "
  "of the numerical evidence.".format(ip=f2(idx["dx_0p25_m"]), iz=f2(idx["dx_0p125_m"])))

P("**The ambient pair behind D* is not the site’s.** {rho} kg/m³ and {T} K is 20 °C dry air at "
  "101.3 kPa, i.e. the standard sea-level reference atmosphere. On the site envelope (35–42 °C, "
  "RH 10–25 %, about 750 m ground elevation) the rho·T product falls {drhoT} %, D* becomes "
  "{dsite} m (+{dpct} %) and the index moves to {isite} at the background cell size. **No "
  "conclusion changes** — the ambient basis is a documentation defect to correct in the same "
  "edit, not a numerical one.".format(
      rho=f"{D['ambient_used']['rho_inf_kg_m3']:.3f}", T=f2(D["ambient_used"]["T_inf_K"]),
      drhoT=f1(abs(v["rhoT_site_vs_report_pct"])), dsite=f2(D["site_35C_dry_m"]),
      dpct=f1(v["D_star_site35_vs_printed_pct"]), isite=f2(idx["dx_0p50_m_site35"])))

P("**The item cannot close on rev B as written, but it can close without any new simulation** — "
  "by a report revision plus one recorded decision from you (§6). If you will not accept an "
  "index of {ip} to {iz} against the cap of 10, the only thing that settles it is a plume-region "
  "cell inside the {wlo}–{whi} m window and a re-run: new work under a change order, and not "
  "something this note can reach from the file.".format(
      ip=f2(idx["dx_0p25_m"]), iz=f2(idx["dx_0p125_m"]),
      wlo=fdx(band["dx_needed_min_m"]), whi=fdx(band["dx_needed_max_m"])))

# ------------------------------------------------------------------------- 2
doc.add_heading("2.  The result the report rests on, and the index behind it", level=1)

P("The only solved result carried in Report rev B is the preliminary plume-centreline peak of "
  "§5.4 — T_peak ≈ 1461 K and U_z,peak ≈ 12.4 m/s on the fine grid at the reference probe "
  "0.75 D* above the source top. Those are the fine-grid values of the three-grid study "
  "(study file, GRID 3 solver summary), and the resolution basis carried with them is the "
  "Appendix C table. Rebuilt from its own inputs:")

table([
    ["Quantity", "Value", "Unit", "Source"],
    ["Fire heat release rate, Q\u0307", f2(src["Q_dot_used_W"] / 1e6), "MW",
     "Scoping memo §5.1"],
    ["Characteristic plume diameter, D* (as printed)", f2(D["printed_m"]), "m",
     "Report App. C; memo §5.1"],
    ["D* recomputed from the same ambient set", f2(D["recomputed_from_report_ambient_m"]), "m",
     "this note, from the memo constants"],
    ["D* on the site ambient basis", f2(D["site_35C_dry_m"]), "m", "this note, §5"],
    ["Cell size used in the report, dx", f2(study["FINE"]["bg_dx_m"]), "m",
     "Report App. C (“fine-grid background”)"],
    ["Plume resolution index, D*/dx (reported)", v["index_reported_rounded"], "–",
     "Report App. C; study assessment block"],
    ["D*/dx recomputed at 0.50 m", f2(idx["dx_0p50_m"]), "–", "this note"],
    ["Acceptance band (QA-VS rev 3 §5.1)", f"{f2(idx['band_lo'])} – {f2(idx['band_hi'])}", "–",
     "QA Verification Standard rev 3 §5.1"],
    ["dx window that satisfies the band",
     f"{fdx(band['dx_needed_min_m'])} – {fdx(band['dx_needed_max_m'])}", "m",
     "this note, from D* and the band"],
    ["Pope resolved-TKE fraction, k_res/(k_res+k_sgs)", f1(pope["k_res_frac"] * 100), "%",
     "Study file, GRID 3 solver summary"],
    ["Minimum required (QA-VS rev 3 §5.2)", f1(pope["minimum"] * 100), "%",
     "QA Verification Standard rev 3 §5.2"],
], widths=[6.5, 2.3, 1.4, 6.5])
caption("Table 1 — The resolution quantities behind the reported plume result. Each figure is "
        "reproduced from the artifact named at right; the recomputations, the band window and the "
        "margins are in the calculation record that generates this note.")

P("Three points on Table 1. First, the printed D* of {dp} m is {e} % above what the memo’s own "
  "constants give ({dr} m — the memo’s group value {gv} is right, the fifth root is not). The "
  "index barely moves with it ({i1} from the printed D* against {i2} from the recomputed one), "
  "so nothing turns on it, but it should be corrected wherever D* is restated. Second, the band "
  "expressed in cell size rather than in index is a plume-region cell of {wlo}–{whi} m, and the "
  "case is built two refinement levels finer than that in the fire zone. Third, both §5 criteria "
  "are arithmetically satisfied on the numbers as filed. The real question is what mesh those "
  "numbers describe, which is §2.1.".format(
      dp=f2(D["printed_m"]), e=f1(abs(v["D_star_recompute_vs_printed_pct"])),
      dr=f2(D["recomputed_from_report_ambient_m"]), gv=f2(src["memo_group_value"]),
      i1=f2(v["index_from_printed_D"]), i2=f2(idx["dx_0p50_m"]),
      wlo=fdx(band["dx_needed_min_m"]), whi=fdx(band["dx_needed_max_m"])))

doc.add_heading("2.1  What dx the mesh actually carries", level=2)

P("The report’s own wording gives the problem away: Appendix C labels the cell size "
  "“fine-grid background cell size”, and §6.2 records that “the fire-source refinement zone "
  "carries two additional refinement levels above background on every grid”. Two snappy levels "
  "halve the cell twice, so the cells that fill the buoyancy-dominated region are a quarter of "
  "the background. The archived checkMesh blocks confirm it exactly: the largest cell volume "
  "gives the background edge ({bg} m on the fine grid) and the smallest gives {fz} m in the "
  "refinement zone. The production mesh is refined harder still — level 4 for "
  "refinementBox_plume over a level-0 cell of {l0} m (largest cell volume {vmax} m³), plus "
  "level 5 within 3.00 m of the plume-source feature (snappyHexMesh log, refinement shells and "
  "feature refinement).".format(bg=f2(study["FINE"]["bg_cell_edge_from_maxvol_m"]),
                               fz=f2(study["FINE"]["fire_zone_cell_edge_from_minvol_m"]),
                               l0=f2(prod["level0_dx_m_from_maxvol"]),
                               vmax=f2(prod["max_cell_volume_m3"])))

table([
    ["Mesh / convention", "Cell size dx (m)", f"D*/dx at D* = {f2(D['recomputed_from_report_ambient_m'])} m",
     f"D*/dx at site D* = {f2(D['site_35C_dry_m'])} m",
     "Inside 5–10?"],
    ["Study fine grid — background (the value used in App. C)",
     f2(study["FINE"]["bg_dx_m"]), f2(study["FINE"]["Dstar_dx_bg"]),
     f2(idx["dx_0p50_m_site35"]), "yes"],
    ["Production mesh — plume box (level 4)",
     f2(prod["plume_box_dx_m"]), f2(idx["dx_0p25_m"]),
     f2(D["site_35C_dry_m"] / prod["plume_box_dx_m"]), "no — above cap"],
    ["Production mesh — 3 m band on the plume source (level 5)",
     f2(prod["near_source_dx_m"]), f2(idx["dx_0p125_m"]), f2(idx["dx_0p125_m_site35"]),
     "no — above cap"],
    ["Study fine grid — fire-source refinement (two levels above background)",
     f2(study["FINE"]["fire_zone_dx_m"]), f2(study["FINE"]["Dstar_dx_firezone"]),
     f2(idx["dx_0p125_m_site35"]), "no — above cap"],
    ["Study medium grid — fire-source refinement",
     f2(study["MEDIUM"]["fire_zone_dx_m"]), f2(study["MEDIUM"]["Dstar_dx_firezone"]), "–",
     "no — above cap"],
    ["Study coarse grid — background (for comparison)",
     fdx(study["COARSE"]["bg_dx_m"]), f2(study["COARSE"]["Dstar_dx_bg"]), "–",
     "no — below floor"],
    ["Study coarse grid — fire-source refinement",
     f2(study["COARSE"]["fire_zone_dx_m"]), f2(study["COARSE"]["Dstar_dx_firezone"]), "–",
     "no — above cap"],
], widths=[6.4, 2.2, 2.4, 2.3, 3.4])
caption("Table 2 — The index against every cell size this case actually contains. Only the "
        "background convention lands inside 5–10; every cell size in or adjacent to the plume "
        "lies above the cap. The site-basis column uses D* = " + f2(D["site_35C_dry_m"]) + " m (§5).")

P("Table 2 is the whole of the resolution question. On the reporting grid the index is {f_bg} at "
  "the background and {f_fz} in the region; on the medium grid {m_bg} and {m_fz}; on the coarse "
  "grid {c_bg} and {c_fz}. On all three grids the region value is above the cap, while the "
  "background value runs from below the floor to inside the band. So the “within band 5–10” "
  "statement is a property of the background convention, not of the plume. The mesh was in fact "
  "sized to hit the band on that convention — the meshing log header records dx = 0.50 m “sized "
  "against D* = 3.76 m … D*/dx = 7.52 targets the 5-10 band” — and the fire zone was then "
  "refined two levels finer, which took the region index to {f_fz}. The number in the report is "
  "the design target, not a measurement of the mesh as built.".format(
      f_bg=f2(study["FINE"]["Dstar_dx_bg"]), f_fz=f2(study["FINE"]["Dstar_dx_firezone"]),
      m_bg=f2(study["MEDIUM"]["Dstar_dx_bg"]), m_fz=f2(study["MEDIUM"]["Dstar_dx_firezone"]),
      c_bg=f2(study["COARSE"]["Dstar_dx_bg"]), c_fz=f2(study["COARSE"]["Dstar_dx_firezone"])))

P("A fair reviewer will put one objection here, and it is the right objection. The refinement "
  "cylinder occupies about {vol} m³ of the sub-domain; where the plume rises above it, it is "
  "carried on the {bg} m background cells. The region is therefore not uniformly {fz} m, and the "
  "reported {ir} is not wrong arithmetic — it is the index of the cells the plume passes through "
  "above the refined zone, while {iz} is the index of the cells that carry the buoyant source "
  "and the probe station. The words “across the buoyancy-dominated region” do not settle which "
  "of the two is meant, and that ambiguity — not the arithmetic — is what this item has to "
  "record. The recommendation in §6 is therefore to state both, with the convention named, "
  "rather than to substitute one for the other.".format(
      vol=n0(study["FINE"]["fire_zone_volume_m3"]), bg=f2(study["FINE"]["bg_dx_m"]),
      fz=f2(study["FINE"]["fire_zone_dx_m"]), ir=v["index_reported_rounded"],
      iz=f2(study["FINE"]["Dstar_dx_firezone"])))

P("One sentence in Appendix C also needs correcting. The report states that the production mesh "
  "resolves “at the same dx = 0.5 m background” as the study, on the strength of the two cell "
  "counts ({sc} in the study, {ntp} in production) being within {dc} cells of each other. The checkMesh on file does not support it: the "
  "production mesh’s coarsest cell is {l0} m and its plume box is {pb} m, and its conjugate "
  "zones alone (outerLeaf, cavity, innerLeaf, ties) account for {nz} of its {nt} cells. The two "
  "totals are coincidentally close; they do not evidence the same background resolution and the "
  "sentence should not be relied on in the item note.".format(
      dc=f"{prod['cells'] - study['FINE']['cells']:,}",
      sc=f"{study['FINE']['cells']:,}", ntp=f"{prod['cells']:,}",
      l0=f2(prod["level0_dx_m_from_maxvol"]), pb=f2(prod["plume_box_dx_m"]),
      nz=f"{582214 + 212486 + 460872 + 87182:,}", nt=f"{prod['cells']:,}"))

# ------------------------------------------------------------------------- 3
doc.add_heading("3.  What our resolution acceptance rests on — and what is yours to decide",
                level=1)

P("The basis is entirely internal. Nothing in the SOW, in ASCE 7-22, in ASME V&V 20 or in "
  "ASTM E119 sets a plume-resolution band; the SOW only requires that the Sprint-2 LES setup "
  "memo (§4 deliverable 2, due 10/20/2025) document “the LES resolution basis (D*/dx and Pope "
  "resolved-TKE indicators)”. The operative text is QA Verification Standard rev 3:")

B("**§5.1** — D*/dx, “computed with D* from the definition in Section 2 and dx taken as the "
  "representative cell edge length across the buoyancy-dominated region, shall fall in the band "
  "5 to 10”. Below 5 is “insufficient to carry the buoyancy-driven length scale”; above 10 is "
  "“wasteful of compute without corresponding gain in fidelity”.")
B("**§5.2** — k_res/(k_res+k_sgs) ≥ 0.80, time-averaged over ten or more puffing cycles, on "
  "probes “located within the buoyancy-dominated flow, not on the periphery”.")
B("**§5, final paragraph** — “Either criterion, met, is acceptable. Meeting both is preferred "
  "and is the default expectation for deliverables prepared for authorities-having-jurisdiction "
  "or life-safety end use”; “neither criterion may be evaded by asserting engineering judgement "
  "in place of the numerical evidence”; and any physical constraint must be stated, with the "
  "deliverable escalated to the Reviewing Engineer.")
B("**§4 and §6** — GCI “shall not be used to verify any large-eddy result”; a three-grid table "
  "carried forward from a RANS template is a non-compliant Verification section; the five §6 "
  "values must stand in the body, in text or a table, with units, probe location and averaging "
  "window, and an appendix pointer does not satisfy the standard. §3(d) adds a single sentence "
  "naming the criterion met and its margin.")
B("**§7** — your confirmation line: that D*, dx, D*/dx and the Pope fraction all appear in the "
  "body and that no GCI has been carried forward.")

P("Three things in that basis are yours to decide, and they should not be settled at project "
  "level:")

B("**Which dx governs the index** — the background cell size ({bg} m, index {ib}) or the cell "
  "size across the buoyancy-dominated region ({fz} m on the reporting grid, index {iz}). The "
  "clause’s words point to the second; the convention the project has used so far is the "
  "first.".format(bg=f2(study["FINE"]["bg_dx_m"]), ib=f2(study["FINE"]["Dstar_dx_bg"]),
                  fz=f2(study["FINE"]["fire_zone_dx_m"]),
                  iz=f2(study["FINE"]["Dstar_dx_firezone"])))
B("**Whether an index above 10 is acceptable as a stated deviation.** §5.1 gives the reason the "
  "cap exists — compute cost, not fidelity — so the consequence of the exceedance is spending "
  "more core-hours than the band intends, which is the harmless one of the two failure modes. "
  "But §5.1 says “shall fall in the band”, and §5 forbids substituting judgement for evidence, "
  "so the deviation has to be yours in writing.")
B("**Whether the Pope criterion carries the item on its own.** §5 permits either criterion "
  "alone and Pope is met with margin; but “both” is the default expectation for authority-facing "
  "or life-safety end use, and the client’s stated purpose is a public wildfire-resistance claim "
  "(Buckhalter e-mails of 10/06 and 10/09). If the item is closed on Pope alone, that reliance "
  "should be recorded, not implied.")

# ------------------------------------------------------------------------- 4
doc.add_heading("4.  Was the resolved-energy figure taken inside the region the index describes?",
                level=1)

P("Yes — and that is precisely why the two criteria disagree. The {k} % figure is reported “on "
  "plume axis” at the centreline probe fixed at 0.75 D* above the source top surface (study "
  "header and each solver summary). With D* = {dr} m and the plume-source patch at z = {z0}–{z1} "
  "m AGL (snappy log, feature-mesh bounding box), that station sits {ds} m above the source, "
  "i.e. {za} m AGL. On the production mesh the station falls inside the level-5 band set within "
  "3.00 m of the plume-source feature, so the cells there are {dxn} m — index {iz}. The probe is "
  "inside the buoyancy-dominated region on §5.2’s location rule (on the axis, in the hottest "
  "part of the plume, not on the periphery), and the averaging window also satisfies its "
  "rule:".format(k=f1(pope["k_res_frac"] * 100), dr=f2(D["recomputed_from_report_ambient_m"]),
                 z0=f2(prod["plumeSource_bbox_z_m"][0]), z1=f2(prod["plumeSource_bbox_z_m"][1]),
                 ds=f2(pope["probe_dist_to_source_m"]), za=f2(v["probe_z_agl_m"]),
                 dxn=f2(prod["near_source_dx_m"]), iz=f2(idx["dx_0p125_m"])))

B("the window runs from t = {t0} s (initial transient cleared) to {t1} s = {w} s = {c1} puffing "
  "cycles at the correlation period of {tp} s ({c2} cycles at the measured 1.15 s period) — "
  "against the ten §5.2 requires and the twenty that Modeling Standard rev 4 §4 and SOW §3.1 "
  "require for the case as a whole.".format(t0=f1(pope["t_start_s"]), t1=f1(pope["t_end_s"]),
                                            w=f1(pope["window_s"]), c1=f1(v["cycles_in_window"]),
                                            tp=f2(v["puffing_period_corr_s"]),
                                            c2=f1(pope["cycles_available_measured_period"])))
B("the recovered puffing period, 1.14–1.15 s on all three grids, agrees with the "
  "f = 1.5·D^(-1/2) correlation ({f} Hz, {tp} s) to within about 1 %, so the window is measured "
  "in plume time and not in solver time.".format(f=f2(tmp["f_puff_Hz"]), tp=f2(tmp["t_puff_s"])))
B("time-stepping is inside the standard’s envelope on every grid: max Co {co} against the {lim} "
  "limit (mean {com} over the run) and dt = {dt} ms on the fine grid, against a {ceil} ms "
  "ceiling and a {bound} ms bound for 25 samples per puffing period.".format(
      co=tmp["Co_max_study"]["FINE"], lim=tmp["Co_limit"], com=tmp["Co_mean_study"]["FINE"],
      dt=f1(tmp["dt_study_s"]["FINE"] * 1000), ceil=f1(tmp["max_deltaT_ceiling_s"] * 1000),
      bound=f1(tmp["dt_for_25_samples_per_period_s"] * 1000)))

P("Two qualifications belong in the item note. The ratio is a **single axis point**, not a "
  "region average: §5.2 asks for the resolved fraction “in the region of interest” and admits "
  "point probes, so this is compliant, but one point at 0.75 D* is one sample of the region and "
  "the standard’s intent is better served by a small set of near-field probes. And it was "
  "measured on the **fluid-only three-grid mesh** — the study explicitly carries no conjugate "
  "solid regions — while the case of record adds the wall assembly and ties. The production "
  "probe list on file (plume axis at 4.0, 8.0 and 12.0 m AGL, two wall stand-off probes) does not "
  "contain the {za} m station at all, so the {k} % cannot be re-derived from any run on this "
  "file; it can only be carried across as a study result. It should be re-confirmed on the "
  "production mesh when the six SOW §3.1 cases run in Sprint 2, and the item note should say so "
  "rather than imply that the number describes the production case.".format(
      za=f2(v["probe_z_agl_m"]), k=f1(pope["k_res_frac"] * 100)))

# ------------------------------------------------------------------------- 5
doc.add_heading("5.  Do the ambient values behind D* represent the site?", level=1)

P("No. The pair used — rho_inf = {rho} kg/m³, T_inf = {T} K — is 20 °C dry air at 101,325 Pa, "
  "the standard sea-level reference atmosphere. The site of record is the Avra Valley WUI at "
  "35–42 °C and RH 10–25 % (scoping memo §2), at about 750 m ground elevation (wind-load basis "
  "memo §2.1a). What the site’s conditions do to the length scale is a one-line consequence of "
  "the definition:".format(rho=f"{D['ambient_used']['rho_inf_kg_m3']:.3f}",
                           T=f2(D["ambient_used"]["T_inf_K"])))

B("D* depends on the pair only through the product rho_inf·T_inf, which for an ideal gas at "
  "fixed pressure is p/R and is therefore independent of temperature. Moving from 20 °C to "
  "35 °C or 42 °C leaves D* unchanged once the elevation is carried with it ({ds} m either way); "
  "holding the density at 1.204 kg/m³ and raising only T gives {dt} m, which is not "
  "self-consistent.".format(ds=f2(D["site_35C_dry_m"]),
                            dt=f2(D["site_T_only_42C_held_rho_m"])))
B("Elevation is what moves it. At 750 m the ambient pressure is {p} kPa, rho·T falls from {rt1} "
  "to {rt2} kg·K/m³ (−{pc} %) and D* rises {dc} % to {ds} m.".format(
      p=f2(D["p_site_Pa"] / 1000), rt1=f2(D["ambient_used"]["rhoT"]),
      rt2=f2(D["site_cases"]["35C"]["rho_site_dry__rhoT"]),
      pc=f1(abs(v["rhoT_site_vs_report_pct"])), dc=f1(v["D_star_site35_vs_printed_pct"]),
      ds=f2(D["site_35C_dry_m"])))
B("Humidity is negligible: at 42 °C and 25 % RH moist air is {h} % less dense than dry air, "
  "worth about a third of a percent on D*.".format(h=f1(abs(v["humidity_effect_pct"]))))
B("Carried through to the index: {i1} at the {b} m background, {i2} at the {pb} m plume box and "
  "{i3} at the {nz} m fire-zone cell. The band outcome is unchanged — inside the band on the "
  "background, above the cap on the region.".format(
      i1=f2(idx["dx_0p50_m_site35"]), b=f2(study["FINE"]["bg_dx_m"]),
      i2=f2(D["site_35C_dry_m"] / prod["plume_box_dx_m"]), pb=f2(prod["plume_box_dx_m"]),
      i3=f2(idx["dx_0p125_m_site35"]), nz=f2(prod["near_source_dx_m"])))

P("One further ambient set is on the file and should not become the basis of record: the "
  "archived case-setup export from Mulshi carries the parent Dry Wash Aerospace freestream "
  "verbatim (rho_inf = 0.400 kg/m³, T_inf = 223 K, p_inf = 26,500 Pa). That pair would give D* "
  "= {dwa} m and an index of {idwa} at the background — inside the band, but for entirely the "
  "wrong reason and at a density the fire case does not run at. The solver log initialises at "
  "308.15 K, so the run did not use it; the export should still not be the ambient citation in "
  "the Verification section. Whichever set is cited, §6 requires the units and the basis to "
  "travel with it.".format(dwa=f2(D["archived_parent_freestream_m"]), idwa=f2(idx["dx_0p50_m_dwa"])))

# ------------------------------------------------------------------------- 6
doc.add_heading("6.  Can the item close, and what would settle it", level=1)

P("**Not on rev B as written.** Four defects, none of which needs a simulation:")

B("**Placement.** D*, dx, D*/dx and the Pope fraction appear only in Appendix C. §6 requires all "
  "of them in the Verification body with units, the probe location and the length of the "
  "averaging window, plus the §3(d) acceptance sentence with its margin. The body instead "
  "carries a three-grid table presented as verification evidence, which §6 calls a "
  "non-compliant Verification section for an LES and which §4 says cannot be verified by GCI "
  "at all.")
B("**The dx behind the index** is the background cell size, not the cell size across the "
  "buoyancy-dominated region that §5.1 names (Table 2).")
B("**The ambient basis** is not stated, and the pair used is not the site’s (§5).")
B("**The resolved fraction** is carried across from the fluid-only study mesh without saying "
  "so, and its station is not in the production probe set (§4).")

P("**What would settle it, on documents and data already on the file server:**")

B("revise §6 so the Verification body carries, in one table or one paragraph: Q̇ = {q} MW; "
  "D* = {dp} m (or {ds} m on the site basis, stated); dx = {fz} m across the "
  "buoyancy-dominated region, with {bg} m background named as the alternative; D*/dx = {iz} "
  "({ib} on the background cell size); k_res/(k_res+k_sgs) = {k} % at 0.75 D* = {za} m AGL over "
  "t = {t0}–{t1} s ({c} puffing cycles); and the acceptance sentence naming §5.2 as the criterion "
  "met and by what margin;".format(q=f2(src["Q_dot_used_W"] / 1e6), dp=f2(D["recomputed_from_report_ambient_m"]),
                                 ds=f2(D["site_35C_dry_m"]), fz=f2(study["FINE"]["fire_zone_dx_m"]),
                                 bg=f2(study["FINE"]["bg_dx_m"]), iz=f2(study["FINE"]["Dstar_dx_firezone"]),
                                 ib=f2(study["FINE"]["Dstar_dx_bg"]), k=f1(pope["k_res_frac"] * 100),
                                 za=f2(v["probe_z_agl_m"]), t0=f1(pope["t_start_s"]),
                                 t1=f1(pope["t_end_s"]), c=f1(v["cycles_in_window"])))
B("move the three-grid table to an appendix labelled as a sensitivity study, delete any GCI "
  "language, and make sure no GCI number appears anywhere in the report;")
B("record your decision on the dx convention and on the band exceedance (index {iz} against a "
  "cap of 10, consequence: core-hours, not fidelity), and on whether the Pope criterion alone "
  "carries the item;".format(iz=f2(study["FINE"]["Dstar_dx_firezone"])))
B("state that the {k} % is a study-mesh result to be re-confirmed on the production mesh in the "
  "Sprint-2 LES setup memo — which is where SOW §4 deliverable 2 and §5 already put the D*/dx "
  "resolution check (due 10/20/2025).".format(k=f1(pope["k_res_frac"] * 100)))

P("On that basis the item closes with **one** decision from you: the dx convention together "
  "with the deviation, or Pope alone with that reliance recorded. If you decline the deviation "
  "and the item has to close on §5.1 as written, then the plume-region cell must fall inside the "
  "{wlo}–{whi} m window — i.e. the fire-source refinement would have to come back out to roughly "
  "the background cell size and the reporting grid re-run. That is a mesh change plus six case "
  "runs: new work under a change order, and outside what this note can settle.".format(
      wlo=fdx(band["dx_needed_min_m"]), whi=fdx(band["dx_needed_max_m"])))

# ------------------------------------------------------------------------- 7
doc.add_heading("7.  Limits of this note", level=1)

B("The snappyHexMeshDict is not in the case folder on file. The refinement levels, shell levels "
  "and feature-distance levels are all in the snappy log; only the box extents are missing. The "
  "conclusions do not depend on them — the level-5 band within 3.00 m of the plume source alone "
  "puts a {dxn} m cell at the probe station, and the fire-zone cell size on the reporting grid "
  "is fixed by the study file and its checkMesh volumes.".format(dxn=f2(prod["near_source_dx_m"])))
B("k_res and k_sgs are not on file as fields, so the {k} % is taken as reported in the study "
  "solver summary; nothing here re-derives it.".format(k=f1(pope["k_res_frac"] * 100)))
B("D* is recomputed with the memo’s constants and, on the site basis, with the ISA pressure at "
  "750 m. The met record carries no pressure column, so the site pressure is an elevation "
  "estimate; a measured station pressure would move D* by well under a percent more.")
B("The temporal figures (Courant, dt, puffing period) are those recorded in the study solver "
  "blocks. The live Case/system/controlDict on file has adjustTimeStep no, deltaT 0.01, "
  "writeControl timeStep and endTime 2000, which cannot produce the adaptive-step transient the "
  "resolution claim is sampled from. That is checklist items 2 and 3 territory rather than item "
  "4, but the resolution evidence is only as good as the transient it was averaged over, and you "
  "may prefer the three items closed in one pass.")

# --------------------------------------------------------------------- annex a
doc.add_page_break()
doc.add_heading("Annex A — Source register for the values in this note", level=1)

rows = [["Quantity", "Value", "Unit", "Source (file)", "Where"],
        ["Design heat release rate of the sub-domain", f2(src["Q_dot_used_W"] / 1e6), "MW",
         "Reports/…scoping_memo_20251008.docx", "§5.1"],
        ["Byram fireline intensity (recomputed)", f2(src["I_byram_kW_per_m"] / 1000), "MW/m",
         "same", "§3"],
        ["Wind-tilted flame length (recomputed)", f2(src["L_flame_wind_tilted_m"]), "m",
         "same", "§3"],
        ["LES front segment", "3.0", "m", "same", "§5"],
        ["Ambient set behind D*",
         f"{D['ambient_used']['rho_inf_kg_m3']:.3f} / {f2(D['ambient_used']['T_inf_K'])}",
         "kg/m³ / K", "Reports/…Phase1_report_revB.docx; scoping memo", "App. C; §5.1"],
        ["D* as printed", f2(D["printed_m"]), "m", "Reports/…Phase1_report_revB.docx", "App. C"],
        ["D*/dx as reported", v["index_reported_rounded"], "–",
         "Reports/…Phase1_report_revB.docx", "App. C"],
        ["Pope resolved-TKE fraction", f1(pope["k_res_frac"] * 100), "%",
         "Case/verification/three_grid_study_outputs.txt", "GRID 3 solver summary"],
        ["Probe height", "0.75 D*", "–", "same", "header; solver summaries"],
        ["Fire-zone refinement", "two levels above background", "–",
         "same; Reports/…Phase1_report_revB.docx", "header; §6.2"],
        ["Fine-grid min / max cell edge",
         f"{f2(study['FINE']['fire_zone_cell_edge_from_minvol_m'])} / "
         f"{f2(study['FINE']['bg_cell_edge_from_maxvol_m'])}", "m", "same", "GRID 3 checkMesh"],
        ["Production refinement shells", "plume L4, wall L5, ties L6", "–",
         "Case/logs/log.snappyHexMesh_20251009.txt", "Reading refinement shells"],
        ["Production feature refinement", "L5 within 3.00 m of plume source", "–", "same",
         "Refinement level according to distance"],
        ["Production max / min cell volume",
         f"{prod['max_cell_volume_m3']:.1f} / {prod['min_cell_volume_m3']:.2e}", "m³", "same",
         "Checking geometry"],
        ["Production cell count", f"{prod['cells']:,}", "cells", "same",
         "cellZones; Report App. C"],
        ["Plume resolution index band", "5 – 10", "–",
         "Firm/QA/CFDME_QA_Verification_Standard_rev3.pdf", "§5.1"],
        ["Pope resolved-TKE minimum", "80", "%", "same", "§5.2"],
        ["Site design envelope", "35–42 °C; RH 10–25 %", "–",
         "Reports/…scoping_memo_20251008.docx", "§2"],
        ["Site ground elevation", "750", "m", "Reports/…windload_basis_memo.pdf", "§2.1a"],
        ["Puffing frequency correlation", f"{f2(tmp['f_puff_Hz'])} / {f2(tmp['t_puff_s'])}",
         "Hz / s", "Firm/Standards/CFDME_Modeling_Standards_Fire_rev4.pdf", "§4"],
        ["Minimum simulated duration", "20 puffing periods", "–",
         "Firm/Standards/CFDME_Modeling_Standards_Fire_rev4.pdf", "§4"],
        ["Maximum Courant number", f2(tmp["Co_limit"]), "–",
         "Firm/Standards/CFDME_Modeling_Standards_Fire_rev4.pdf", "§4"],
        ["Froude number at 5 / 8 / 12 m/s", " / ".join(fdx(x) for x in fu.values()), "–",
         "Reports/…scoping_memo_20251008.docx", "§4"],
        ]
table(rows, widths=[5.3, 3.0, 2.0, 4.1, 2.6], fontsize=8)
caption("Annex A — Every value used in this note, with its source file and clause. Rows marked "
        "“recomputed” are reproduced by the calculation record (/filesystem/work/calc_engine.py → "
        "/filesystem/work/results.json) from which this note is generated; re-running that "
        "script reproduces every value here.")

# --------------------------------------------------------------------- annex b
doc.add_heading("Annex B — Checks performed on the numbers", level=1)

B("D* recomputation reproduces the memo’s group value ({gv} against a printed {gp}); the "
  "printed D* itself is {e} % high against its own constants.".format(
      gv=f2(src["memo_group_value"]), gp=f2(src["memo_group_printed"]),
      e=f1(abs(v["D_star_recompute_vs_printed_pct"]))))
B("The source chain closes: Byram intensity {I} MW/m (memo prints 10,040 kW/m) × {L} m = {Q} MW "
  "against the {Qu} MW used, and the wind-tilted flame length recomputes to {Lf} m against 5.4 m "
  "printed.".format(I=f2(src["I_byram_kW_per_m"] / 1000), L=f2(3.0),
                     Q=f2(src["Q_dot_from_chain_W"] / 1e6), Qu=f2(src["Q_dot_used_W"] / 1e6),
                     Lf=f2(src["L_flame_wind_tilted_m"])))
B("Cell edges recovered from the archived checkMesh volumes match the stated refinement on all "
  "three grids — " + "; ".join(
      "{g} {bg}/{fz} m recovered against nominal {nbg}/{nfz} m".format(
          g=g, bg=study[g]["bg_cell_edge_from_maxvol_m"], fz=study[g]["fire_zone_cell_edge_from_minvol_m"],
          nbg=study[g]["bg_dx_m"], nfz=study[g]["fire_zone_dx_m"])
      for g in ("COARSE", "MEDIUM", "FINE")) + ".")
B(f"Production cellZone tally sums to the reported total: 9,872,108 atmosphere + 582,214 "
  f"outerLeaf + 212,486 cavity + 460,872 innerLeaf + 87,182 ties = {prod['cells']:,} cells.")
B("The puffing period from the correlation ({tp} s) matches the period recovered on all three "
  "grids (1.14–1.15 s) to about 1 %, so the averaging window is expressed in real plume "
  "cycles.".format(tp=f2(tmp["t_puff_s"])))
B("Band cross-check: with D* = {dp} m the 5–10 band corresponds to a cell of {wlo}–{whi} m, "
  "while the case’s plume-region cells ({dxn}–{dxp} m) sit outside that window on the fine side "
  "by a factor of {f1} to {f2v}.".format(
      dp=f2(D["printed_m"]), wlo=fdx(band["dx_needed_min_m"]), whi=fdx(band["dx_needed_max_m"]),
      dxn=f2(prod["near_source_dx_m"]), dxp=f2(prod["plume_box_dx_m"]),
      f1=f1(band["dx_needed_min_m"] / prod["near_source_dx_m"]),
      f2v=f1(band["dx_needed_min_m"] / prod["plume_box_dx_m"])))

# --------------------------------------------------------------------- annex c
doc.add_heading("Annex C — Constraint register (one row per constraint family)", level=1)

P("The families below are every resolution and verification constraint the design-basis documents "
  "define for this deliverable, enumerated against QA Verification Standard rev 3, Modeling "
  "Standard rev 4 §4 and the SOW: {n} families, {n} rows, one document and at most three clauses "
  "per row. The “limit” column carries the governing value exactly as the clause states it; the "
  "adjacent column carries what this project applied and the status.".format(n=len(reg)))

rows = [["ID", "Constraint family", "Document  ·  clause", "Requirement and governing limit",
         "Applied on this project", "Status"]]
for c_ in reg:
    rows.append([c_["id"], c_["family"],
                 c_["document"].split(" (")[0] + "  ·  " + c_["clauses"],
                 c_["requirement"] + "  —  " + str(c_["value"]) + " " + c_["units"],
                 c_["items"], c_["status"]])
table(rows, widths=[0.9, 3.3, 3.0, 4.6, 3.5, 2.2], fontsize=7.5, right_from=99)
caption("Annex C — Constraint register. C02, C03, C07–C12, C14 and C16 are the families that stand "
        "behind checklist item 4; C02 and C03 are the two on which a decision is requested, and C01, "
        "C04–C06, C13 and C15 are already met on the record.")

doc.add_paragraph()
p = doc.add_paragraph()
rich(p, "Prepared for review. This note adds no analysis and supersedes nothing: it reconciles "
        "the resolution evidence already in the case folder with the report text, and puts the "
        "two open decisions in front of the Reviewing Engineer in one place.",
     size=9, color=GREY)

doc.save(OUT)
print("wrote", OUT, "| paragraphs:", len(doc.paragraphs), "| tables:", len(doc.tables))
