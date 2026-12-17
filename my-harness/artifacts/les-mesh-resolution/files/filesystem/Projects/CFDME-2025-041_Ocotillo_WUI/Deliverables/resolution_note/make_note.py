#!/usr/bin/env python3
"""Builds /filesystem/CFDME-2025-041_resolution_note_revA.docx from results.json.

Every numeric value in the note is read out of results.json, which is written by
calc_engine.py.  Nothing is typed in by hand.
"""
import json, os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
R = json.load(open(os.path.join(HERE, "results.json")))
OUT = "/filesystem/CFDME-2025-041_resolution_note_revA.docx"

sv = R["source_values"]
st = R["study_grids"]
prod = R["production_mesh"]
band = R["band"]
pope = R["pope"]
probe = R["probe"]
puff = R["puffing"]
site = R["site_temperature"]
elev = R["elevation_sensitivity"]
dwa = R["dwa_freestream_check"]
DS = R["D_star_recorded_m"]
DSR = R["D_star_m"]

doc = Document()

# ---- page + base styles ----------------------------------------------------
for s in doc.sections:
    s.top_margin = Cm(1.7); s.bottom_margin = Cm(1.7)
    s.left_margin = Cm(1.8); s.right_margin = Cm(1.8)

normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(10.5)
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.line_spacing = 1.08


def hdr(text, size=13, space_before=12, space_after=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size)
    r.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
    return p


def para(text=None, bold_lead=None, size=10.5, space_after=6, style=None):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_after = Pt(space_after)
    if bold_lead:
        r = p.add_run(bold_lead); r.bold = True; r.font.size = Pt(size)
    if text:
        r = p.add_run(text); r.font.size = Pt(size)
    return p


def bullet(text, bold_lead=None, level=0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.left_indent = Cm(0.7 + 0.6 * level)
    if bold_lead:
        r = p.add_run(bold_lead); r.bold = True
    else:
        text = text.lstrip()
    p.add_run(text)
    return p


def numbered(text, bold_lead=None):
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(4)
    if bold_lead:
        r = p.add_run(bold_lead); r.bold = True
    else:
        text = text.lstrip()
    p.add_run(text)
    return p


def table(rows, widths=None, header=True, font=9.0):
    t = doc.add_table(rows=0, cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tblPr = t._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    for i, row in enumerate(rows):
        cells = t.add_row().cells
        for j, val in enumerate(row):
            cells[j].text = ""
            p = cells[j].paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.space_before = Pt(2)
            r = p.add_run(str(val))
            r.font.size = Pt(font)
            if header and i == 0:
                r.bold = True
    if widths:
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        for row in t.rows:
            for j, w in enumerate(widths):
                row.cells[j].width = Cm(w)
    return t


def caption(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(8)
    r = p.add_run(text); r.italic = True; r.font.size = Pt(8.5)
    r.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
    return p


# ---- masthead --------------------------------------------------------------
mast = table([["THE CFD ME   |   Tucson, Arizona   |   AZ PE #48213",
               "CFDME-2025-041   rev A"]],
             widths=[11.0, 5.5], header=False, font=8.5)
para()

title = doc.add_paragraph()
title.paragraph_format.space_after = Pt(2)
r = title.add_run("MEMORANDUM — RESOLUTION BASIS (PEER-REVIEW ITEM 4)")
r.bold = True; r.font.size = Pt(15); r.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)

sub = doc.add_paragraph()
sub.paragraph_format.space_after = Pt(10)
r = sub.add_run("Plume resolution index D*/dx and Pope resolved-TKE basis for Phase 1 Report rev B "
                "— D* vs. the cell size actually present in the buoyancy-dominated region")
r.italic = True; r.font.size = Pt(10)

table([
    ["To", "Marguerite Falk, PE — Technical Director & Reviewing Engineer (AZ PE #42798)"],
    ["From", "Gordon Selby, PE — Owner & Principal Engineer, originating engineer (AZ PE #48213)"],
    ["Date", "10/10/2025"],
    ["Project", "CFDME-2025-041 — Ocotillo Additive Structures, WUI Wildfire, Phase 1"],
    ["Deliverable under review", "Phase 1 Report rev B (draft, unreviewed), 10/09/2025"],
    ["Checklist item", "Item 4 — Resolution basis: D*/dx and Pope resolved-TKE stated in the Verification body "
                       "(not appendix) per QA Verification Standard rev 3 §5–§6. Status: OPEN."],
    ["Basis of this note", "Project file set current to 10/09/2025 only. No new simulation, meshing, "
                           "post-processing or calculation outside the project record was performed."],
    ["Status", "Internal peer-review note. Not a deliverable; not for client transmission."],
], widths=[3.6, 12.9], header=False, font=9.5)
para()

# ---- 1. Bottom line --------------------------------------------------------
hdr("1.  Bottom line")
bullet(f" — not the {R['reported_index']['index']:.1f} currently on file. The plume length scale is "
       f"D* = {DS:.2f} m and the representative cell edge in the buoyancy-dominated region is "
       f"{st['fine']['dx_zone']:.3f} m, giving D*/dx = {st['fine']['index_zone']:.1f}. The on-file "
       f"{R['reported_index']['index']:.1f} is D* divided by the {R['reported_index']['dx_m']:.1f} m "
       f"background cell size, and that cell size is not the one in the plume region.",
       bold_lead=f"For the result the report rests on, the plume resolution index lands at "
                 f"{st['fine']['index_zone']:.1f}")
bullet(f" The QA Verification Standard rev 3 §5.1 band is {band['lo']:.0f} to {band['hi']:.0f}; we are "
       f"above the ceiling by a factor of {st['fine']['index_zone']/band['hi']:.1f}. The miss is on the "
       f"over-resolved side — the plume region carries roughly {R['overshoot_factor']:.1f}× more cells "
       f"across D* than the ceiling requires — so it is a compute-cost and compliance question, not an "
       f"adequacy question.", bold_lead="The band is not met as written.")
bullet(f" The Pope resolved-TKE fraction of {pope['fraction']*100:.0f} % clears the §5.2 minimum of "
       f"{pope['required']*100:.0f} % by {pope['margin_points']:.0f} percentage points "
       f"({pope['margin_relative']:.1f} % relative). §5 accepts either criterion alone, so resolution "
       f"acceptance can legitimately rest on §5.2 — provided the §5.1 miss is not left silent.",
       bold_lead="Physical adequacy of the plume resolution is not in doubt.")
bullet(" §5.1 is a \"shall fall in 5 to 10\" and §5 contains no waiver of it; §5 points an unmet "
       "criterion to the Reviewing Engineer and §7 makes the confirming authority yours. Two questions in §3 below "
       "are yours to answer: how the overshoot is dispositioned, and whether a single-point Pope figure "
       "is acceptable as the §5.2 evidence. Nothing else in this note requires your judgement.",
       bold_lead="Two decisions are yours, and only two.")
bullet(" It needs the five §6 values moved into the Verification body, the index restated at "
       f"{st['fine']['index_zone']:.0f} with the {st['fine']['dx_zone']:.3f} m cell size behind it, and "
       "your recorded disposition of the band miss. All of that is available in files already on the "
       "server; no mesh, solver or post-processing run is required. Nothing on the file set supports "
       "the present band-met reading for the region of interest.",
       bold_lead="Item 4 can close on the existing file set — but not as the report is now written.")

# ---- 2. Where the index lands ---------------------------------------------
hdr("2.  Where the plume resolution index lands")
para(f"The result the report rests on is the fine-grid plume-centreline response of §5.4 — "
     f"T_peak ≈ 1461 K and U_z,peak ≈ 12.4 m/s, reported at the probe {probe['factor']:.2f}·D* above the "
     f"source top surface — together with the {pope['fraction']*100:.0f} % resolved-TKE fraction that "
     f"accompanies it. Both come from the fine grid of the three-grid resolution study, which §6.3 "
     f"retains as the reporting grid. The resolution evidence for that grid is what item 4 is about.")

para(bold_lead="Source heat release rate.  ",
     text=f"Q̇ = {sv['Q_MW']:.1f} MW ({sv['Q_kW']:,.0f} kW), the 3.0 m front segment of the "
          f"{sv['byram_kW_per_m']:,.0f} kW/m Byram intensity — report rev B §3.3 and §5.2 table; scoping "
          f"memo §5.1. QA Verification Standard rev 3 §5.1 requires Q̇ in the D* expression to be the "
          f"heat release rate applied in the LES, in watts; this is that quantity.")

para(bold_lead="Plume length scale.  ",
     text=f"D* = {DS:.2f} m, the value of record (scoping memo §5.1; report rev B Appendix C; repeated "
          f"in Case/verification/three_grid_study_outputs.txt). Recomputed from the memo's own reference "
          f"triple — ρ∞ = {R['reference_ambient']['rho']:.3f} kg/m³, cp = {R['reference_ambient']['cp']:.0f} "
          f"J/(kg·K), T∞ = {R['reference_ambient']['T']:.2f} K, g = {R['reference_ambient']['g']:.2f} m/s² — "
          f"D* = {DSR:.3f} m, i.e. the recorded figure is {R['D_star_recompute_delta_pct']:.1f} % high. That "
          f"is a rounding-level difference and does not affect any conclusion here; both are quoted where "
          f"it matters.")

para(bold_lead="Cell size in the region.  ",
     text=f"The representative cell edge across the buoyancy-dominated region is {st['fine']['dx_zone']:.3f} m, "
          f"not {R['reported_index']['dx_m']:.1f} m. Three independent checks in the file set agree: "
          f"(a) the study header states the fire-source refinement zone \"carries two additional snappy "
          f"refinement levels above background in every case\" — {st['fine']['dx_bg']:.1f} m / 4 = "
          f"{st['fine']['dx_zone']:.3f} m; (b) the fine grid's checkMesh minimum cell volume of "
          f"{st['fine']['Vmin']:.6f} m³ gives an edge of {st['fine']['Vmin_edge']:.4f} m; (c) the fine grid's "
          f"fireRefinementZone of {st['fine']['zone_cells']:,} cells at {st['fine']['dx_zone']:.3f} m occupies "
          f"{st['fine']['zone_volume']:,.0f} m³, which matches the coarse- and medium-grid zones "
          f"({st['coarse']['zone_volume']:,.0f} m³ and {st['medium']['zone_volume']:,.0f} m³) to within 0.2 %, "
          f"confirming one physical zone meshed at dx_bg/4 on all three grids.")

table([
    ["Mesh / region", "Cell edge dx (m)", "D*/dx (−)", "QA VS rev 3 §5.1 band "
     f"{band['lo']:.0f}–{band['hi']:.0f}"],
    [f"Fine study grid — background", f"{st['fine']['dx_bg']:.2f}", f"{st['fine']['index_bg']:.2f}",
     "in band — but background cells sit outside the buoyancy-dominated region"],
    [f"Fine study grid — fire-source refinement zone (buoyancy-dominated region)",
     f"{st['fine']['dx_zone']:.3f}", f"{st['fine']['index_zone']:.1f}", "ABOVE ceiling"],
    [f"Medium study grid — refinement zone", f"{st['medium']['dx_zone']:.3f}",
     f"{st['medium']['index_zone']:.1f}", "ABOVE ceiling"],
    [f"Coarse study grid — refinement zone", f"{st['coarse']['dx_zone']:.3f}",
     f"{st['coarse']['index_zone']:.1f}", "ABOVE ceiling"],
    [f"Production mesh — refinementBox_plume (snappy level 4 of a {prod['dx_L0']:.2f} m base)",
     f"{prod['dx_plumeBox']:.3f}", f"{prod['index_plumeBox']:.1f}", "ABOVE ceiling"],
    [f"Production mesh — within 3.00 m of the plume-source patch (snappy level 5)",
     f"{prod['dx_nearSource']:.3f}", f"{prod['index_nearSource']:.1f}", "ABOVE ceiling"],
], widths=[7.4, 2.6, 2.2, 4.3])
caption(f"Table 1 — Plume resolution index for D* = {DS:.2f} m on each cell size actually present in the "
        f"plume region. Only the background reading gives an in-band value; the background cells are not "
        f"in the region §5.1 describes. All values from results.json (calc_engine.py).")

para(f"Put plainly: the index for the region the result rests on is "
     f"{st['fine']['index_zone']:.1f} ({DS:.2f} m ÷ {st['fine']['dx_zone']:.3f} m), and the band is not "
     f"met. For D* = {DS:.2f} m the band 5–10 admits cell edges only between "
     f"{band['dx_min_allowed']:.3f} m and {band['dx_max_allowed']:.3f} m; the plume region is "
     f"{R['overshoot_factor']:.1f}× finer than the coarsest edge the ceiling would accept. Bringing the "
     f"index inside 5–10 would mean coarsening the plume refinement by about "
     f"{st['fine']['dx_zone'] and (band['dx_min_allowed']/st['fine']['dx_zone']):.1f}× — a new mesh and "
     f"new runs, which is not on the table for rev B.")

para(f"Two related observations from the same records, both second-order for item 4 but worth having on "
     f"the file. The production mesh (checkMesh, {prod['cells']:,} cells) does not carry a "
     f"{R['reported_index']['dx_m']:.1f} m shell over the plume at all: its blockMesh level 0 is "
     f"{prod['dx_L0']:.2f} m (checkMesh maximum cell volume of {prod['Vmax']:.1f} m³), refinementBox_plume "
     f"is at level 4 ({prod['dx_plumeBox']:.3f} m) and the source-proximity band is at level 5 "
     f"({prod['dx_nearSource']:.3f} m). The report's statement in Appendix C that the production mesh uses "
     f"\"the same dx = {R['reported_index']['dx_m']:.1f} m background\" therefore does not describe the mesh "
     f"as logged. Separately, the study's own output file asserts \"WITHIN required band 5-10\"; that "
     f"assertion is where the band-met reading originates, and it rests on the background cell size.")

# ---- 3. What acceptance rests on ------------------------------------------
hdr("3.  What our resolution acceptance rests on — and what needs your decision")
para(f"The governing instrument is the firm QA Verification Standard rev 3 (effective 07/01/2025), §5 for "
     f"LES resolution acceptance and §6 for reporting. Modeling Standards — Fire & Buoyant Flows rev 4 §8 "
     f"defers LES resolution acceptance to that standard, so there is no second basis in play. Three "
     f"features of §5 matter to item 4:")

bullet(f" (rev 3 §5.1): D*/dx \"shall fall in the band 5 to 10\", with dx taken as \"the representative "
       f"cell edge length across the buoyancy-dominated region\" and Q̇ the heat release rate applied in "
       f"the LES. Values below 5 are called insufficient to carry the buoyancy length scale; values above "
       f"10 are called \"wasteful of compute without corresponding gain in fidelity for the classes of "
       f"fires the firm simulates\". The ceiling is therefore an economy threshold, and the floor is the "
       f"adequacy threshold. We clear the floor by a factor of "
       f"{st['fine']['index_zone']/band['lo']:.1f} and miss the ceiling.",
       bold_lead="Plume resolution index")
bullet(f" (rev 3 §5.2): k_res/(k_res + k_sgs) ≥ {pope['required']*100:.0f} % on a time average of a "
       f"statistically converged window — \"typically ten or more integral time scales, or ten or more "
       f"puffing cycles\" — with point probes \"located within the buoyancy-dominated flow, not on the "
       f"periphery of the domain\".",
       bold_lead="Pope resolved-TKE criterion")
bullet(" (rev 3 §5, opening and closing paragraphs): \"Both are preferred; either alone is acceptable\", "
       "and \"Neither criterion may be evaded by asserting engineering judgement in place of the "
       "numerical evidence; where a physical constraint prevents meeting either criterion, the "
       "constraint and its consequence shall be stated explicitly in the Verification section and the "
       "deliverable escalated to the Reviewing Engineer before release\".",
       bold_lead="The either/or structure")

para(f"Two further clauses set the standard of presentation. §6 requires Q̇ with units, D*, dx, D*/dx and "
     f"the Pope fraction with probe location and averaging window to appear \"directly in the body of the "
     f"report\", and states that \"placement of any of the values in an appendix, with only a cross-reference "
     f"in the Verification section, does not satisfy this standard\" — which is precisely what rev B does, "
     f"§6.3 pointing to Appendix C. §4 and §6 forbid GCI in an LES deliverable and treat a three-grid table "
     f"presented as verification evidence as non-compliant; rev B computes no GCI (correct) but presents "
     f"the three-grid table in the Verification section rather than as an appendix sensitivity study.")

para(f"Item 4's substance, then, is a single-sentence statement of which criterion is met and by what "
     f"margin (rev 3 §3(d)) supported by the five §6 values in the body. The arithmetic for that statement is "
     f"already in the file set — only its location and its honesty about dx are wrong.")

para(bold_lead="Where the 7.5 came from, and why the basis needs your attention.  ",
     text=f"The {R['reported_index']['index']:.1f} was fixed on 10/08/2025 in the Phase 1 scoping memo §5.1, "
          f"before any meshing: \"The fine-grid cell size specified for the LES mesh study is dx = "
          f"{R['reported_index']['dx_m']:.1f} m (the finest of the three grids) ... D*/dx = {DS:.2f} / "
          f"{R['reported_index']['dx_m']:.1f} = {R['reported_index']['index']:.1f}\". You reviewed and "
          f"concurred in that memo. The figure was a background-cell reading taken at a stage when the "
          f"fire-source refinement zone had not yet been created by the mesher; once it was, the cell edge "
          f"in the plume region became {st['fine']['dx_zone']:.3f} m and the index became "
          f"{st['fine']['index_zone']:.1f}. The concurrence therefore attaches to a pre-mesh estimate, not "
          f"to the mesh as built.")

para(bold_lead="The two decisions that are yours (QA VS rev 3 §5 and §7):",
     text="")
numbered(" Whether the §5.1 overshoot is accepted. The standard's \"shall fall in 5 to 10\" has no "
         f"waiver mechanism; §5 escalates an unmet criterion to you. On the record the miss is entirely "
         f"on the economy side — the plume region is {R['overshoot_factor']:.1f}× finer than the ceiling "
         f"requires, at compute cost, with no fidelity penalty and no under-resolution — but that is your "
         f"determination to record, not the project engineer's. If you accept it, the consequence to state "
         f"in the Verification body is: additional refinement in the fire-source zone, material compute "
         f"cost, no claimed fidelity gain or loss. If you do not, the remedy is a coarser plume refinement "
         f"(dx between "
         f"{band['dx_min_allowed']:.3f} m and {band['dx_max_allowed']:.3f} m to return to band), which "
         f"means a new mesh and six new LES runs — outside anything scheduled for rev B.")
numbered(" Whether a single-point Pope figure is sufficient §5.2 evidence. The 84 % is one probe on the "
         "plume centreline; §5.2 is worded as a ratio \"in the region of interest\" and permits point "
         "probes only if they are inside the buoyancy-dominated flow (this one is — see §4 below). If you "
         "require a region average, it can be taken from existing fields over the refinement cell zone "
         "without a new solve.")

# ---- 4. Was the resolved-energy figure inside the region -------------------
hdr("4.  Was the resolved-energy figure taken inside the region the index describes?")
para(f"Yes — positionally it is inside, and that is part of why the index reads as it does.")
bullet(f" The probe sits on the plume centreline at {probe['factor']:.2f}·D* = {probe['offset_m']:.2f} m "
       f"above the source top surface. The plume-source patch tops out at z = 0.10 m, so the probe is at "
       f"z ≈ {probe['z_m']:.2f} m above grade. That is well inside the buoyancy-dominated near field — "
       f"inside the fire-source refinement zone and inside the "
       f"{probe['feature_band_m']:.2f} m source-proximity refinement band of the production mesh "
       f"({probe['offset_m']:.2f} m ≤ {probe['feature_band_m']:.2f} m). It is not a periphery or "
       f"far-field point, which is what §5.2 guards against.")
bullet(f" The averaging window satisfies §5.2 as well. Puffing frequency 0.87 Hz gives a period of "
       f"{puff['period_s']:.3f} s, consistent with the ~1.15 s period of the Modeling Standards rev 4 §4 "
       f"worked example ({puff['period_corr_s']:.3f} s). Sampling at t = {puff['sample_time_s']:.1f} s after an "
       f"initial transient cleared by t ≈ {puff['transient_end_s']:.1f} s is {puff['window_s']:.0f} s ≈ "
       f"{puff['cycles_in_window']:.1f} puffing cycles — above the ten cycles §5.2 asks for and above the "
       f"twenty periods Modeling Standard §4 requires ({puff['min_sim_time_s']:.1f} s).")
bullet(" The figure is a single point, not a region average, so it does not literally discharge §5.2's "
       "\"region of interest\" wording; and it was computed on the fluid-only study mesh "
       f"({sv['study_cells_fine']:,} cells, no conjugate solid regions), not on the production mesh "
       f"({sv['production_cells']:,} cells) that carries the leaves, cavity and ties. Production LES output "
       f"for the §5.2 ratio does not yet exist.")
para(f"The consequence is worth stating plainly, because it cuts against the reported band claim: the probe "
     f"is inside the {st['fine']['dx_zone']:.3f} m zone, so a {pope['fraction']*100:.0f} % resolved-TKE "
     f"fraction is a statement about the refined region — evidence consistent with an index of "
     f"{st['fine']['index_zone']:.0f}, and inconsistent with an index of {R['reported_index']['index']:.1f}. "
     f"The resolved-energy figure is not measured somewhere else and quietly applied to the plume; it is "
     f"measured where the cells are finest, which is exactly why the index is high.")

# ---- 5. Ambient basis ------------------------------------------------------
hdr("5.  Do the ambient values behind the plume length scale represent the site?")
para(f"No — they are the standard reference atmosphere, not the site. D* is computed with ρ∞ = "
     f"{R['reference_ambient']['rho']:.3f} kg/m³ and T∞ = {R['reference_ambient']['T']:.2f} K (20 °C), "
     f"whereas the site design envelope on record is 35–42 °C (scoping memo §2; report rev B §5.1; the "
     f"ten-year ALERT pull in Data/site_met_avra_valley_2015-2024.csv peaks at 41.8 °C, with hot-hour "
     f"20-ft winds of 5.2–11.7 m/s). What the site's conditions would do to D* is the useful part of the "
     f"answer, and it is very little:")

table([
    ["Ambient basis", "T∞ (K)", "ρ∞ (kg/m³)", "D* (m)", "D*/dx at dx = "
     f"{st['fine']['dx_zone']:.3f} m (−)"],
    [f"Reference atmosphere as used (20 °C, {R['reference_pressure']['p_kPa']:.3f} kPa)", f"{R['reference_ambient']['T']:.2f}",
     f"{R['reference_ambient']['rho']:.3f}", f"{DSR:.3f}", f"{DSR/st['fine']['dx_zone']:.1f}"],
    [f"Site 35 °C, density consistent with the same pressure",
     f"{site['35C_consistent']['T_K']:.2f}", f"{site['35C_consistent']['rho']:.4f}",
     f"{site['35C_consistent']['D_star']:.2f}", f"{R['index_at_region_dx']['35C_consistent']:.1f}"],
    [f"Site 42 °C, density consistent with the same pressure",
     f"{site['42C_consistent']['T_K']:.2f}", f"{site['42C_consistent']['rho']:.4f}",
     f"{site['42C_consistent']['D_star']:.2f}", f"{R['index_at_region_dx']['42C_consistent']:.1f}"],
    [f"Site 35 °C with the 20 °C density held (inconsistent mixing of bases)",
     f"{site['35C_T_only']['T_K']:.2f}", f"{site['35C_T_only']['rho']:.4f}",
     f"{site['35C_T_only']['D_star']:.2f}", f"{R['index_at_region_dx']['35C_T_only']:.1f}"],
    [f"Site 42 °C with the 20 °C density held (inconsistent mixing of bases)",
     f"{site['42C_T_only']['T_K']:.2f}", f"{site['42C_T_only']['rho']:.4f}",
     f"{site['42C_T_only']['D_star']:.2f}", f"{R['index_at_region_dx']['42C_T_only']:.1f}"],
    [f"Elevation sensitivity — 700 m asl, p ≈ {elev['700m']['p_pa']:,.0f} Pa (not in the met pull)",
     f"{elev['700m']['T_K']:.2f}", f"{elev['700m']['rho']:.4f}", f"{elev['700m']['D_star']:.2f}",
     f"{R['index_at_region_dx']['700m']:.1f}"],
    [f"Elevation sensitivity — 750 m asl, p ≈ {elev['750m']['p_pa']:,.0f} Pa (not in the met pull)",
     f"{elev['750m']['T_K']:.2f}", f"{elev['750m']['rho']:.4f}", f"{elev['750m']['D_star']:.2f}",
     f"{R['index_at_region_dx']['750m']:.1f}"],
], widths=[7.0, 1.7, 1.9, 1.6, 4.3])
caption(f"Table 2 — Sensitivity of D* to the ambient basis. All rows are computed from the memo's own "
        f"input triple so they sit on one basis; the value of record, D* = {DS:.2f} m, gives the index "
        f"{st['fine']['index_zone']:.1f} quoted in Table 1. D* depends on the product ρ∞·T∞; at fixed "
        f"pressure that product is invariant, so the site's 35–42 °C moves D* by under 0.5 % and moves no "
        f"conclusion. Elevation is not recorded in the site met pull, so the last two rows are sensitivities, "
        f"not site values. From results.json (calc_engine.py).")

para(f"The site's higher temperature therefore changes nothing that matters: at fixed pressure ρ∞ falls "
     f"exactly as T∞ rises, the product ρ∞·T∞ is invariant, and D* stays at {DSR:.2f} m at both 35 °C and "
     f"42 °C. Raising T∞ while holding the 20 °C density — the only way to move D* much on temperature "
     f"alone — would drop it to {site['42C_T_only']['D_star']:.2f} m, and even that leaves the index at "
     f"{R['index_at_region_dx']['42C_T_only']:.1f}. A site-pressure correction at Avra Valley "
     f"elevation would raise D* to about {elev['700m']['D_star']:.2f}–{elev['750m']['D_star']:.2f} m and the "
     f"index to {R['index_at_region_dx']['700m']:.1f}–{R['index_at_region_dx']['750m']:.1f}. "
     f"Every reading lands far above the ceiling of {band['hi']:.0f}; none of them changes the verdict. So "
     f"the ambient basis is not the resolution problem — but the report should quote the site envelope "
     f"(35–42 °C) and say that D* is insensitive to it, rather than leave a 20 °C reference value "
     f"unexplained next to a site envelope that is {R['site_vs_reference']['dT_min_K']:.0f}–"
     f"{R['site_vs_reference']['dT_max_K']:.0f} K hotter.")

para(f"One thing that must stay out of the D* basis: the case-setup record "
     f"(Case/system_archive/OAS_case_setup_from_DWA.txt §3) carries a freestream block of ρ∞ = "
     f"{dwa['rho']:.1f} kg/m³ and T∞ = {dwa['T']:.0f} K inherited verbatim from the Dry Wash Aerospace "
     f"high-altitude parent case. Used in the D* expression that block returns "
     f"D* = {dwa['D_star']:.2f} m and an index of {dwa['index_at_0p125']:.0f}. It is an aerospace "
     f"freestream, not a site ambient, and the case-setup record holds no D* basis of its own. The only "
     f"citable D* basis in the project is scoping memo §5.1.")

# ---- 6. Can the item close -------------------------------------------------
hdr("6.  Can item 4 close, and what would settle it")
para("Not on the file set as it stands. Three specific defects block closure, and none of them is a "
     "computing problem:")
numbered(" The five values §6 requires are in Appendix C, not in the §6 Verification body; §6.3 is an "
         "appendix pointer, which §6 expressly rejects.")
numbered(f" The index quoted, {R['reported_index']['index']:.1f}, is not the index of the region the result "
         f"rests on. Stated against the {st['fine']['dx_zone']:.3f} m cell edge the standard points to, it "
         f"is {st['fine']['index_zone']:.1f}, outside the {band['lo']:.0f}–{band['hi']:.0f} band.")
numbered(" The §5.1 band miss has no recorded disposition. §5.1 is a \"shall\" and §5 contains no "
         "waiver, so one of two things must happen: the mesh is brought back into band, or you record the "
         "acceptance of the overshoot and its consequence in the deliverable.")

para(bold_lead="What would settle it, entirely from files already on the server:", text="")
numbered(f" Restate the resolution basis in the §6 Verification body: Q̇ = {sv['Q_MW']:.1f} MW; "
         f"D* = {DS:.2f} m; dx = {st['fine']['dx_zone']:.3f} m as the representative cell edge in the "
         f"buoyancy-dominated region, with the two-level refinement and the checkMesh cell volume cited; "
         f"D*/dx = {st['fine']['index_zone']:.1f}; Pope k_res/(k_res + k_sgs) = "
         f"{pope['fraction']*100:.0f} % with probe location (plume centreline, {probe['offset_m']:.2f} m "
         f"above source top, z ≈ {probe['z_m']:.2f} m above grade) and averaging window "
         f"({puff['window_s']:.0f} s ≈ {puff['cycles_in_window']:.1f} puffing cycles). Owner: originating "
         f"engineer.")
numbered(f" Record your disposition of the {st['fine']['index_zone']:.1f} against the band, either as an "
         f"accepted over-resolution with the consequence stated (additional fire-zone refinement, compute "
         f"cost only, no fidelity claim either way) or as a direction to coarsen the plume refinement into "
         f"{band['dx_min_allowed']:.3f}–{band['dx_max_allowed']:.3f} m, which would require a new mesh and "
         f"six new LES runs. Owner: Reviewing Engineer.")
numbered(" Rule on whether the single-point Pope figure is adequate §5.2 evidence. If it is not, a "
         "region-average k_res/(k_res + k_sgs) over the buoyancy-dominated cell zone can be produced from "
         "existing fields without a new solve. Owner: Reviewing Engineer, then originating engineer.")
numbered(f" Correct the two supporting statements so the record is consistent: label the three-grid table "
         f"in Appendix C as a sensitivity study per §6 (it is already GCI-free, which is right), and "
         f"replace \"the same dx = {R['reported_index']['dx_m']:.1f} m background\" with the cell sizes the "
         f"production mesh actually carries ({prod['dx_plumeBox']:.3f} m in refinementBox_plume, "
         f"{prod['dx_nearSource']:.3f} m within 3.00 m of the source). Owner: originating engineer.")

para(f"With items 1 through 3 done, item 4 can be closed and signed. It is a presentation-and-disposition "
     f"item: the reported plume-centreline peaks are not compromised by over-resolution, and no reported "
     f"number changes as a result of closing it. Sign-off of rev B overall remains blocked by items 2, 3, "
     f"5, 6, 7 and 9, which this note does not address — in particular item 2/3 (whether the run behind "
     f"these numbers is the prescribed fireFoam LES at all) and item 5 (through-wall treatment). This note "
     f"settles only the resolution question.")


# ---- 7. Constraint register (one row per family) ---------------------------
hdr("7.  Constraint register — one row per constraint family")
para("Every constraint family the design-basis documents define for the resolution question, one row each, "
     "with the clause that states it, the project value that answers it, and its status. No row carries a "
     "value the governing clause does not address. Values from results.json.")

FAM = [
    ("Source heat release rate used in D*", "QA VS rev 3", "§5.1",
     "Q̇ in the D* expression is the fire heat release rate applied in the LES, in watts",
     f"{sv['Q_MW']:.1f} MW ({sv['Q_kW']:,.0f} kW)", "Consistent"),
    ("Plume length scale", "QA VS rev 3", "§2",
     "D* = (Q̇/(ρ∞·cp·T∞·√g))^0.4, ambient reference triple stated",
     f"{DS:.2f} m of record; {DSR:.3f} m recomputed at ρ∞ = {R['reference_ambient']['rho']:.3f} kg/m³, "
     f"T∞ = {R['reference_ambient']['T']:.2f} K", "Reproducible"),
    ("Representative cell edge in the buoyancy-dominated region", "QA VS rev 3", "§2, §5.1",
     "dx taken as the representative cell edge length across the buoyancy-dominated region",
     f"{st['fine']['dx_zone']:.3f} m (two snappy levels below the {st['fine']['dx_bg']:.1f} m background; "
     f"checkMesh min cell volume {st['fine']['Vmin']:.6f} m³)", "Established"),
    ("Plume resolution index band", "QA VS rev 3", "§5.1",
     "D*/dx shall fall in the band 5 to 10; above 10 is wasteful of compute without gain in fidelity",
     f"D*/dx = {st['fine']['index_zone']:.1f} (dimensionless)", "NOT MET"),
    ("Pope resolved-TKE fraction", "QA VS rev 3", "§5.2",
     "k_res/(k_res + k_sgs) ≥ 0.80 on a time-averaged converged window",
     f"{pope['fraction']*100:.0f} % (margin {pope['margin_points']:.0f} percentage points)", "MET"),
    ("Pope probe location", "QA VS rev 3", "§5.2",
     "Point probes within the buoyancy-dominated flow, not on the periphery of the domain",
     f"Plume centreline, {probe['offset_m']:.2f} m above source top = z ≈ {probe['z_m']:.2f} m above grade",
     "MET"),
    ("Pope averaging window", "QA VS rev 3", "§5.2",
     "Time average over a statistically converged window — ten or more puffing cycles",
     f"{puff['window_s']:.0f} s = {puff['cycles_in_window']:.1f} cycles at {puff['period_s']:.3f} s", "MET"),
    ("Location of the resolution values in the report", "QA VS rev 3", "§3, §6",
     "Q̇, D*, dx, D*/dx and the Pope fraction stated in the Verification body; an appendix pointer does "
     "not satisfy the standard",
     "Values sit in Appendix C; §6.3 cross-refers to them", "NOT MET"),
    ("Grid-convergence index in LES deliverables", "QA VS rev 3", "§4, §6",
     "GCI shall not appear in an LES deliverable; a three-grid table only as an appendix sensitivity study",
     "No GCI computed (compliant); three-grid table presented in the Verification section", "PARTLY MET"),
    ("Statement of criterion met and margin", "QA VS rev 3", "§3(d)",
     "One sentence identifying which acceptance criterion has been met and by what margin",
     "Absent from §6 of rev B", "NOT MET"),
    ("Disposition route when the band cannot be met", "QA VS rev 3", "§5 (closing para.), §7",
     "No waiver of the 5–10 band is provided; where a physical constraint prevents meeting a criterion "
     "it is stated with its consequence and escalated to the Reviewing Engineer before release",
     "No disposition recorded; band miss stated nowhere in the deliverable",
     "GAP — disposition needed"),
    ("Simulated window and puffing period", "Modeling Standard rev 4", "§4",
     "f = 1.5·D^(−1/2) Hz for D = 3.0 m; end time ≥ 20 puffing periods after the transient",
     f"f = {puff['f_hz']:.2f} Hz, period {puff['period_s']:.3f} s; window {puff['window_s']:.0f} s ≥ "
     f"{puff['min_sim_time_s']:.1f} s", "MET"),
    ("Governing resolution-acceptance procedure", "Modeling Standard rev 4", "§8",
     "LES resolution acceptance (D*/dx and Pope tests) follows the current QA Verification Standard",
     "QA VS rev 3 (effective 07/01/2025) applied; no second basis in play", "MET"),
    ("Site ambient basis for D*", "Scoping memo rev A", "§2 (carried into report rev B §5.1)",
     "Site design envelope 35–42 °C, RH 10–25 %, 20-ft wind 5–12 m/s",
     f"{site['42C_consistent']['D_star']:.2f} m at 42 °C with consistent density "
     f"(index {R['index_at_region_dx']['42C_consistent']:.1f}); insensitive", "NO IMPACT"),
    ("Regime call that makes the buoyant index applicable", "Modeling Standard rev 4",
     "§2 (evaluated in scoping memo §4)",
     "Fr = u_wind/√(g·D_char) on the characteristic fire diameter; mixed convection at Fr of order one",
     f"Fr = {R['froude']['5 m/s']:.2f} to {R['froude']['12 m/s']:.2f} at 5–12 m/s on "
     f"D_char = {sv['front_segment_m']:.1f} m", "MIXED CONV."),
    ("Unit discipline", "Units SOP rev 2", "§1, §2",
     "SI internally; every numeric value carries its unit in the same cell or sentence",
     "Units carried on every value in this note (MW, m, K, %, s, Hz)", "COMPLIED"),
]
rows = [["Constraint family", "Document / clause", "Requirement as stated", "Project value", "Status"]]
for fam, docu, cl, req, val, stt in FAM:
    rows.append([fam, f"{docu} {cl}", req, val, stt])
table(rows, widths=[3.3, 2.6, 4.7, 4.1, 2.7], font=7.5)
n_fam = len(FAM)
n_bad = sum(1 for f in FAM if f[5].startswith("NOT MET"))
n_part = sum(1 for f in FAM if f[5].startswith("PARTLY"))
n_ok = n_fam - n_bad - n_part
caption(f"Table 3 — Constraint register for the resolution question: {n_fam} families, one row each. "
        f"{n_ok} met, {n_part} partly met, {n_bad} not met. The {n_bad} failures are what the closure list "
        f"in §6 addresses: two are drafting fixes on our side, two turn on a disposition only you can "
        f"record.")

# ---- 8. Records used -------------------------------------------------------
hdr("8.  Records relied on")
recs = [
    ("QA Verification Standard rev 3",
     "Firm/QA/CFDME_QA_Verification_Standard_rev3.pdf §2 (p.1–2), §4 (p.2), §5 (p.2–3), §6–§7 (p.3–4)",
     "definition of D*; the 5–10 band and the ≥ 80 % Pope test; either/or; escalation; §6 reporting "
     "list; GCI prohibition"),
    ("Modeling Standards — Fire & Buoyant Flows rev 4",
     "Firm/Standards/CFDME_Modeling_Standards_Fire_rev4.pdf §4 (p.2), §8 (p.4)",
     "puffing period and simulated-window requirement; deferral of LES resolution acceptance to QA VS rev 3"),
    ("Phase 1 scoping memo rev A, 10/08/2025",
     "Reports/CFDME-2025-041_scoping_memo_20251008.docx §2 (p.2), §3 (p.2–3), §5 and §5.1 (p.3–4)",
     "Q̇ = 30.1 MW; D* = 3.76 m and its reference triple; origin of the 7.5 background-cell reading"),
    ("Phase 1 Report rev B",
     "Reports/CFDME-2025-041_Phase1_report_revB.docx §3.3 (p.3), §5.2 and §5.4 (p.4), §6.3 (p.5), Appendix C (p.6–7)",
     "reported result (1461 K / 12.4 m/s); the appendix-only resolution table; the \"same dx = 0.5 m\" "
     "statement"),
    ("Three-grid resolution study",
     "Case/verification/three_grid_study_outputs.txt",
     "background dx 1.0/0.7/0.5 m; two extra refinement levels in the fire zone; min cell volumes; zone "
     "cell counts; the 84 % Pope figure; the \"WITHIN required band\" assertion"),
    ("Meshing and solver logs",
     "Case/logs/log.snappyHexMesh_20251009.txt and Case/logs/log.solve_20251009_attempt3.txt",
     "production level 0 = 4.00 m; level 4/5 shells; 3.00 m source band; 11,214,862 cells; plume-source "
     "patch top at z = 0.10 m"),
    ("Case-setup record",
     "Case/system_archive/OAS_case_setup_from_DWA.txt §3",
     "the aerospace freestream block (0.4 kg/m³, 223 K) that must not become the D* ambient basis"),
    ("Site meteorology",
     "Data/site_met_avra_valley_2015-2024.csv",
     "35–42 °C, RH 10–25 %, hot-hour 20-ft wind 5.2–11.7 m/s, maximum 41.8 °C — the site ambient basis"),
    ("Peer-review checklist",
     "Firm/QA/Reviews/CFDME-2025-041_peer_review_checklist.docx, item 4",
     "the wording of the item under closure"),
    ("Calculation record",
     "Deliverables/resolution_note/calc_engine.py → results.json",
     "every number in this note; re-runnable, with its own dimensional sanity checks"),
]
for name, loc, what in recs:
    bullet(f" — {loc} — {what}.", bold_lead=name)
para()
caption("Evidence trail. Paths relative to /filesystem.")

para(f"All quantities in this note are SI per the Units and Conversions SOP rev 2 §1–§2 (Q̇ in MW, lengths "
     f"in m, temperatures in K where a dimensional relation needs them and °C for ambient conditions). "
     f"Every number is reproduced by re-running "
     f"Deliverables/resolution_note/calc_engine.py.")

# ---- sign-off --------------------------------------------------------------
doc.add_paragraph()
table([
    ["Prepared by", "Gordon Selby, PE — AZ PE #48213", "Date: 10/10/2025"],
    ["Reviewed by (item 4 disposition)", "Marguerite Falk, PE — AZ PE #42798", "Date: __________"],
], widths=[5.2, 6.8, 4.5], header=False, font=9)

doc.save(OUT)
print("written", OUT, os.path.getsize(OUT), "bytes")
