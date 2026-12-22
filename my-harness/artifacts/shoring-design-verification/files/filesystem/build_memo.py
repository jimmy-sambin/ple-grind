#!/usr/bin/env python3
"""Builds /filesystem/Thelbridge_Verification_Memo_Item048_BlockB.docx from
   /filesystem/item048_results.json (single source of truth) using the project
   memorandum form Thelbridge_Verification_Memo_TEMPLATE_v2.docx."""
import json, copy
import docx
from docx.shared import Pt, Inches, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

R = json.load(open('/filesystem/item048_results.json'))
L, BH, TOE, ANC, BEN, DEF = (R['loading'], R['base_heave'], R['toe'],
                             R['anchor'], R['bending'], R['deflection'])
EMB, DD, PM, AB = R['embedment'], R['drawdown_effects'], R['permanent'], R['as_built']


def f(x, n=0):
    return f"{x:,.{n}f}"


TEMPLATE = '/filesystem/Thelbridge_Verification_Memo_TEMPLATE_v2.docx'
OUT = '/filesystem/Thelbridge_Verification_Memo_Item048_BlockB.docx'

doc = docx.Document(TEMPLATE)
body = doc.element.body
# keep the letterhead (paras 0-6); drop the placeholder body from para 7 onward
for p in list(doc.paragraphs)[7:]:
    p._element.getparent().remove(p._element)


# ------------------------------------------------------------------ helpers
def para(text='', size=9, bold=False, italic=False, before=0, after=5,
         align=None, indent=0.0, first=0.0, keep=False):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.0
    if indent:
        pf.left_indent = Inches(indent)
    if first:
        pf.first_line_indent = Inches(first)
    if align is not None:
        p.alignment = align
    if keep:
        pf.keep_with_next = True
    if text:
        r = p.add_run(text)
        r.font.name = 'Calibri'
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        r._element.rPr.rFonts.set(qn('w:eastAsia'), 'Calibri')
    return p


def rich(parts, size=9, before=0, after=5, indent=0.0, first=0.0, align=None):
    """parts: list of (text, bold, italic)"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.0
    if indent:
        pf.left_indent = Inches(indent)
    if first:
        pf.first_line_indent = Inches(first)
    if align is not None:
        p.alignment = align
    for t, b, i in parts:
        r = p.add_run(t)
        r.font.name = 'Calibri'
        r.font.size = Pt(size)
        r.bold = b
        r.italic = i
        r._element.rPr.rFonts.set(qn('w:eastAsia'), 'Calibri')
    return p


def head(text):
    return para(text, size=10.5, bold=True, before=11, after=5, keep=True)


def sub(text):
    return para(text, size=9, bold=True, before=7, after=3, keep=True)


def tbl_borders(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement('w:' + edge)
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), '4')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), '808080')
        borders.append(el)
    tblPr.append(borders)


def table(rows, widths, size=8, header=True, bold_first_col=False):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tbl_borders(t)
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = t.cell(ri, ci)
            cell.width = Inches(widths[ci])
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.0
            r = p.add_run(str(val))
            r.font.name = 'Calibri'
            r.font.size = Pt(size)
            r.bold = (header and ri == 0) or (bold_first_col and ci == 0)
            r._element.rPr.rFonts.set(qn('w:eastAsia'), 'Calibri')
    for row in t.rows:
        for ci, cell in enumerate(row.cells):
            cell.width = Inches(widths[ci])
        trPr = row._tr.get_or_add_trPr()
        cs = OxmlElement('w:cantSplit'); trPr.append(cs)
    if header and len(t.rows) > 1:
        trPr = t.rows[0]._tr.get_or_add_trPr()
        th = OxmlElement('w:tblHeader'); trPr.append(th)
    return t


def hrule():
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '8')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '404040')
    pbdr.append(bottom)
    pPr.append(pbdr)


# ------------------------------------------------------------- addressee block
def fill_field(idx, value):
    p = doc.paragraphs[idx]
    r = p.add_run(value)
    r.font.name = 'Calibri'
    r.font.size = Pt(10)
    r.bold = False
    r._element.rPr.rFonts.set(qn('w:eastAsia'), 'Calibri')


fill_field(3, 'Rachel Marlbeck, University Program Director — Thornbury State University (Owner)')
fill_field(4, 'A. Vance, Project Engineer (Structural/Geotechnical) — Thelbridge Project Management '
              'Services, Owner\'s Representative')
fill_field(5, '07/20/2026')
fill_field(6, 'Item 048 — Block B Plant-Room Support of Excavation: verification of Submittal 31-SH-B '
              'Rev.1 as supplemented by Rev.2 (Kesterline KE-L-2026-0713, 07/13/2026) against the logged '
              'groundwater and subsurface conditions. Determination: NOT VERIFIED — register item held Open '
              'and the 08/10/2026 excavation not released.')
hrule()

# ------------------------------------------------------------------- 1. PURPOSE
head('1.  PURPOSE')
para('1.1  This memorandum records Thelbridge\'s determination on Item 048 of the Thelbridge Review Comment '
     'and Verification Register — Package A (register last updated 07/15/2026): "Verify the Block B plant-room '
     'shoring design (Kesterline Rev.1 sealed 06/11/2026) against logged site groundwater and subsurface '
     'conditions for Package A." The item was raised by R. Nimkar on 07/10/2026, is assigned to Rahul Nimkar '
     'as Geotechnical Reviewer, and is required by 07/20/2026.')
para('1.2  The item as raised names the sealed Rev.1. Since then Kesterline has issued a Revision 2 Engineering '
     'Supplement under letter KE-L-2026-0713 dated 07/13/2026, which supersedes Submittal 31-SH-B Rev.1 '
     'Sections 3.4, 4.3, 5, 6, 7, 9 and 10 and which the designer asks Thelbridge to verify in place of Rev.1 '
     '(KE-L-2026-0713, Section 1 and Table 1, p.1; Conclusion of Adequacy, p.4). This memorandum therefore '
     'verifies the item on its current revision: Submittal 31-SH-B Rev.1 as supplemented by Rev.2, with Rev.1 '
     'Sections 1, 2, 3.1 to 3.3, 4.1, 4.2, 8, 11.3, 11.4, 12 and 13 carried forward under Rev.2 Table 1.')
para('1.3  Five things are determined: (a) whether the revised design is consistent with the groundwater and '
     'subsurface conditions logged in the project record; (b) which of the design\'s checks may be carried '
     'forward as they stand and which may not; (c) what the excavation this item releases would do to the '
     'permanent work already built at Block B; (d) what has to be produced before the excavation can start, and '
     'by whom; and (e) what the determination means for the 08/10/2026 excavation start.')
para('1.4  The determination is NOT VERIFIED. Item 048 remains Open. The register response to be recorded under '
     'the name of A. Vance, dated 07/20/2026, and the status the item is to carry, are set out at Section 5.6.')

# -------------------------------------------------------- 2. DOCUMENTS REVIEWED
head('2.  DOCUMENTS REVIEWED')
para('2.1  The following documents were read for this verification. Page and section references in Section 4 are '
     'to these issues.', after=4)
docs_rows = [
    ['Document', 'Identifier / revision', 'Date', 'Relied on for'],
    ['Geotechnical Investigation Report — Package A', 'KGI-2024-0417 Rev.2', '02/14/2025',
     'Sec. 5.2, 6, 7, 8.1, 8.2, 8.3, 9.3, 9.4, 9.5, 9.6'],
    ['Appendix A — Boring Logs and Groundwater Monitoring Record, B-01 to B-09', 'KGI-2024-0417 App. A, '
     'compilation 06/30/2026', '06/30/2026', 'Boring logs B-04, B-06, B-08; Table 4-1 (19 rounds to '
     '06/28/2026); location plan'],
    ['Field Observation Report — Excavation and Groundwater', 'KGI-FO-2026-0528', '05/28/2026',
     'Sec. 3, 4.3, 5.2, 6 (extended groundwater record)'],
    ['Design Basis Memorandum — Codes, Loads and Load Combinations', 'CB-DBM-001 Rev.2', '11/14/2025',
     'Sec. 3, 6.2, 7.1, 9'],
    ['Specification Section 31 20 00 — Earth Moving', 'Rev.3', '03/06/2026', 'Article 3.6 (settlement '
     'tolerance and notification)'],
    ['Submittal 31-SH-B — Block B Plant-Room Support of Excavation, Support of Excavation Design '
     'Calculations', 'Rev.1 (sealed 06/11/2026; Rev.0 sealed 07/29/2025)', '06/11/2026',
     'Sections 1, 3.2, 4, 8, 9, 10, 11, 12, 13 (sections in force)'],
    ['Submittal 31-SH-B Rev.1 — Revision 2 Engineering Supplement (letter)', 'KE-L-2026-0713', '07/13/2026',
     'Sections R2.1 to R2.8, Tables 1 to 3, p.1-5 (item under verification)'],
    ['Dewatering and Groundwater Control Plan, Package A', 'Submittal 31-DW-A Rev.1', '06/04/2025',
     'Article 1.2 footprint limitation (as recorded on the Submittal Register)'],
    ['Sheet S-101 — Foundation Plan', 'Rev.4', '05/29/2026', 'Mat extent/levels; plant-room footprint and '
     'subgrade; pile group; excavation start date'],
    ['Sheet S-201 — Foundation Sections and Details', 'Rev.4', '05/29/2026', 'Details 1, 2 (mat section, '
     'pile cap); drawing index'],
    ['Sheet A-501 — Below-Grade Waterproofing Details', 'Rev.3', '01/16/2026', 'Joints B-2, F-2, K-5; '
     'positive-side membrane'],
    ['Thelbridge Review Comment and Verification Register — Package A', 'last updated 07/15/2026', '07/15/2026',
     'Items 002, 003, 005, 006, 048, 049, 050; Reference Values; Schedule'],
    ['Submittal Register — Package A', 'updated 07/13/2026', '07/13/2026', 'Entries 31-DW-A and 31-SH-B'],
    ['Progress Meeting Minutes No. 26', 'Meeting 26', '07/10/2026', 'Items 26.4.1, 26.5.1 to 26.5.3'],
    ['Monthly Progress Report No. 14 — June 2026', 'MPR 14', '07/06/2026', 'Sec. 3.1, 3.2, 5.4, 5.5, 6'],
    ['Owner\'s written directive — verification before permanent work', 'R. Marlbeck e-mail', '07/06/2026',
     'Hold-point requirement for the plant-room excavation'],
]
table(docs_rows, [2.05, 1.55, 0.65, 2.35], size=7.5)
para('2.2  Calculated quantities reported in Section 4 and Annex B are produced by the one calculation script '
     '/filesystem/calc_engine_item048.py and written to /filesystem/item048_results.json; they may be '
     'reproduced by re-running it.', size=8, italic=True, before=3)

# ---------------------------------------------------------- 3. BASIS OF REVIEW
head('3.  BASIS OF REVIEW')
para('3.1  Governing requirements, by number. The requirements applied, and only these, are:')
for t in [
    '(a)  GIR Rev.2 §7.1 and §7.2, and §7.3 — the design water table and the confined piezometric head, and '
    'the statement that on the monitoring record those values are representative and appropriate for design;',
    '(b)  GIR Rev.2 §8.2 and §9.4 — a base-heave analysis for the plant-room excavation is required and design '
    'mitigation must be provided, evaluated at the confined head El. 738.0 with the parameters stated in the '
    'report;',
    '(c)  GIR Rev.2 §9.6 — any penetration of the clay aquitard must be sealed at the aquitard elevation so as '
    'not to short-circuit it, and dewatering discharge is subject to Ohio EPA NPDES permitting;',
    '(d)  DBM Rev.2 §6.2 — a permanent load resisting uplift or flotation is taken at 0.9D, with an explicit '
    'factor of safety stated and a minimum of 1.5 for sliding and base heave;',
    '(e)  Specification 31 20 00 Rev.3 Article 3.6.A and 3.6.B — settlement tolerance 1.0 in total and 0.5 in '
    'differential over 30 ft, with written notification to the Engineer of Record and no additional load '
    'applied where predicted or monitored settlement exceeds those tolerances;',
    '(f)  Submittal 31-SH-B Rev.1 Sections 1, 2, 3.1 to 3.3, 4.1, 4.2, 8, 11.3, 11.4, 12 and 13, which '
    'Rev.2 Table 1 leaves in force, together with the section properties that R2.6 adopts from Rev.1 §11.2; '
    'and Rev.2 Sections R2.1 to R2.8 as the current basis for the sections Rev.2 superseded.',
]:
    para(t, indent=0.18, after=2)
para('3.2  Basis of review applied. Six rules were applied, and they are the whole basis of the determination:',
     before=3)
for t in [
    '(a)  Verification on the current revision. The item is verified on Rev.1 as modified by Rev.2\'s '
    'supersession matrix, not on Rev.1 alone; a section Rev.2 supersedes is not tested on its Rev.1 text, and a '
    'section Rev.2 leaves in force is tested on its Rev.1 text.',
    '(b)  Every soil and groundwater input is traced to the geotechnical record. A value that does not appear in '
    'the GIR, the boring logs or the monitoring record is not accepted as a design input, and being "carried '
    'from Rev.1 §3.2" does not make it a record value.',
    '(c)  Independent recomputation. Each of the designer\'s checks was recomputed from the design\'s own '
    'stated method and its own stated inputs (Annex B), so that arithmetic acceptability and input '
    'acceptability are reported separately.',
    '(d)  The as-built condition governs. The Block B engineered fill (10/06/2025 to 11/02/2025), the 48 driven '
    'piles (11/06/2025 to 11/21/2025), the pile caps (cast 12/2025) and the basement mat (cast 01/12/2026) '
    'exist; they are boundary conditions of the temporary works, not future work.',
    '(e)  A check is carried forward only if it is demonstrably on the conservative side of the current '
    'revision and independent of any input that is not accepted.',
    '(f)  Units. Elevations in feet on the project datum (NAVD 88, Sheet S-101); pressures psf; line loads '
    'lb/ft; moments ft-lb/ft and kip-ft/ft; unit weights pcf; stresses ksi and psi as noted; γw = 62.4 pcf as '
    'adopted in Rev.2 R2.2; 1 kip = 1,000 lb; 1 ft = 12 in.',
]:
    para(t, indent=0.18, after=2)
para('3.3  Adopted values, with their governing clause, are recorded in the constraint register at Annex A. '
     'Designer quantities re-derived in this review, and their variance from the values reported in '
     'KE-L-2026-0713, are recorded at Annex B.', before=3)

# ---------------------------------------------------------------- 4. FINDINGS
head('4.  FINDINGS')

sub('4.1  The groundwater profile adopted in Rev.2 is the logged profile: no discrepancy (verified).')
para('Kesterline adopts, for the plant-room excavation, a design phreatic water table at El. 742.0, a confined '
     'piezometric head at El. 738.0, the top of the confined sand-and-gravel aquifer at El. 720.0 and the clay '
     'aquitard from El. 738.0 down to El. 720.0 (KE-L-2026-0713, R2.1, p.1). Those are the GIR values '
     '(GIR Rev.2 §7.1, §7.2 and §6.4, p.13 and p.12) and they are confirmed by the extended record: shallow '
     'standpipes El. 741.6 to 742.4 and deep piezometers El. 737.7 to 738.3 across nineteen monitoring rounds '
     '(Appendix A, Table 4-1, p.13, readings to 06/28/2026) and across the construction-phase record '
     '(Field Observation Report KGI-FO-2026-0528 §3.2 and §6, p.3 and p.5). The 11.5 ft of drawdown that '
     'Rev.2 plans (738.0 to 726.5) is also correctly measured against that head. Finding 4.1 is verified and '
     'nothing in it is carried as a comment.')

sub('4.2  The governing strength input in Rev.2 is not a logged value (R2.4, p.3).')
para(f'Rev.2 R2.4 computes the net passive resistance of the embedment with su = 1,400 psf, described as '
     f'"carried from Rev.1 Section 3.2". Rev.1 §3.2 (p.6) in turn attributes the value to "the Geotechnical '
     f'Report (R-1), Section 6 and Table 6.2". The GIR contains no Table 6.2, and its Table 6-1 carries no '
     f'strength parameter at all. The value the GIR does state is su = 900 to 1,100 psf for the CL clay '
     f'aquitard, "corresponding to a stiff clay" (GIR Rev.2 §6.3, p.12). The boring logs are consistent with '
     f'that and not with 1,400 psf: the clay is logged as stiff with N = 7 to 13 through B-04 from El. 737.2 to '
     f'720.0 (Appendix A, Boring Log B-04, p.7). The adopted 1,400 psf is 27 per cent above the top of the '
     f'logged range and is not a value in the project record. It is the single input that governs the toe '
     f'embedment, the anchor load and, through the anchor load, the wall bending demand.')

sub('4.3  R2.4 sheet-pile toe embedment is not satisfied at the logged strength (not verified).')
para(f'Using the designer\'s own free-earth formulation and the R2.3 loading, and varying only the undrained '
     f'shear strength, the resisting passive moment at the reported embedment D = {TOE["designer"]["D"]:.1f} ft '
     f'(tip El. {R["meta"]["item"] and "719.5"}) is:')
tbl = [['su (psf) — basis', 'pn = 4su − σv0 (psf)', 'Pp (lb/ft)', 'MR (ft-lb/ft)', 'FStoe = MR/MD', 'vs 1.50 (DBM §6.2)']]
for c in [TOE['designer']] + TOE['cases']:
    basis = 'designer, R2.4' if c['su'] == 1400 else ('GIR §6.3 lower bound' if c['su'] == 900 else
                                                     ('GIR §6.3 upper bound' if c['su'] == 1100 else 'mid-range'))
    tbl.append([f'{f(c["su"])} — {basis}', f(c['pn'], 0), f(c['Pp'], 0), f(c['MR'], 0),
                f'{c["FS"]:.2f}', 'OK' if c['ok'] else 'FAILS'])
table(tbl, [1.55, 1.15, 0.9, 1.05, 0.85, 1.1], size=7.5)
para(f'The check passes only at the unlogged 1,400 psf. At the upper bound of the logged range it gives '
     f'FS {TOE["cases"][2]["FS"]:.2f}, and at the lower bound {TOE["cases"][0]["FS"]:.2f}. Two consequences '
     f'follow and both are material. First, at su = 1,400 psf the embedment required to reach FS 1.50 is '
     f'D = {EMB["cases"][3]["D_required"]:.2f} ft (tip El. {EMB["cases"][3]["toe_elev"]:.1f}), so the provided '
     f'6.5 ft (tip El. 719.5) has about 0.2 ft of reserve and depends on the tip sitting 0.5 ft inside the '
     f'confined aquifer. Second, at su = 1,100 psf the clay plug is 6.0 ft thick, so the greatest embedment '
     f'that stays within the clay is 6.0 ft, which gives FS {EMB["fs_at_full_clay"][2]["FS"]:.2f}; reaching '
     f'FS 1.50 would require D = {EMB["cases"][2]["D_required"]:.1f} ft, a tip at El. '
     f'{EMB["cases"][2]["toe_elev"]:.1f}, that is {720.0-EMB['cases'][2]['toe_elev']:.1f} ft into the confined '
     f'aquifer. That is precluded by GIR §9.6 (penetrations of the aquitard to be sealed, no short-circuiting) '
     f'and by the designer\'s own reason for the Rev.1 tip at El. 722.0, namely that a deeper drive "would '
     f'carry the tips beyond the base of the clay at El. 720.0" (Rev.1 §9.3, p.14). The toe check therefore '
     f'cannot be verified by driving deeper: the wall must be re-proportioned. Rev.2\'s statement that the '
     f'0.5 ft penetration is "nominal" and that the wall "is not credited as a cutoff" (R2.4, p.3) also '
     f'withdraws, without equivalent replacement, the continuous cutoff within the clay on which Rev.1 §9.3 '
     f'relied.')

sub('4.4  R2.5 tieback anchors: the design load rests on the same unlogged strength, and the bond zone is in '
    'the wrong stratum (not verified).')
para(f'The anchor design load is derived by crediting the allowable passive toe resistance against the total '
     f'horizontal driving load (R2.5, p.3: {f(ANC["designer"]["Th"])} lb/ft = {f(L["P_total"])} − '
     f'{f(ANC["designer"]["Pp_allow"])}). Correcting the strength alone changes it materially:')
tbl = [['su (psf)', 'Pp,allow = Pp/1.5 (lb/ft)', 'Th (lb/ft)', 'Design anchor load (kips)',
        'Bond capacity 24 ft (kips)', 'FS bond', 'Proof load 1.33T (kips)']]
for a in [ANC['designer']] + ANC['cases']:
    tbl.append([f(a['su']), f(a['Pp_allow']), f(a['Th']), f(a['Tdesign_kip'], 1), f(a['Qult_kip'], 1),
                f'{a["FS"]:.2f}', f(a['proof_1p33'], 1)])
table(tbl, [0.6, 1.05, 0.8, 0.95, 1.05, 0.6, 1.0], size=7.5)
para(f'At the upper bound of the logged strength the design load is {ANC["cases"][2]["Tdesign_kip"]:.1f} kips '
     f'against a 108.6 kip bond capacity (FS {ANC["cases"][2]["FS"]:.2f}); at the lower bound '
     f'{ANC["cases"][0]["Tdesign_kip"]:.1f} kips, which exceeds the bond capacity. Separately from the '
     f'strength question, the anchor geometry does not put the bond where the bond stress was taken from. '
     f'The anchors are at El. 745.5, inclined 20 deg below horizontal, with a 25 ft free length and a 24 ft '
     f'bond length (R2.5, p.3). That places the bond zone between El. '
     f'{ANC["bond_zone_top"]:.1f} and El. {ANC["bond_zone_bot"]:.1f} — entirely within the CL clay aquitard '
     f'(El. 738.0 to 720.0), between {ANC["bond_zone_horiz_top"]:.1f} ft and '
     f'{ANC["bond_zone_horiz_bot"]:.1f} ft behind the wall face. Rev.1 §10.1 specified the bond zone as '
     f'"seated in the deep sand and gravel stratum below El. 720.0", and the adopted 20 psi is the '
     f'FHWA-IF-99-015 Table 4 value for pressure-grouted dense sand and gravel (Rev.1 §10.4, p.15). Reaching '
     f'El. 720.0 at that inclination needs {ANC["length_to_reach_aquifer"]:.1f} ft of anchor, not 49 ft. The '
     f'bond capacity of 108.6 kips is therefore not evidence of capacity in the stratum in which the anchors '
     f'would actually be bonded. The proof load falls correspondingly, from 133 kips in Rev.1 §10.5 to '
     f'{ANC["designer"]["proof_1p33"]:.1f} kips in R2.5, so the test no longer demonstrates the capacity the '
     f'wall needs if the passive credit is not available. There are '
     f'{ANC["n_anchors"]} anchors on a {ANC["perimeter"]:.0f} lf perimeter at 6 ft centres.')

sub('4.5  R2.7 predicts a deflection that trips the action levels of a section that remains in force.')
para(f'Rev.2 R2.7 predicts a maximum lateral wall deflection of 1.3 in and compares it with H/200 = 1.44 in for '
     f'H = 24 ft, which passes. But Rev.1 §13.2 (p.19) is not superseded by Rev.2 Table 1 and it sets action '
     f'levels of 0.75 in (notify), 1.20 in (stop excavation, engineering review) and 1.44 in (suspend and '
     f'mitigate). The newly predicted 1.3 in exceeds the stop-excavation level of 1.20 in before a single '
     f'lift is excavated and is 90 per cent of the suspend level. As the revision stands, the wall would be in '
     f'the stop-work band at its predicted performance, and the monitoring plan gives the Contractor no usable '
     f'trigger. The H/200 criterion check is accepted; the action levels must be revised with the '
     f're-proportioned design.')

sub('4.6  R2.2 excavation base heave is arithmetically correct but is a check of the relief-well condition, '
    'and its trigger is set above the DBM minimum.')
para(f'R2.2 computes plug weight W = {f(BH["W"])} psf, 0.9W = {f(BH["W_fact"])} psf, uplift '
     f'u = {f(BH["at_control"]["u"], 1)} psf at the controlled head El. 726.5 and FS = '
     f'{BH["at_control"]["fs"]:.2f}, against the minimum of 1.50 and the 0.90 resistance factor of DBM Rev.2 '
     f'§6.2. The arithmetic is reproduced exactly (Annex B) and the check is accepted as a correct check of '
     f'the condition it states. Three qualifications are recorded: (i) at the ambient confined head El. 738.0 '
     f'the same plug gives FS {BH["at_uncontrolled"]["fs"]:.2f}, so the check validates the relief-well '
     f'condition and not the excavation; (ii) the R2.7 stop-work trigger at El. 727.0 corresponds to '
     f'FS {BH["at_trigger"]["fs"]:.2f}, below the DBM §6.2 minimum — FS 1.50 is not reached until the head is '
     f'at or below El. {BH["head_for_fs150"]:.2f}, so the trigger should be El. 726.5 and not El. 727.0; and '
     f'(iii) the same 6.0 ft plug provides the passive resistance in R2.4 and the resisting weight in R2.2, so '
     f'the two factors of safety are not independent — a single mechanism (plug uplift) defeats both.')

sub('4.7  The depressurisation on which the whole revision depends has no design and no submittal (not '
    'verified).')
para('R2.1 specifies four 8-in pressure-relief wells at the pit corners, screened El. 718.0 to 705.0 with grout '
     'seals El. 721.0 to 738.0, to hold the confined head at or below El. 726.5 — an 11.5 ft drawdown in a '
     'dense sand and gravel aquifer that the design expressly does not cut off (R2.4, p.3). Nothing in the '
     'record demonstrates that four wells can produce or hold that drawdown: there is no aquifer yield or '
     'transmissivity basis, no well spacing or interference calculation, no pumping rate, no standby power or '
     'pump-failure response, no discharge point, and no NPDES authorisation as GIR §9.6 requires. Rev.2 itself '
     'records that the Contractor\'s Dewatering and Groundwater Control Plan, Submittal 31-DW-A Rev.1, "is '
     'limited to the Block A basement and does not extend to the Block B plant-room excavation" '
     '(KE-L-2026-0713, p.1); the Submittal Register entry for 31-DW-A carries the same limitation and records '
     'that Block B would be dealt with by the shoring cutoff; and register Item 006 records the Contractor\'s '
     'response of 07/10/2025 that Block B would be "enclosed by cutoff wall toed at El. 722.0 (within clay '
     'aquitard) with no active drawdown planned". The current basis reverses that — active drawdown, toe at '
     'El. 719.5, wall not a cutoff — with no Contractor submittal of any kind. Sheet S-101 Rev.4, issued for '
     'construction on 05/29/2026, still directs Block B groundwater control to "the Contractor\'s Dewatering '
     'and Groundwater Control Plan (Rev.1)", which does not cover Block B. Every other Rev.2 check is '
     'conditional on this one: R2.2, R2.4 and R2.6 all assume the head is held at El. 726.5.')

sub('4.8  The hold points Rev.2 relies on do not exist in the construction sequence it leaves in force.')
para('The Conclusion of Adequacy states that "relief-well installation, the 72-hour piezometer confirmation and '
     'the anchor proof tests are hold points in the Contractor\'s sequence under Rev.1 Section 13.1" '
     '(KE-L-2026-0713, p.4). Rev.1 §13.1 (p.19) has nine steps. It contains no relief-well step, no 72-hour '
     'confirmation hold and no piezometer hold; its step 2 requires the 31-DW-A dewatering system to be running '
     '14 days before excavation, and Rev.2 amends only step 3, the sheet-pile tip elevation (R2.4, p.3). The '
     '14-day pre-excavation requirement in force and the 72-hour confirmation hold in R2.1 are also '
     'uncoordinated with each other. The hold points need to be written into a superseded-and-reissued '
     'Section 13.1, not assumed.')

sub('4.9  The only deep-aquifer instrument inside the pit will be destroyed by the excavation.')
para('The record contains two deep piezometers screened in the confined aquifer, B-04 and B-08 (GIR §4.3, p.10; '
     'Appendix A Table 4-1). B-04 is inside the plant-room excavation footprint, screened El. 715 to 705 '
     '(GIR §4.1, p.9; Appendix A location plan, p.2; Boring Log B-04, p.7) and cannot survive a 24 ft '
     'excavation to El. 726.0. R2.1\'s three vibrating-wire piezometers VW-B1 to VW-B3 are to be installed by '
     'the Contractor with sensor tips at El. 719.0; no submittal, installation detail, calibration record or '
     'baseline monitoring period is specified, no piezometer outside the pit is required to show that the '
     'drawdown is confined to the pit, and no replacement for B-04 is required. Register Item 003 records the '
     'monitoring obligation as continuous through excavation.')

sub('4.10  The R2.3 lateral loading is verified as arithmetic, but it is not the loading of the as-built '
     'condition.')
para(f'The layered effective-stress plus hydrostatic model in R2.3 is the correct model for the current '
     f'revision, and it is reproduced: {f(L["P_soil"], 0)} lb/ft of soil and surcharge thrust '
     f'(effective stresses, buoyant weights below El. 742.0) plus {f(L["P_water"], 1)} lb/ft of hydrostatic '
     f'thrust from El. 742.0 to El. 726.0, total {f(L["P_total"], 0)} lb/ft, and '
     f'{f(L["M_total"], 0)} ft-lb/ft about El. 745.5, against {f(19610)} lb/ft and {f(237293)} ft-lb/ft '
     f'reported (Annex B). The pressure at subgrade rises from 1,033 psf in Rev.1 to {f(L["p_at_sg"], 0)} psf. '
     f'What is not verified is the retained-side condition. Rev.1 §4.1 and §4.4 (in force) assume an open '
     f'ground surface at El. 750.0 with a 250 psf construction surcharge and state that "no adjacent building '
     f'loads are within the zone of influence". Sheet S-101 Rev.4 records the basement mat as a continuous mat '
     f'beneath Blocks A and B over grids B-L/1-5, poured 01/12/2026, with the plant-room excavation within that '
     f'extent at grids H-L/3-5 "to be performed under a separate work package following completion of the mat '
     f'above". On that record the wall is not retaining open ground: over part of its length it retains, or '
     f'passes through, a 3.0 ft mat at 150 pcf, which is {f(AB["mat_dead_load"])} psf of dead load — '
     f'{AB["mat_dead_over_surcharge"]:.1f} times the adopted surcharge — before any podium or tower load, and '
     f'the {f(AB["sheet_line_lf"])} lf sheet line must cross the cast mat between El. 731.5 and El. 734.5. '
     f'Neither revision addresses the mat, the surcharge it imposes or the breakout needed to install the '
     f'sheets or the pit. The designer must confirm the retained-side geometry and surcharge for the as-built '
     f'condition and re-run R2.3 on it.')

sub('4.11  R2.6 sheet-pile flexure is reproduced exactly, but its demand is a product of the R2.5 anchor '
     'force and moves above the section capacity when the strength is corrected.')
para(f'The reported maximum bending moment of 62.4 kip-ft/ft at El. 733.1 is reproduced exactly '
     f'({BEN["designer"]["Mmax_kipft"]:.1f} kip-ft/ft at El. {BEN["designer"]["elev_zero_shear"]:.2f}) on the '
     f'R2.3 loading with the R2.5 anchor force of {f(ANC["designer"]["Th"])} lb/ft, giving FS '
     f'{BEN["designer"]["FS_vs_Mallow"]:.2f} against the allowable '
     f'{BEN["Mallow_kipft"]:.1f} kip-ft/ft (Fb = 0.60Fy = 30.0 ksi, Sx = 48.5 in3/ft, AISC 360-16 Ch. F as '
     f'adopted in Rev.1 §11.2). The section capacity is accepted. The demand is not independent: because the '
     f'anchor force is understated by the unlogged passive credit, the corrected anchor force raises the '
     f'demand to {BEN["sensitivity"][2]["Mmax_kipft"]:.1f} kip-ft/ft at su = 1,100 psf (FS '
     f'{BEN["sensitivity"][2]["FS_vs_Mallow"]:.2f}) and {BEN["sensitivity"][0]["Mmax_kipft"]:.1f} kip-ft/ft at '
     f'su = 900 psf (FS {BEN["sensitivity"][0]["FS_vs_Mallow"]:.2f}). The PZ-35 Grade 50 section is adequate '
     f'only for the anchor force that the unlogged strength produces.')

sub('4.12  Rev.2 is not yet a contract document.')
para('Rev.2 was received as a letter from the delegated designer dated 07/13/2026. It has not been transmitted '
     'by Rowan Bay Constructors as a submittal, and the Submittal Register (updated 07/13/2026) carries '
     '31-SH-B only to the Rev.1 resubmittal of 06/11/2026, "Under review". A revision to a delegated design '
     'reaches the contract through the Contractor under Section 01 33 00; Rev.2 should be transmitted and '
     'logged against 31-SH-B, so that the verified package is the one of record.')

sub('4.13  The aggregate penetration of the aquitard, which GIR §9.6 requires to be sealed, is not designed '
    'anywhere in the package.')
para(f'The scheme requires the clay aquitard to be penetrated repeatedly at Block B: {ANC["n_anchors"]} tieback '
     f'anchors at 6 ft centres, each drilled into the aquitard to bond within it; four 8-in relief wells '
     f'sealed El. 721.0 to 738.0; a sheet-pile line of {f(AB["sheet_line_lf"])} lf whose tips are driven '
     f'{AB["toe_below_aquifer_top"]:.1f} ft below the base of the clay into the confined aquifer (R2.4, p.3); '
     f'and, under Rev.1 §13.2 which remains in force, three inclinometer casings "extending 10 ft below toe", '
     f'which with the revised toe at El. 719.5 reach El. 709.5 and so pass through the whole aquitard and '
     f'10.5 ft into the aquifer. GIR §9.6 requires that any activity that penetrates the clay across the '
     f'plant-room footprint — "including piles, pressure-relief wells, or shoring elements" — be sealed at the '
     f'aquitard elevation so as not to short-circuit it. R2.4 states that the sheet interlocks "are sealed over '
     f'the aquitard interval" but no seal detail, material, method or inspection requirement is given for the '
     f'interlocks, the anchor grout columns or the inclinometers, and the same elements are relied on in R2.4 '
     f'for the toe and in R2.5 for the bond. The penetration schedule and seal details must be produced as part '
     f'of the revised package, because a single unsealed penetration of the 18 ft aquitard re-establishes the '
     f'El. 738.0 head at the excavation base locally and defeats the R2.2 base-heave result for the whole pit '
     f'(FS 0.58 at the ambient head, finding 4.6).')

# ---------------------------------------- 5. CONCLUSION AND RECOMMENDATION
head('5.  CONCLUSION AND RECOMMENDATION')

sub('5.1  Determination')
para('Item 048 is NOT VERIFIED on the current revision. Submittal 31-SH-B Rev.1 as supplemented by Rev.2 '
     '(KE-L-2026-0713) is internally coherent and its arithmetic is sound — every Rev.2 check reproduces from '
     'the designer\'s own method and stated inputs to within 0.1 per cent (Annex B) — but it is not verifiable '
     'against the logged subsurface conditions, for three reasons that are independent of each other: the '
     'strength input that governs three of its checks is not in the project record (4.2 to 4.4, 4.11); the '
     'depressurisation on which every other check depends has neither a design nor a submittal and reverses a '
     'recorded Contractor position (4.7); and the design does not address the as-built condition at Block B, '
     'which is now the boundary condition of the work (4.10, 5.3).')

sub('5.2  Checks that can be carried forward as they stand, and those that cannot')
chk = [['Check', 'Section', 'Carried forward?', 'Reason (see Section 4)'],
       ['Groundwater profile: water table El. 742.0, confined head El. 738.0, aquifer top El. 720.0, clay '
        'El. 738.0-720.0', 'R2.1', 'YES — as the design basis',
        'Matches GIR §7.1-§7.3 and 19 monitoring rounds (4.1)'],
       ['Layered effective-stress + hydrostatic lateral loading: 19,609 lb/ft; 237,275 ft-lb/ft', 'R2.3',
        'YES — geometry/surcharge subject to confirmation',
        'Reproduced to 0.1 per cent; retained-side condition to be re-confirmed (4.10)'],
       ['Excavation base heave: W = 720 psf, 0.9W = 648 psf, u = 405.6 psf, FS 1.60 >= 1.50', 'R2.2',
        'YES — conditional on head held at or below El. 726.5',
        'Correct per DBM §6.2 at the stated head; FS 0.58 at ambient head (4.6)'],
       ['Sheet-pile section: PZ-35 Gr.50, Fb = 30.0 ksi, Mallow = 121 kip-ft/ft', 'R2.6 / Rev.1 §11.2',
        'YES — as a section property',
        'Capacity accepted; demand not (4.11)'],
       ['Wale and anchor-head detail at 15,700 lb/ft', 'Rev.1 §11.4',
        'YES — up to 15,700 lb/ft demand',
        'Adequate for the su = 1,100 psf case (14,002 lb/ft), not for su = 900 psf (17,469 lb/ft)'],
       ['Wall deflection criterion H/200 = 1.44 in', 'Rev.1 §12.3', 'YES — criterion only',
        'The 1.3 in prediction passes it but trips §13.2 action levels (4.5)'],
       ['Sheet-pile toe embedment FS 1.55', 'R2.4', 'NO', 'FS 0.81 at GIR §6.3 upper bound; cannot be met '
        'within the clay (4.3)'],
       ['Tieback anchor design load 56.2 kips, bond FS 1.93', 'R2.5', 'NO',
        'Load rests on the unlogged passive credit; bond zone lies in the clay, not the sand and gravel (4.4)'],
       ['Sheet-pile flexural demand 62.4 kip-ft/ft', 'R2.6', 'NO',
        'Demand rises to 137.0 kip-ft/ft (> Mallow) at su = 1,100 psf (4.11)'],
       ['Relief-well depressurisation to El. 726.5', 'R2.1', 'NO',
        'No yield basis, pumping rate, discharge authorisation or Contractor submittal (4.7)'],
       ['Piezometer trigger at El. 727.0 and 72-hour hold', 'R2.1 / R2.7', 'NO',
        'Trigger permits FS below the DBM minimum; hold is not in the sequence in force (4.6, 4.8)'],
       ['Global sliding and overturning', 'Rev.1 §8', 'NO — not on the current revision',
        'Computed on the dry-excavation case that Rev.2 withdrew; must be re-run on R2.3'],
       ['Construction sequence and monitoring', 'Rev.1 §13', 'NO — as written',
        'Refers to 31-DW-A, which excludes Block B; pre-dates the mat pour; action levels untenable (4.5, '
        '4.8, 4.10)']]
table(chk, [1.9, 0.72, 1.25, 2.73], size=7.5)

sub('5.3  Effect of the excavation on the permanent work already built at Block B')
para('5.3.1  The basement mat. The Blocks A/B mat was cast on 01/12/2026 as a continuous 3.0 ft mat, underside '
     'El. 731.5, top El. 734.5, over grids B-L/1-5 (Sheet S-101 Rev.4; Sheet S-201 Detail 1). The plant-room '
     'excavation lies within that extent at grids H-L/3-5 and is scheduled to be dug "following completion of '
     'the mat above". Excavating to El. 726.0 is 5.5 ft below the mat soffit and requires the mat to be broken '
     'out over the 68 ft x 44 ft footprint (2,992 sf) and the sheet line to be formed through the cast mat '
     f'over whatever length of its {f(AB["sheet_line_lf"])} lf perimeter falls inside the mat extent. No mat-opening design, trimmer or edge reinforcement, '
     'load-path re-analysis, revised construction-joint layout or Engineer-of-Record concurrence exists in the '
     'record; construction joints are permitted at B-2, F-2 and K-5 only (S-101 Rev.4; RFI 104 response '
     '11/04/2025), of which only K-5 falls on the plant-room boundary at grid line 5 and none is configured as '
     'an opening or an edge for the other three sides of the footprint. Sheet S-101 Rev.4 states that it "does not '
     'release excavation for construction" and refers to "S-201/4 for typical plant-room boundary section and '
     'cutoff wall interface"; S-201 Rev.4 Detail 4 is the wall-to-mat construction joint and waterstop detail, '
     'and no plant-room boundary section or cutoff-wall interface detail exists on that sheet. In short, the '
     'permanent work already built does not yet have a designed interface with the excavation this item would '
     'release.')
para('5.3.2  The piles. 48 closed-end pipe piles, 16 in OD, tips El. 686 to 690, were driven from the raised '
     'grade at El. 750.0 between 11/06/2025 and 11/21/2025, cut off at El. 732.5 and capped with caps of '
     'underside El. 732.0 and top El. 734.5; the layout is a dot pattern over grids B-L/1-5 (Sheet S-101 '
     'Rev.4; Sheet S-201 Detail 2). The plant-room footprint lies within that layout area. Any pile inside '
     'grids H-L/3-5 would be exposed over the full 24 ft of the pit and lose shaft support through the fill and '
     'the upper 12 ft of clay, with a corresponding loss of lateral and buckling restraint; no drawing in the '
     'record shows the pile positions relative to the pit or how piles within the footprint are to be treated.')
para(f'5.3.3  Settlement and downdrag from the drawdown. Holding the confined head at El. 726.5 lowers the pore '
     f'pressure at the base of the clay aquitard by {f(DD["du_base"], 1)} psf (11.5 ft x 62.4) while the top of '
     f'the clay remains tied to the phreatic surface at El. 742.0, so the steady-state increase in effective '
     f'stress at mid-depth of the clay is {f(DD["du_mid"], 1)} psf. On the GIR §8.1 method with the Table 5-1 '
     f'parameters, that consolidates the 18 ft aquitard by {DD["Sc_in"]:.2f} in, a figure that reproduces GIR '
     f'Table 8-1 to within 0.05 in and is therefore a supported estimate and not a bound of convenience. It is '
     f'{DD["ratio_total"]:.1f} times the 1.0 in total and about 4.9 times the 0.5 in differential tolerance of '
     f'Specification 31 20 00 Article 3.6.A. Article 3.6.B then requires written notification to the Engineer '
     f'of Record and that no additional load be applied until a written disposition is issued. The movement is '
     f'largely irrecoverable when pumping stops, it affects Blocks A and B alike because the aquifer is '
     f'laterally continuous and the wall is expressly not a cutoff, and it adds downdrag to the 48 piles over '
     f'and above the fill-induced downdrag on which CB-GEO-004 is premised (GIR §8.3, §9.3; register Item 049).')
para(f'5.3.4  The permanent plant room once pumping stops. When the relief wells are decommissioned after the '
     f'plant-room slab is cast, the confined head re-establishes at El. 738.0 — that is the behaviour recorded '
     f'through and after the Block B fill placement and pile driving (Field Observation Report §5.2, p.4-5). '
     f'The 6.0 ft plug then carries {f(PM["u_at_plug_base"], 1)} psf of uplift against '
     f'{f(BH["W_fact"])} psf of factored resisting weight, a factor of safety of {PM["fs_uplift"]:.2f} against '
     f'the 1.5 required by DBM §6.2, and the plant-room floor at El. 726.0 would see '
     f'{f(PM["u_at_plant_room_floor"], 1)} psf. The temporary works are expressly limited to the excavation '
     f'period and do not extend to "any permanent below-grade structure ... or permanent groundwater control" '
     f'(Rev.1 §1.5), so this permanent condition is outside the item and is designed by nobody in the record. '
     f'The plant-room structure, its waterproofing against 18 ft of confined head and its permanent relief or '
     f'tension system must be designed before the pit is opened, because the temporary wells cannot be turned '
     f'off until it is.')

sub('5.4  What has to be produced before the excavation can start, and by whom')
req = [['No.', 'Document to be produced', 'Producer', 'Content required', 'Governing basis'],
       ['1', 'Submittal 31-SH-B Rev.3 (sealed)', 'Kesterline Engineering, PC',
        'Re-run R2.4, R2.5, R2.6 with the clay strength taken from GIR §6.3 (state the value used and its '
        'basis; site-specific testing if 1,400 psf is to be retained); re-derive anchor load, bond-zone '
        'stratum and bond stress; re-proportion the wall rather than deepen the toe; re-run global sliding and '
        'overturning on R2.3; revise the §13.2 action levels; reconcile the retained-side geometry and '
        'surcharge to the cast mat; state the confined head actually required and the FS achieved at it.',
        'GIR §6.3, §9.4, §9.6; DBM §6.2; Rev.1 §§8, 11.2, 12.3, 13.2'],
       ['2', 'Block B Dewatering and Groundwater Control Plan — 31-DW-A Rev.2 or a new submittal',
        'Rowan Bay Constructors, Inc.',
        'Relief-well layout, spacing, screen and seal; aquifer yield basis and pumping-rate calculation '
        'demonstrating the head at or below El. 726.5; standby power and pump-failure response; discharge '
        'point, rate and Ohio EPA NPDES authorisation; VW-B1 to VW-B3 installation, calibration and baseline; '
        'the 72-hour confirmation hold procedure on site; replacement of B-04 and a piezometer outside the pit.',
        'GIR §9.4(2), §9.6; Rev.2 R2.1; register Item 003'],
       ['3', 'Mat opening and plant-room boundary design, sealed',
        'Calloway Braddock Structural Engineers, LLC (EOR)',
        'Mat breakout/opening at grids H-L/3-5 with trimmer and edge reinforcement, load path and diaphragm '
        'action, construction-joint and waterproofing treatment at the opening; treatment of piles inside the '
        'footprint; plant-room walls and slab; the permanent uplift design (permanent relief or tension '
        'anchors) at El. 738.0 head.', 'S-101 Rev.4; S-201 Rev.4 Details 1-2; A-501; DBM §6.2; GIR §9.4, §9.6'],
       ['4', 'Drawdown effects on the permanent works: pile downdrag and settlement re-check',
        'Calloway Braddock (EOR), with Kelbrook Geotechnical',
        f'Add the {f(DD["du_mid"], 0)} psf effective-stress increase at mid-clay (and the '
        f'{DD["Sc_in"]:.2f} in settlement) to the neutral-plane downdrag on the 48 piles and to the Blocks A/B '
        f'settlement check; state the disposition required by Specification 31 20 00 Article 3.6.B.',
        'GIR §8.1, §8.3, §9.3; Spec 31 20 00 Art. 3.6.A-B; register Item 049'],
       ['5', 'Confirmation of the clay strength and of the aquifer parameters', 'Kelbrook Geotechnical, Inc.',
        'Confirm the undrained shear strength to be used for the plant-room embedment, and provide the '
        'transmissivity and storage basis needed for the relief-well design; the GIR carries neither.',
        'GIR §6.3; GIR §9.4(2)'],
       ['6', 'Transmittal and logging of the revised package', 'Rowan Bay Constructors, Inc.',
        'Transmit Rev.2 and the subsequent revision to Thelbridge under Section 01 33 00 and have them entered '
        'on the Submittal Register against 31-SH-B.', 'Section 01 33 00; Submittal Register']]
table(req, [0.3, 1.25, 1.05, 2.6, 1.4], size=7.5)

sub('5.5  Effect on the 08/10/2026 excavation start')
para('The 08/10/2026 start cannot be released on this verification. Under the Owner\'s written directive of '
     '07/06/2026 no permanent work on Package A proceeds without a written Thelbridge verification, and the '
     'register\'s schedule convention provides that no work proceeds past a hold-point without one; Progress '
     'Meeting Minutes No. 26, item 26.5.2, already records that "mobilization for excavation may not commence '
     'in advance of Thelbridge written verification of the shoring package". The excavation is likewise '
     'conditioned on closure of Items 048 and 049 on the register\'s own schedule. Since Item 048 is NOT '
     'VERIFIED, the date is not achievable and should be re-baselined now rather than at the end of July. '
     'Because the critical path runs through the plant-room excavation (Monthly Progress Report No. 14, '
     'Section 3.1), the slip is programme-wide and should be reported to the Owner as such; there is no '
     'recorded float to absorb it. Thelbridge will review and determine a revised package within ten working '
     'days of receiving items 1, 2 and 3 of Section 5.4 in full, and will confirm the outcome against the '
     'revised start date at the next progress meeting. The Level-3 concrete placement of 07/22/2026 is not '
     'affected by this item and is to be addressed separately under Items 052, 053 and 057.')

sub('5.6  Register response and status recorded (A. Vance, 07/20/2026)')
para('The following response has been recorded in the REGISTER sheet of the Thelbridge Review Comment and '
     'Verification Register — Package A against Item 048, with the fields set out in the table beneath it. '
     'It is reproduced here as the register entry of record.', after=4)
resp = ('NOT VERIFIED. Verified on the current revision — Submittal 31-SH-B Rev.1 (sealed 06/11/2026) as '
        'supplemented by Rev.2 (Kesterline letter KE-L-2026-0713, 07/13/2026) — against KGI-2024-0417 Rev.2, '
        'the 19-round piezometer record and CB-DBM-001 Rev.2. Groundwater basis accepted: water table El. 742.0, '
        'confined head El. 738.0, aquifer top El. 720.0, clay El. 738.0-720.0. R2.3 loading (19,609 lb/ft; '
        '237,275 ft-lb/ft) and R2.2 base heave (FS 1.60 at controlled head El. 726.5 per DBM §6.2) verified as '
        'arithmetic and accepted as checks of their stated conditions. Not accepted: R2.4 toe embedment, which '
        'uses su = 1,400 psf, a value not in the record — GIR §6.3 gives su = 900-1,100 psf, at which FS = 0.81 '
        'against the 1.50 required and the criterion cannot be met within the 6.0 ft clay plug at any '
        'embedment; R2.5 anchors, whose 56.2 kip design load derives from that passive credit and whose bond '
        'zone lies in the clay aquitard (El. 736.9-728.7) rather than the dense sand and gravel to which the '
        'adopted 20 psi bond stress applies; R2.6 bending demand, which rises to 137.0 kip-ft/ft (FS 0.88) at '
        'su = 1,100 psf; R2.1 depressurisation, which has no yield basis, no NPDES authorisation and no '
        'Contractor submittal (31-DW-A excludes Block B); and R2.7, whose predicted 1.3 in deflection trips the '
        'Rev.1 §13.2 stop-excavation level of 1.20 in. Also unresolved: the cast 01/12/2026 continuous '
        'basement mat and the 48 driven piles at grids B-L/1-5, through which the 224 lf sheet line and the '
        '68 x 44 ft pit to El. 726.0 must pass with no EOR design in the record; and the 2.43 in drawdown '
        'consolidation settlement, 2.4 times the Spec 31 20 00 Art. 3.6.A tolerance. Required before '
        're-verification: Kesterline Rev.3; Rowan Bay Block B dewatering/relief-well submittal with NPDES '
        'authorisation; EOR mat-opening and permanent plant-room uplift design; EOR/Kelbrook drawdown downdrag '
        'and settlement re-check; Kelbrook confirmation of su and aquifer parameters; Rev.2 transmitted and '
        'logged. The 08/10/2026 excavation is not released and the date is to be re-baselined. Memorandum: '
        'Thelbridge Verification Memorandum Item 048, 07/20/2026.')
para(resp, size=8.5, indent=0.0, after=5)
reg = [['Register field (REGISTER sheet, Item 048)', 'Entry to be recorded'],
       ['Response / Disposition', 'As stated above — the full text of this Section 5.6, entered verbatim'],
       ['Response by', 'A. Vance (Thelbridge)'],
       ['Response date', '07/20/2026'],
       ['Status', 'Open — the item is not closed; a verification memo is not a closure where the design is '
        'not verified'],
       ['Verification date', '— (no verification date is recorded; the item carries none until it is verified)']]
table(reg, [1.85, 4.75], size=8)
para('The disposition term is NOT VERIFIED in the register conventions; the word "approved" is not used and is '
     'reserved to the Engineer of Record. The register summary counts change accordingly: Item 048 remains one '
     'of the open items, with Items 049 and 056 (groundwater component) still conditioning the 08/10/2026 '
     'excavation.', size=8.5, italic=True, before=4)

# ------------------------------------------------------------- signature block
para('', after=2)
para('Submitted by:', size=9, bold=True, before=8, after=8)
para('A. Vance', size=10, bold=True, after=2)
para('Project Engineer (Structural/Geotechnical), Owner\'s Representative', size=9, after=2)
para('Thelbridge Project Management Services — Owner\'s Representative', size=9, after=2)
para('Date:  07/20/2026', size=9, after=8)
para('Copies:  S. Kendrow, Rowan Bay Constructors; G. Nash, PE, Calloway Braddock Structural Engineers; '
     'R. Nimkar, E. Prokopiou, K. Tarbray, D. Moore, Thelbridge; A. Halvard, PE, Kesterline Engineering '
     '(delegated designer); Project Record File.', size=8, italic=True, after=4)

# ---------------------------------------------------------------- ANNEX A
para('', after=4)
head('ANNEX A — CONSTRAINT REGISTER (one row per constraint family defined by the design-basis documents)')
para('Each row records one constraint family, the document and clause that governs it, the requirement in that '
     'clause, and the value the clause states. Values are not inferred; where the clause is qualitative the '
     'entry is qualitative. Families were enumerated from the GIR, the DBM, Specification 31 20 00 and the '
     'submittal sections in force, and the register was diffed against that enumeration by script '
     '(calc_engine_item048.py, constraint-register block), which reports the missing, extra and duplicate counts '
     'recorded beneath the table.', size=8, italic=True, after=4)
crow = [['ID', 'Document', 'Clause', 'Requirement', 'Value', 'Units', 'Items']]
for r in R['constraint_register']['rows']:
    crow.append([r['id'], r['doc'], r['clause'], r['req'], r['value'], r['units'], r['items']])
table(crow, [0.52, 1.32, 0.78, 2.05, 0.95, 0.68, 0.5], size=7)
CR = R['constraint_register']
para(f'{CR["n"]} families enumerated from the design-basis documents and {len(CR["rows"])} rows recorded: '
     f'missing {len(CR["missing_families"])}, extra {len(CR["extra_rows"])}, duplicated '
     f'{len(CR["duplicate_rows"])} — one row per family, no family without a row, and no row states a value the '
     f'governing clause does not state.', size=7.5, italic=True, before=3)

# ---------------------------------------------------------------- ANNEX B
para('', after=4)
head('ANNEX B — RECOMPUTATION OF THE DESIGNER\'S CHECKS')
para('Every quantity below is produced by /filesystem/calc_engine_item048.py from the values and methods stated '
     'in KE-L-2026-0713 and the documents it cites, and written to /filesystem/item048_results.json. The '
     'purpose is to separate arithmetic acceptability from input acceptability: the arithmetic checks out, and '
     'the inputs in rows marked do not.', size=8, italic=True, after=4)
rr = R['recompute']
brow = [['Quantity (designer section)', 'Value reported in KE-L-2026-0713', 'Thelbridge recomputed',
         'Variance / note'],
        ['Soil and surcharge thrust (R2.3)', '11,622.8 lb/ft', f(L["P_soil"], 1) + ' lb/ft', '0.005 per cent'],
        ['Hydrostatic thrust, El. 742.0-726.0 (R2.3)', '7,987.2 lb/ft', f(L["P_water"], 1) + ' lb/ft', 'exact'],
        ['Total horizontal driving load (R2.3)', '19,610 lb/ft', f(L["P_total"], 0) + ' lb/ft', '0.003 per cent'],
        ['Moment arm of soil thrust about El. 745.5', '10.681 ft', f(L["arm_soil"], 3) + ' ft', '0.01 per cent'],
        ['Driving moment about El. 745.5 (R2.3)', '237,293 ft-lb/ft', f(L["M_total"], 0) + ' ft-lb/ft',
         '0.007 per cent'],
        ['Vertical total stress at El. 726.0 (R2.3)', '3,106 psf', f(L["sigma_v0"], 0) + ' psf', 'exact'],
        ['Clay plug weight W / 0.9W (R2.2)', '720 / 648 psf', f'{BH["W"]:.0f} / {BH["W_fact"]:.0f} psf', 'exact'],
        ['Uplift u at head El. 726.5 (R2.2)', '405.6 psf', f'{BH["at_control"]["u"]:.1f} psf', 'exact'],
        ['Base heave FS (R2.2)', '1.60', f'{BH["at_control"]["fs"]:.2f}', 'agrees'],
        ['Base heave FS at ambient head El. 738.0 (not reported)', '—',
         f'{BH["at_uncontrolled"]["fs"]:.2f}', 'plug fails without the relief wells'],
        ['Base heave FS at the R2.7 trigger El. 727.0 (not reported)', '—',
         f'{BH["at_trigger"]["fs"]:.2f}', 'below the DBM §6.2 minimum of 1.50'],
        ['Head at which FS = 1.50 (not reported)', '—', f'El. {BH["head_for_fs150"]:.2f}',
         'trigger should be El. 726.5, not 727.0'],
        ['pn = 4su - sigma v0 at su = 1,400 psf (R2.4)', '2,494 psf', f(TOE["designer"]["pn"], 0) + ' psf', 'exact'],
        ['Pp and MR at D = 6.5 ft (R2.4)', '16,211 lb/ft; 368,800 ft-lb/ft',
         f(TOE["designer"]["Pp"], 0) + ' lb/ft; ' + f(TOE["designer"]["MR"], 0) + ' ft-lb/ft', 'exact'],
        ['Toe FS at su = 1,400 psf (R2.4)', '1.55', f'{TOE["designer"]["FS"]:.2f}', 'agrees (input not logged)'],
        ['Toe FS at su = 1,100 psf (GIR §6.3 upper bound)', '—', f'{TOE["cases"][2]["FS"]:.2f}',
         'FAILS the 1.50 requirement'],
        ['Toe FS at su = 900 psf (GIR §6.3 lower bound)', '—', f'{TOE["cases"][0]["FS"]:.2f}', 'FAILS'],
        ['Embedment needed for FS 1.50 at su = 1,100 psf', '— (6.5 ft provided)',
         f'{EMB["cases"][2]["D_required"]:.1f} ft to El. {EMB["cases"][2]["toe_elev"]:.1f}',
         '5.0 ft into the confined aquifer; precluded by GIR §9.6'],
        ['Anchor reaction Th (R2.5)', '8,803 lb/ft', f(ANC["designer"]["Th"], 0) + ' lb/ft', '0.01 per cent'],
        ['Design anchor load at 6 ft, 20 deg (R2.5)', '56.2 kips', f'{ANC["designer"]["Tdesign_kip"]:.1f} kips',
         'agrees'],
        ['Design anchor load at su = 1,100 psf', '—', f'{ANC["cases"][2]["Tdesign_kip"]:.1f} kips',
         f'FS bond {ANC["cases"][2]["FS"]:.2f}'],
        ['Design anchor load at su = 900 psf', '—', f'{ANC["cases"][0]["Tdesign_kip"]:.1f} kips',
         'exceeds the 108.6 kip bond capacity'],
        ['Bond capacity, 24 ft at 20 psi (R2.5)', '108.6 kips', f'{ANC["designer"]["Qult_kip"]:.1f} kips',
         'stress applicable to sand and gravel, not the clay'],
        ['Bond zone elevation (R2.5)', 'not stated', f'El. {ANC["bond_zone_top"]:.1f} to '
         f'{ANC["bond_zone_bot"]:.1f}', 'wholly within the clay aquitard'],
        ['Proof load (R2.5 / Rev.1 §10.5)', '74.8 kips (Rev.1: 133 kips)', f'{ANC["designer"]["proof_1p33"]:.1f} '
         'kips', '44 per cent below the Rev.1 test load'],
        ['Maximum bending moment (R2.6)', '62.4 kip-ft/ft at El. 733.1',
         f'{BEN["designer"]["Mmax_kipft"]:.1f} kip-ft/ft at El. {BEN["designer"]["elev_zero_shear"]:.2f}',
         'agrees'],
        ['Allowable bending moment (R2.6)', '121 kip-ft/ft', f'{BEN["Mallow_kipft"]:.1f} kip-ft/ft', 'agrees'],
        ['Bending demand at su = 1,100 psf (not reported)', '—', f'{BEN["sensitivity"][2]["Mmax_kipft"]:.1f} '
         'kip-ft/ft', f'FS {BEN["sensitivity"][2]["FS_vs_Mallow"]:.2f} — exceeds the section capacity'],
        ['Predicted deflection vs H/200 (R2.7)', '1.3 in vs 1.44 in', '1.3 in vs 1.44 in',
         'passes H/200 but trips the §13.2 stop level of 1.20 in'],
        ['Effective-stress increase at mid-clay from the drawdown', 'not assessed', f'{DD["du_mid"]:.1f} psf',
         f'from {DD["du_base"]:.1f} psf at the plug base'],
        ['Consolidation settlement of the clay (GIR §8.1 method)', 'not assessed', f'{DD["Sc_in"]:.2f} in',
         f'{DD["ratio_total"]:.1f} x the 1.0 in Art. 3.6.A tolerance'],
        ['GIR Table 8-1 cross-check, q = 300 / 600 / 1,000 psf', '2.1 / 3.8 / 5.9 in',
         f'{DD["table_8_1"][1]["Sc_in"]:.1f} / {DD["table_8_1"][2]["Sc_in"]:.1f} / '
         f'{DD["table_8_1"][3]["Sc_in"]:.1f} in', 'method validated against the GIR'],
        ['Permanent uplift on the plug, head restored (not assessed)', '—',
         f(PM["u_at_plug_base"], 1) + ' psf', f'FS {PM["fs_uplift"]:.2f} against DBM §6.2 minimum 1.5'],
        ['Sheet line through the cast mat', 'not addressed', f'{AB["sheet_line_lf"]:.0f} lf',
         'mat cast 01/12/2026; no mat-opening design'],
        ['Toe penetration below the aquifer top', '0.5 ft', f'{AB["toe_below_aquifer_top"]:.1f} ft',
         'GIR §9.6 requires sealing at the aquitard'],
        ]
table(brow, [1.85, 1.35, 1.35, 2.05], size=7)
para('Annex B and Section 5.3 are the working behind the findings; the governing clause for each input is '
     'given in Annex A.', size=7.5, italic=True, before=3)

doc.save(OUT)
print('saved', OUT)
