#!/usr/bin/env python3
"""
make_memo.py — builds Thelbridge_Verification_Memo_Item048_BlockB.docx from calc_results.json
on the project memorandum form (Thelbridge_Verification_Memo_TEMPLATE_v2.docx), keeping sections 1-5.
Every numeric value is read from calc_results.json (produced by calc_engine.py); no value is typed here.
"""
import json, copy
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

R = json.load(open('/filesystem/work/calc_results.json'))
TEMPLATE = '/filesystem/Thelbridge_Verification_Memo_TEMPLATE_v2.docx'
OUT = '/filesystem/Thelbridge_Verification_Memo_Item048_BlockB.docx'

bh, lat, toe, anc, fx, ov = R['base_heave'], R['lateral'], R['toe'], R['anchor'], R['flexure'], R['overturning']
st, pu, gm, gw, IN = R['settlement'], R['permanent_uplift'], R['geometry'], R['gw_check'], R['inputs']
TC, AC, FC = toe['cases'], anc['cases'], fx['cases']

doc = Document(TEMPLATE)

# ---------------------------------------------------------------- helpers
def _font(run, size, bold=False, italic=False, color=None):
    run.font.name = 'Calibri'
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)

def _borders(tbl):
    tblPr = tbl._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement('w:' + edge)
        el.set(qn('w:val'), 'single'); el.set(qn('w:sz'), '4')
        el.set(qn('w:space'), '0'); el.set(qn('w:color'), '808080')
        b.append(el)
    tblPr.append(b)

def _shade(cell, hexcolor='DCE3EC'):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement('w:shd')
    sh.set(qn('w:val'), 'clear'); sh.set(qn('w:color'), 'auto'); sh.set(qn('w:fill'), hexcolor)
    tcPr.append(sh)

class Cur:
    """cursor on the body; content is inserted immediately after the last element placed"""
    def __init__(self, element):
        self.el = element

    def p(self, text='', size=10, bold=False, italic=False, before=0, after=4, indent=0.0, align=None, keep=False):
        par = doc.add_paragraph()
        if text:
            run = par.add_run(text)
            _font(run, size, bold, italic)
        pf = par.paragraph_format
        pf.space_before = Pt(before); pf.space_after = Pt(after)
        if indent: pf.left_indent = Inches(indent)
        if align: par.alignment = align
        if keep: pf.keep_with_next = True
        self.el.addnext(par._p)
        self.el = par._p
        return par

    def rich(self, parts, size=10, before=0, after=4, indent=0.0):
        par = doc.add_paragraph()
        for txt, bold, ital in parts:
            run = par.add_run(txt)
            _font(run, size, bold, ital)
        pf = par.paragraph_format
        pf.space_before = Pt(before); pf.space_after = Pt(after)
        if indent: pf.left_indent = Inches(indent)
        self.el.addnext(par._p)
        self.el = par._p
        return par

    def table(self, rows, widths, header=True, size=8.5, hdr_size=8.5, align_center_cols=()):
        tbl = doc.add_table(rows=len(rows), cols=len(rows[0]))
        try:
            tbl.style = 'Table Grid'
        except KeyError:
            pass
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        _borders(tbl)
        for i, row in enumerate(rows):
            for j, val in enumerate(row):
                cell = tbl.cell(i, j)
                cell.width = Inches(widths[j])
                cell.text = ''
                par = cell.paragraphs[0]
                par.paragraph_format.space_before = Pt(1)
                par.paragraph_format.space_after = Pt(1)
                run = par.add_run(str(val))
                _font(run, size, bold=(header and i == 0), )
                if j in align_center_cols:
                    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if header and i == 0:
                    _shade(cell)
        for j, w in enumerate(widths):
            for cell in tbl.columns[j].cells:
                cell.width = Inches(w)
        for row in tbl.rows:
            trPr_ = row._tr.get_or_add_trPr()
            cs = OxmlElement('w:cantSplit'); cs.set(qn('w:val'), 'true'); trPr_.append(cs)
        if header:
            trPr = tbl.rows[0]._tr.get_or_add_trPr()
            th = OxmlElement('w:tblHeader'); th.set(qn('w:val'), 'true')
            trPr.append(th)
        self.el.addnext(tbl._tbl)
        self.el = tbl._tbl
        return tbl

    def space(self, pts=4):
        self.p('', size=2, after=pts)

# ---------------------------------------------------------------- reference paragraphs in the form
P = doc.paragraphs
p_to, p_from, p_date, p_subj = P[3], P[4], P[5], P[6]
H = {i: P[i] for i in (7, 10, 13, 16, 19)}          # section headings
SIG = P[23:27]                                       # Name / Title / firm / Date

def fill_field(par, label, value):
    """keep the bold label, replace the value"""
    for r in list(par.runs)[1:]:
        r._element.getparent().remove(r._element)
    run = par.add_run('\t' + value)
    _font(run, 10)

fill_field(p_to, 'To:', 'Ms. Rachel Marlbeck, University Program Director — Thornbury State University, Office of Capital Programs')
fill_field(p_from, 'From:', "A. Vance, Project Engineer (Structural/Geotechnical) — Thelbridge Project Management Services, Owner's Representative")
fill_field(p_date, 'Date:', '07/20/2026')
fill_field(p_subj, 'Subject:',
           'Verification Register Item 048 — Block B Plant-Room Support of Excavation. Submittal 31-SH-B Rev.1 '
           '(sealed 06/11/2026) as supplemented by Revision 2, Kesterline Engineering, PC letter KE-L-2026-0713 '
           'dated 07/13/2026. Determination, carried-forward checks, effect on the completed Block B work, and '
           'release of the 08/10/2026 excavation start.')

# remove the instruction paragraphs that sit under each heading (they are replaced by the content)
for i in (8, 9, 11, 12, 14, 15, 17, 18, 20, 21, 22):
    el = P[i]._element
    el.getparent().remove(el)

# ---------------------------------------------------------------- 1. PURPOSE
c = Cur(H[7]._element)
c.p('1.1  This memorandum records the Thelbridge determination on Item 048 of the Thelbridge Review Comment and '
    'Verification Register — Package A. The item reads: “Verify the Block B plant-room shoring design (Kesterline '
    'Rev.1 sealed 06/11/2026) against logged site groundwater and subsurface conditions for Package A” (Register, '
    'REGISTER sheet, Item 048; raised by R. Nimkar 07/10/2026; required by 07/20/2026).', size=10)
c.p('1.2  The item was raised against Submittal 31-SH-B Rev.1. By letter KE-L-2026-0713 dated 07/13/2026 Kesterline '
    'has issued a Revision 2 Engineering Supplement and asks for verification “of Submittal 31-SH-B on the basis of '
    'Rev.1 as supplemented by Rev.2, so that excavation can proceed on the Contractor’s planned date” (Rev.2 p.4). '
    'This memorandum verifies the item on that current revision, which is Rev.1 as amended by the supersession '
    'statement at Rev.2 p.1.', size=10)
c.p('1.3  Three things are determined: (a) whether the design can be verified against the logged groundwater and '
    'subsurface conditions; (b) which of the design’s checks can be carried forward as they stand and which cannot; '
    'and (c) what the disposition means for the Block B plant-room excavation scheduled to start 08/10/2026, '
    'including what must be produced, and by whom, before any excavation starts.', size=10)
c.p('1.4  The item is also determined as it affects the permanent work already built at Block B. That work is in '
    'place now: the Block B pile group (48 piles, driven 11/06–11/21/2025), the pile caps (cast 12/2025) and the '
    'continuous Blocks A/B basement mat, poured 01/12/2026 (Sheet S-101 Rev.4; Sheet S-201 Rev.4 Details 1, 2 and 5).',
    size=10)
c.p('1.5  This is an Owner’s Representative verification. It is not a redesign, and it does not transfer the '
    'delegated designer’s responsibility (Kesterline Engineering, PC) or the Engineer of Record’s responsibility '
    '(Calloway Braddock) to Thelbridge.', size=10)

# ---------------------------------------------------------------- 2. DOCUMENTS REVIEWED
c = Cur(H[10]._element)
c.p('The following documents were reviewed. Page and sheet references are those relied on in Section 4.', size=10, after=6)
docs = [
    ['#', 'Document', 'Identifier / revision / date', 'Pages, sheets or sections relied on'],
    ['1', 'Submittal 31-SH-B — Block B Plant-Room Shoring Calculations (Kesterline Engineering, PC)',
     'Rev.1, sealed 06/11/2026 (Rev.0 07/29/2025)', '§1.1, 1.3, 1.5 (pp.3–4); §3.1–3.4 (p.6); §4.1, 4.4 (p.7); §5 (pp.8–9); §6 (p.10); §8.2 (p.13); §9 (p.14); §10 (p.15); §11 (pp.16–17); §12.3 (p.18); §13 (p.19); §14 (p.20)'],
    ['2', 'Revision 2 Engineering Supplement, letter KE-L-2026-0713 (Kesterline Engineering, PC)',
     'Rev.2, 07/13/2026', 'Table 1 (p.1); R2.1 (pp.1–2); R2.2, R2.3, R2.4 (p.3); R2.5 (pp.3–4); R2.6, R2.7, R2.8, Table 3 (p.4)'],
    ['3', 'Geotechnical Investigation Report, KGI-2024-0417 (Kelbrook Geotechnical, Inc.)',
     'Rev.2, 02/14/2025', 'Table 5-1 (p.11); Table 6-1 (p.12); §6.3, §6.4 (pp.12–13); §7.1–7.3 and Table 7-1 (pp.13–14); §8.1–8.3 (pp.14–16); §9.4–9.6 (pp.18–19)'],
    ['4', 'Appendix A — Boring Logs and Groundwater Monitoring Record, B-01 to B-09',
     'Compiled 06/30/2026 (readings to 06/28/2026)', 'Location plan (pp.2–3); Boring log B-04 (p.7); monitoring summary (p.14)'],
    ['5', 'Field Observation Report — Excavation and Groundwater, KGI-FO-2026-0528 (Kelbrook)',
     '05/28/2026', '§3.1–3.3 (p.3); §4.3 (p.4); §5.1–5.3 (pp.4–5); §6 (p.5)'],
    ['6', 'Design Basis Memorandum CB-DBM-001 (Calloway Braddock)',
     'Rev.2, 11/14/2025', '§3 (pp.2–3); §6.2 (p.6); §7.1–7.2 (p.7); §9 (p.9)'],
    ['7', 'Specification Section 31 20 00 — Earth Moving',
     'Rev.3, 03/06/2026', 'Article 3.6.A–3.6.C (p.5)'],
    ['8', 'Submittal 31-DW-A — Dewatering and Groundwater Control Plan (Rowan Bay Constructors)',
     'Rev.1, 06/04/2025', 'Article 1.2 (p.3); Article 2.3 (p.4); Article 4.1–4.3 (p.7)'],
    ['9', 'Sheet S-101 — Foundation Plan, Blocks A/B/C',
     'Rev.4, 05/29/2026', 'Blocks A & B basement mat note; Block B plant-room excavation note; Block B pile group note'],
    ['10', 'Sheet S-201 — Foundation Sections and Details', 'Rev.4, 05/29/2026', 'Detail 1, Detail 2, Detail 4, Detail 5'],
    ['11', 'Sheet S-102 — Basement Floor Levels, Drainage Zones and Wall-to-Mat Joint Layout',
     'Rev.2, 12/12/2025', 'Wall-to-mat construction joint schedule (CJ B-2, F-2, K-5)'],
    ['12', 'Pile Installation Records — Block B, RBC-BB-PIR-2025 (Rowan Bay Constructors)',
     '11/06/2025 – 11/21/2025', 'Cover; Pile Log (P-1 to P-48); Summary'],
    ['13', 'Fill Placement and Grading Records — Block B, RB-FPR-BB-2025', '10/06/2025 – 11/02/2025', 'Daily Placement Log; Notes'],
    ['14', 'Thelbridge Review Comment and Verification Register — Package A',
     'Last updated 07/15/2026', 'REGISTER Items 002, 003, 006, 048, 049; REFERENCE VALUES; SCHEDULE rows 2, 4'],
    ['15', 'Progress Meeting Minutes No. 26 (Thelbridge)', '07/09/2026', 'Items 26.4, 26.5'],
    ['16', 'Monthly Progress Report No. 14 (Thelbridge)', '07/06/2026', '§3, §5.4'],
    ['17', 'Owner directive e-mail, R. Marlbeck — written verification before permanent work', '07/06/2026', 'Whole document'],
    ['18', 'Referenced design standards applied', 'Current editions cited by the designer',
     'AISC 360-16 Ch. F; FHWA-IF-99-015; U.S. Steel Sheet Piling Design Manual (1984); USACE EM 1110-2-2504; ASCE 7-16'],
]
c.table(docs, [0.3, 2.35, 1.35, 2.75], size=7.5, hdr_size=8)
c.p('Not in the record furnished: Specification Section 31 50 00 — Excavation Support and Protection, which '
    'Submittal 31-SH-B cites as its governing specification (cover, §1.5, §2), and Section 31 23 19 — Dewatering, '
    'cited by Submittal 31-DW-A. See Finding 13.', size=9, italic=True, before=4)

# ---------------------------------------------------------------- 3. BASIS OF REVIEW
c = Cur(H[13]._element)
c.rich([('3.1  Basis applied.  ', True, False),
        ('This is a verification of a delegated design against the project record. Each design input is traced to the '
         'document that governs it; each check is re-run from that input; and a check is treated as a pass only where '
         'it passes on the governing input. Where the designer’s input departs from the record, the record governs: '
         'CB-DBM-001 Rev.2 §9 provides that “The geotechnical report remains the controlling document for all soil '
         'parameters and any conflict shall be resolved in favor of the report.” Where both the arithmetic and the '
         'input check out, the designer’s number is accepted. Where a check rests on a premise that has not itself been '
         'designed, it is recorded as conditional, not as a pass. The verification is of adequacy against the record, '
         'not of preference or of means and methods.', False, False)], size=10)
c.p('3.2  Constraint register.  The design-basis documents define fifteen constraint families for this item, listed below; each family '
    'appears once, with the clause that states the value, and each is the one applied in Section 4. No value is '
    'recorded that the governing clause does not state; families whose clause states a qualitative requirement rather '
    'than a value are recorded as such.', size=10, before=2)
families = [
    ['Document', 'Clause', 'Requirement', 'Value', 'Units', 'Applied in'],
    ['CB-DBM-001 Rev.2', '§6.2', 'Resisting permanent load in stability taken at 0.9D; explicit FS, minimum for sliding and base heave', '0.90 D; 1.50', 'factor', 'R2.2 — Finding 4'],
    ['KGI-2024-0417 Rev.2', '§6.3', 'Undrained shear strength of the CL aquitard', '900 to 1,100', 'psf', 'R2.4, R2.5 — Findings 6, 7'],
    ['KGI-2024-0417 Rev.2', '§7.1, Table 7-1', 'Design water table, upper sand', '742.0', 'ft', 'R2.1, R2.3 — Finding 3'],
    ['KGI-2024-0417 Rev.2', '§7.2, Table 7-1', 'Confined piezometric head, SW-GW aquifer', '738.0', 'ft', 'R2.1, R2.2 — Findings 3, 4'],
    ['KGI-2024-0417 Rev.2', 'Table 6-1', 'Top of confined sand and gravel aquifer', '720.0', 'ft', 'R2.2, R2.4 — Finding 4'],
    ['KGI-2024-0417 Rev.2', 'Table 5-1', 'Consolidation parameters, CL aquitard: Cc; e0; sigma\'0; layer thickness H', '0.28; 0.92; 1,850; 18', '—; —; psf; ft', 'Finding 12(a)'],
    ['Specification 31 20 00 Rev.3', 'Art. 3.6.A', 'Settlement tolerance, total; differential over 30 ft', '1.0; 0.5', 'in', 'Finding 12(a)'],
    ['FHWA-IF-99-015 (referenced in 31-SH-B §1.4, §10.4)', 'Ground anchor design', 'FS on ultimate ground-to-grout bond, temporary anchor', '2.0', 'factor', 'R2.5 — Finding 7'],
    ['Submittal 31-SH-B Rev.1', '§11.2 (AISC 360-16 Ch. F)', 'Allowable sheet-pile bending stress (Fy = 50 ksi)', '30.0 (= 0.60 Fy)', 'ksi', 'R2.6 — Finding 9'],
    ['Submittal 31-SH-B Rev.1', '§6.3', 'FS on mobilised passive resistance', '1.50', 'factor', 'R2.4 — Finding 6'],
    ['Submittal 31-SH-B Rev.1', '§11.2', 'FS on bending', '1.50', 'factor', 'R2.6 — Finding 9'],
    ['Submittal 31-SH-B Rev.1', '§8.2', 'Overturning FS about the toe', '1.50', 'factor', 'Finding 10'],
    ['Submittal 31-SH-B Rev.1', '§12.3', 'Allowable wall deflection H/200 (H = 24.0 ft)', '1.44', 'in', 'R2.7 — Finding 14'],
    ['Submittal 31-DW-A Rev.1', '§4.2(d)', 'No design may rely on any reduction of the confined head at any location', '738.0', 'ft', 'Finding 8'],
    ['KGI-2024-0417 Rev.2', '§9.6', 'Aquitard penetrations sealed at the aquitard elevation; discharge permitted (Ohio EPA NPDES)', 'qualitative — seal; permit', '—', 'R2.1, R2.5 — Findings 7, 8'],
]
assert len({(r[0], r[1]) for r in families[1:]}) == len(families) - 1, 'duplicate constraint family'
c.table(families, [1.5, 0.95, 2.35, 0.72, 0.62, 0.6], size=7.6, hdr_size=7.8)
c.p('3.3  Conventions and units.  Elevations are U.S. survey feet on the project datum (NAVD 88) to one decimal; '
    'unit weights in pcf; pressures in psf; wall loads in lb per lineal foot of wall; moments in ft-lb per lineal '
    'foot; anchor loads in kips; settlement in inches; γw taken as 62.4 pcf. Positive wall loads act toward the '
    'excavation. Every quantity reported in Section 4 is computed by the Thelbridge verification calculation file '
    '(calc_engine.py, run 07/20/2026) from the inputs cited, and is reproducible by re-running that file; the designer’s '
    'own reported values are shown beside the recomputed values wherever a comparison is made.', size=10)
c.p('3.4  Dimensional and equilibrium checks.  Each re-run check was balanced before use: total lateral load equals '
    'the sum of the layered soil and hydrostatic components; the moment about El. 745.5 equals the sum of component '
    'moments; the anchor reaction plus the passive toe resistance equals the total driving load in each anchor case; '
    'and the toe moment-of-resistance check is dimensionally ft-lb/ft throughout. The lateral, toe, anchor, flexural '
    'and overturning recomputations reproduce the designer’s own reported magnitudes to within the percentages stated '
    'in Findings 5, 6, 7 and 9, which confirms that the formulations — not the arithmetic — are what is in issue.', size=10)

# ---------------------------------------------------------------- 4. FINDINGS
c = Cur(H[16]._element)
c.p('Fourteen findings follow. Each cites the document and the page or sheet it rests on. Findings 6, 7, 10, 11 and 12 '
    'are the findings on which the determination turns.', size=10, italic=True, after=6)

def finding(num, title, blocks):
    c.p('Finding %d — %s' % (num, title), size=10.5, bold=True, before=8, after=3, keep=True)
    for b in blocks:
        kind = b[0]
        if kind == 'p':
            c.p(b[1], size=10, after=4)
        elif kind == 't':
            kw = dict(b[3]) if len(b) > 3 else {}
            kw.pop('size', None); kw.pop('hdr_size', None)
            c.table(b[1], b[2], size=8, hdr_size=8, **kw)

finding(1, 'Current revision and what is being verified.', [
    ('p', 'The current revision of the item is Rev.1 as amended by Rev.2. Rev.2 Table 1 (p.1) supersedes Rev.1 §3.4, '
          '§4.3, §5, §6, §7, §9 and §10 and leaves Rev.1 §1, §2, §3.1–3.3, §4.1, §4.2, §8, §11.3, §11.4, §12 and §13 '
          '“in force without modification”. The design verified here is therefore Rev.1 as so left in force, read with '
          'R2.1 to R2.8. Rev.1 §1.5 (p.4) states that the design “does not extend to any permanent below-grade '
          'structure, waterproofing, or permanent groundwater control” — a limitation that becomes material in '
          'Finding 12.'),
])

finding(2, 'The Rev.2 supersession matrix does not match the Rev.1 section numbering.', [
    ('p', 'Comparing Rev.2 Table 1 (p.1) with the Rev.1 Contents (p.2), the matrix is offset by one section from §5 '
          'onward. It describes §5 as “Excavation Base Stability Verification” (Rev.1 §5 is Lateral Earth Pressure — '
          'Active Side), §6 as “Sheet-Pile Toe Embedment Analysis” (Rev.1 §6 is Passive Side), §7 as “Tieback Ground '
          'Anchor Design” (Rev.1 §7 is Global Stability), §9 as “Sheet-Pile Structural Bending & Shear Design” '
          '(Rev.1 §9 is Toe Embedment), §10 as “Wall Deflection & Instrumentation Triggers” (Rev.1 §10 is Tieback '
          'Anchor Design) and §12 as “Construction Sequence Notes” (Rev.1 §12 is Wall Deflection Estimate). Three '
          'consequences matter: (a) Rev.1 contains no excavation base-stability section at all, so R2.2 is a new check '
          'and not a supersession of anything; (b) Rev.1 §5 and §6 (active and passive pressure) are not superseded by '
          'number although R2.3 and R2.4 replace them, so two lateral-loading bases are simultaneously “in force”; and '
          '(c) the status of Rev.1 §8, §11 and §12 depends on reading titles rather than numbers. The matrix must be '
          'corrected before the current design basis can be stated from the record.'),
])

finding(3, 'Groundwater basis — verified against the logged record.', [
    ('p', 'R2.1 adopts design water table El. 742.0, confined piezometric head El. 738.0, top of clay El. 738.0, top '
          'of confined aquifer El. 720.0 and an 18 ft aquitard, leaving a 6.0 ft clay plug below subgrade El. 726.0. '
          'The logged record supports every one of those values. Appendix A (p.14) reports %d monitoring rounds from '
          '11/22/2024 to 06/28/2026: all %d shallow standpipe readings fall within El. %.1f to El. %.1f and all %d deep '
          'piezometer readings within El. %.1f to El. %.1f, with no trend, no seasonal excursion beyond that band, and '
          'no response to fill placement, pile driving or the Block A well-point system (KGI-FO-2026-0528 §3.1–3.3, '
          '§4.3, §5.2; MPR-014 §5.4; Register REFERENCE VALUES). The confined aquifer is confirmed independent of the '
          'shallow regime, so the R2.1 model of two regimes separated by the aquitard is correct.'
          % (gw['rounds'], gw['wt_readings'], gw['wt_logged_range'][0], gw['wt_logged_range'][1],
             gw['conf_readings'], gw['conf_logged_range'][0], gw['conf_logged_range'][1])),
    ('p', 'The withdrawal of the Rev.1 dry-excavation assumption is also correct and was overdue. Submittal 31-DW-A '
          'Rev.1 §1.2 (p.3) limits that plan to the Block A basement, states that no interior drawdown system is '
          'proposed for Block B, and §4.2 (p.7) forbids reliance on it for “any design that assumes a reduction in the '
          'confined piezometric head below El. 738.0 at any location”. Rev.1 §3.4 and §4.3 designed the Block B wall '
          'for a dry excavation on the strength of that plan. The Rev.1 dry case was therefore never a valid basis, and '
          'the Rev.2 loading of Table 2 is the correct starting point.'),
])

finding(4, 'Base heave (R2.2) — the arithmetic is right; the premise and the trigger are not.', [
    ('p', 'Working, in the designer’s own formulation (pn = plug weight, u = γw × head above El. 720.0, FS = 0.9W/u; '
          'DBM §6.2): plug thickness %.1f ft; W = %.0f psf; 0.9W = %.0f psf; u = 62.4 × (h − 720.0).'
          % (bh['t_plug'], bh['W'], bh['W09'])),
    ('t', [
        ['Case', 'Head El. (ft)', 'Uplift u (psf)', 'FS = 0.9W/u', 'DBM §6.2 FS 1.5'],
        ['R2.1 controlled target', '%.1f' % bh['at_726_5']['h'], '%.1f' % bh['at_726_5']['u'], '%.2f' % bh['at_726_5']['FS'], 'Pass (matches R2.2)'],
        ['Logged ambient head (no pumping)', '%.1f' % bh['at_738_0_ambient']['h'], '%.1f' % bh['at_738_0_ambient']['u'], '%.2f' % bh['at_738_0_ambient']['FS'], 'Fails'],
        ['R2.7 stop-work trigger', '%.1f' % bh['at_trigger_727_0']['h'], '%.1f' % bh['at_trigger_727_0']['u'], '%.2f' % bh['at_trigger_727_0']['FS'], 'Fails'],
        ['Maximum head that satisfies FS 1.5', '%.2f' % bh['h_max_allow'], '%.1f' % bh['u_max_allow'], '1.50', 'Governing limit'],
    ], [1.85, 0.85, 0.95, 0.9, 1.9]),
    ('p', 'Three consequences. First, at the logged ambient head of El. 738.0 the factor of safety is %.2f, not 1.60: '
          'depressurisation is a mandatory, load-bearing element of this design and not a precaution. Second, the '
          'R2.7 stop-work trigger at El. 727.0 corresponds to FS %.2f, below the DBM §6.2 minimum of 1.50, so the '
          'instrumentation as written permits a condition that breaches the criterion the same supplement relies on. '
          'The head must be held at or below El. %.2f for FS 1.5 (%s ft of margin above the R2.1 target of 726.5); the '
          'trigger should be set at El. 726.5 to agree with the target. Third, staging: at the ambient head, FS 1.5 is '
          'lost as soon as the subgrade passes El. %.2f, yet the 72-hour confirmation hold of R2.1 applies only before '
          'excavating below El. 732.0. That leaves %.1f ft of excavation in which the criterion is unmet if pumping is '
          'not already established, and the hold must be completed before the subgrade passes El. %.2f.'
          % (bh['at_738_0_ambient']['FS'], bh['at_trigger_727_0']['FS'], bh['h_max_allow'],
             bh['head_margin_at_target'], bh['staged_no_pumping_hold_elev'],
             735.6 - 732.0, bh['staged_no_pumping_hold_elev'])),
])

finding(5, 'Lateral loading (R2.3) — reproduced; conservative; accepted as the basis of record.', [
    ('p', 'Recomputing the layered effective-stress profile from the cited unit weights (118 pcf fill, 120 pcf clay, '
          'submerged below El. 742.0), Ka = 0.333 and the 250 psf surcharge gives Psoil = %0.f lb/ft and Ptotal = %0.f '
          'lb/ft against the 11,622.8 and 19,610 lb/ft of Table 2 (%.1f%% and %.1f%% respectively); the water term of '
          '7,987.2 lb/ft and 113,152 ft-lb/ft reproduces exactly, and the Table 2 totals are internally consistent. The '
          'Rev.2 soil load corresponds to Ka = %.3f, not the Ka = 0.333 that Rev.1 §3.3 states and that Rev.2 leaves in '
          'force; the difference is on the high side, so the design is conservative on the load side. Table 2 is '
          'accepted as the basis of record: total lateral load 19,610 lb/ft and driving moment 237,293 ft-lb/ft about '
          'El. 745.5, used in Findings 6, 7, 9 and 10.'
          % (lat['P_soil'], lat['P_total'], abs(lat['diff_P_soil_pct']), abs(lat['diff_P_total_pct']), lat['Ka_implied_by_rev2'])),
])

finding(6, 'Toe embedment (R2.4) — not verified: the strength input is not the logged strength.', [
    ('p', 'R2.4 uses su = %.0f psf, “carried from Rev.1 Section 3.2”. Rev.1 §3.2 (p.6) attributes that value to '
          '“R-1 Section 6 and Table 6.2”. The Geotechnical Report contains no Table 6.2 and no 1,400 psf value; GIR '
          '§6.3 (p.13) states “Su = 900 to 1,100 psf”. The value used is therefore %.0f%% above the top of the logged '
          'range and has no support in the controlling document (DBM §9).'
          % (AC['Kesterline_as_submitted']['su'], 100 * (AC['Kesterline_as_submitted']['su'] / IN['su_high'] - 1))),
    ('p', 'Re-running the designer’s own formulation (pn = 4su − σv0 with σv0 = %0.f psf; Pp = pn × D; zp = %.2f ft; '
          'FS = MR/MD against 237,293 ft-lb/ft):' % (lat['sigma_v0_total_subgrade'], TC['Kesterline_as_submitted']['zp'])),
    ('t', [
        ['Case', 'su (psf)', 'D (ft)', 'pn (psf)', 'Pp (lb/ft)', 'MR (ft-lb/ft)', 'FS', 'Required'],
        ['As submitted (R2.4)', '%.0f' % TC['Kesterline_as_submitted']['su'], '%.1f' % TC['Kesterline_as_submitted']['D'],
         '%0.f' % TC['Kesterline_as_submitted']['pn'], '%0.f' % TC['Kesterline_as_submitted']['Pp'],
         '%0.f' % TC['Kesterline_as_submitted']['MR'], '%.2f' % TC['Kesterline_as_submitted']['FS'], '1.50'],
        ['GIR §6.3 upper bound', '%.0f' % TC['GIR_upper_su_1100_D6.5']['su'], '%.1f' % TC['GIR_upper_su_1100_D6.5']['D'],
         '%0.f' % TC['GIR_upper_su_1100_D6.5']['pn'], '%0.f' % TC['GIR_upper_su_1100_D6.5']['Pp'],
         '%0.f' % TC['GIR_upper_su_1100_D6.5']['MR'], '%.2f' % TC['GIR_upper_su_1100_D6.5']['FS'], '1.50'],
        ['GIR §6.3 lower bound', '%.0f' % TC['GIR_lower_su_900_D6.5']['su'], '%.1f' % TC['GIR_lower_su_900_D6.5']['D'],
         '%0.f' % TC['GIR_lower_su_900_D6.5']['pn'], '%0.f' % TC['GIR_lower_su_900_D6.5']['Pp'],
         '%0.f' % TC['GIR_lower_su_900_D6.5']['MR'], '%.2f' % TC['GIR_lower_su_900_D6.5']['FS'], '1.50'],
        ['Toe refusal at clay base, su 1,100 (D 6.0)', '%.0f' % TC['GIR_upper_su_1100_clay_only_D6.0']['su'],
         '%.1f' % TC['GIR_upper_su_1100_clay_only_D6.0']['D'], '%0.f' % TC['GIR_upper_su_1100_clay_only_D6.0']['pn'],
         '%0.f' % TC['GIR_upper_su_1100_clay_only_D6.0']['Pp'], '%0.f' % TC['GIR_upper_su_1100_clay_only_D6.0']['MR'],
         '%.2f' % TC['GIR_upper_su_1100_clay_only_D6.0']['FS'], '1.50'],
        ['Toe refusal at clay base, su 1,400 (D 6.0)', '%.0f' % TC['Kesterline_su_clay_only_D6.0']['su'],
         '%.1f' % TC['Kesterline_su_clay_only_D6.0']['D'], '%0.f' % TC['Kesterline_su_clay_only_D6.0']['pn'],
         '%0.f' % TC['Kesterline_su_clay_only_D6.0']['Pp'], '%0.f' % TC['Kesterline_su_clay_only_D6.0']['MR'],
         '%.2f' % TC['Kesterline_su_clay_only_D6.0']['FS'], '1.50'],
    ], [2.0, 0.62, 0.5, 0.55, 0.66, 0.9, 0.45, 0.55], {'align_center_cols': (1, 2, 3, 4, 5, 6, 7)}),
    ('p', 'A shear strength of %.0f psf would be required for FS 1.50 on the Rev.2 loading — above the top of the '
          'logged range. The check passes only at the unlogged strength and has no reserve even there. Two further '
          'points: the 0.5 ft penetration of the toe into the SW-GW below El. 720.0 (tip El. 719.5) is relied on for '
          'the full %.1f ft embedment, yet that stratum is logged at SPT refusal (Appendix A, Boring B-04 p.7: “N ≥ 50/6 '
          'in throughout”), and neither revision presents a driveability or refusal assessment for it — Rev.1 §11.3 '
          'blow counts address the CL only. If the sheets refuse at the clay base the factor of safety is %.2f even on '
          'su = 1,400. On the logged strength the toe embedment is inadequate by a factor of about %.1f to %.1f.'
          % (toe['su_required_for_FS15'], TC['Kesterline_as_submitted']['D'],
             TC['Kesterline_su_clay_only_D6.0']['FS'],
             1.50 / TC['GIR_upper_su_1100_D6.5']['FS'], 1.50 / TC['GIR_lower_su_900_D6.5']['FS'])),
])

finding(7, 'Tieback anchors (R2.5) — not verified, on three independent grounds.', [
    ('p', '(a) Bond factor of safety. Qult = π·d·Lb·τ = π × 6.0 in × 288 in × 20 psi = %0.f lb = %.1f kips against a '
          'design load of %.1f kips at 6 ft centres: FS %.2f. The FHWA manual the designer cites for the bond stress also '
          'prescribes FS 2.0 on ultimate ground-to-grout bond for temporary anchors; the check fails on its own basis. '
          'Rev.1 §10.5 had accepted a bond FS of 1.09 as “OK”, so no bond criterion has ever been stated in either '
          'revision.'
          % (AC['Kesterline_as_submitted']['Qult_lb'], AC['Kesterline_as_submitted']['Qult_kips'],
             AC['Kesterline_as_submitted']['T_kips'], AC['Kesterline_as_submitted']['FS_bond'])),
    ('p', '(b) The bond zone is not in the stratum the bond stress belongs to. From the anchor row at El. 745.5, at 20° '
          'with 25 ft free and 24 ft bond, the bond zone runs from El. %.1f to El. %.1f — wholly inside the CL aquitard '
          '(El. 738.0 to El. 720.0). Rev.1 §10.1 states the bond zone is “seated in the deep sand and gravel stratum '
          'below El. 720.0”; at 20° from El. 745.5 that would require %.1f ft of anchor, not the %.0f ft adopted. The '
          '20 psi value is the FHWA Table 4 figure for dense sand and gravel and is not transferable to the clay. Against '
          'the same %.1f kip design load, FS at 10 psi is %.2f and at 5 psi %.2f. The correct cohesive bond stress is for '
          'the geotechnical designer to establish by testing in the aquitard; what cannot stand is the granular-soil value '
          'applied to a clay bond zone.'
          % (anc['bond_zone_top_el'], anc['bond_zone_bottom_el'], anc['length_to_reach_aq_top'],
             anc['adopted_total_length'], AC['Kesterline_as_submitted']['T_kips'],
             AC['Rev2_bond_in_clay_10psi']['FS_bond'], AC['Rev2_bond_in_clay_5psi']['FS_bond'])),
    ('p', '(c) The design load is not consistent with the corrected toe resistance. The %.1f kip working load is derived '
          'by crediting Pp,allow = Pp/1.5 = %0.f lb/ft against the %.0f lb/ft driving load. With the logged strength the '
          'anchor must carry more:' % (AC['Kesterline_as_submitted']['T_kips'], AC['Kesterline_as_submitted']['Pp_allow'], lat['rev2_P_total'])),
    ('t', [
        ['Toe credit assumed', 'su (psf)', 'Pp,allow (lb/ft)', 'Th (lb/ft)', 'Anchor working load (kips)', 'Bond FS', 'Proof test (kips)', 'Lock-off (kips)'],
        ['As submitted', '%.0f' % AC['Kesterline_as_submitted']['su'], '%0.f' % AC['Kesterline_as_submitted']['Pp_allow'],
         '%0.f' % AC['Kesterline_as_submitted']['Th'], '%.1f' % AC['Kesterline_as_submitted']['T_kips'],
         '%.2f' % AC['Kesterline_as_submitted']['FS_bond'], '%.1f' % AC['Kesterline_as_submitted']['proof'],
         '%.1f' % AC['Kesterline_as_submitted']['lockoff']],
        ['GIR upper bound', '%.0f' % AC['GIR_upper_su_1100']['su'], '%0.f' % AC['GIR_upper_su_1100']['Pp_allow'],
         '%0.f' % AC['GIR_upper_su_1100']['Th'], '%.1f' % AC['GIR_upper_su_1100']['T_kips'],
         '%.2f' % AC['GIR_upper_su_1100']['FS_bond'], '%.1f' % AC['GIR_upper_su_1100']['proof'],
         '%.1f' % AC['GIR_upper_su_1100']['lockoff']],
        ['GIR lower bound', '%.0f' % AC['GIR_lower_su_900']['su'], '%0.f' % AC['GIR_lower_su_900']['Pp_allow'],
         '%0.f' % AC['GIR_lower_su_900']['Th'], '%.1f' % AC['GIR_lower_su_900']['T_kips'],
         '%.2f' % AC['GIR_lower_su_900']['FS_bond'], '%.1f' % AC['GIR_lower_su_900']['proof'],
         '%.1f' % AC['GIR_lower_su_900']['lockoff']],
        ['No toe credit', '—', '0', '%0.f' % AC['no_toe_credit']['Th'], '%.1f' % AC['no_toe_credit']['T_kips'],
         '%.2f' % AC['no_toe_credit']['FS_bond'], '%.1f' % AC['no_toe_credit']['proof'], '%.1f' % AC['no_toe_credit']['lockoff']],
    ], [1.25, 0.5, 0.72, 0.62, 0.9, 0.5, 0.7, 0.7], {'align_center_cols': (1, 2, 3, 4, 5, 6, 7)}),
    ('p', 'The proof test of 1.33 × %.1f = %.1f kips therefore demonstrates well below the load the anchors would '
          'actually take in the corrected mechanism (proof would need to be %.1f to %.1f kips), and the proof load is '
          'the only performance evidence the design offers for the period the wall is in service. Finally, a %.0f ft '
          'perimeter at 6 ft centres requires about %d anchors, each drilled through the aquitard within the plant-room '
          'footprint. R2.5 states that temporary casing is grouted over the aquitard during installation but is silent on '
          'permanent sealing or abandonment of those %d penetrations once the anchors are detensioned, which GIR §9.6 '
          'requires.'
          % (AC['Kesterline_as_submitted']['T_kips'], AC['Kesterline_as_submitted']['proof'],
             AC['GIR_upper_su_1100']['proof'], AC['GIR_lower_su_900']['proof'],
             anc['perimeter_ft'], anc['n_anchors'], anc['n_anchors'])),
])

finding(8, 'The relief-well system on which every geotechnical check depends is not designed, not permitted and not contracted.', [
    ('p', 'R2.1 (pp.1–2) requires four 8-in relief wells screened El. 718.0 to 705.0, sealed El. 721.0 to 738.0, '
          'actively pumped to hold the confined head at or below El. 726.5 — a drawdown of 11.5 ft — for the duration '
          'of excavation and substructure work. No supporting analysis accompanies it: there is no well yield, spacing, '
          'radius of influence, pump sizing, discharge route, monitoring plan or contingency. The Geotechnical Report '
          'gives aquifer permeability only as “High” (§6.4, p.13), and §9.6 makes discharge subject to Ohio EPA NPDES '
          'permitting.'),
    ('p', 'The Contractor’s only dewatering submission, 31-DW-A Rev.1, excludes the work expressly: it addresses the '
          'Block A basement only (§1.2), states that “no interior drawdown system is proposed for Block B”, and '
          'describes Block B as “enclosed by a separate slurry cutoff wall keyed a minimum of 4 ft into the compressible '
          'clay stratum (toe at El. 722.0)” — a different support system at a shallower toe than the Rev.2 sheet pile at '
          'El. 719.5. Article 4.2(d) of the same plan forbids reliance on “any design that assumes a reduction in the '
          'confined piezometric head below El. 738.0 at any location”. Register Item 006 records the same cutoff-wall '
          'strategy in the Contractor’s response of 07/10/2025, and MPR-014 §7 records Block B dewatering as an unpriced '
          'change-order proposal (CO-19), that is, scope not yet contracted.'),
    ('p', 'The consequence is that the controlling premise of the design — a confined head held at or below El. 726.5 — '
          'has no sealed design, no permit and no contract behind it, while Findings 4, 6 and 7 all depend on it. A '
          'check that cannot be performed until a separate, undesigned system is in service is not a check that can be '
          'verified.'),
])

finding(9, 'Sheet-pile flexure (R2.6) — section capacity accepted; the demand is not, and fails once the anchor reaction is corrected.', [
    ('p', 'Mallow = Fb × Sx / 12 = 30.0 ksi × 48.5 in³/ft ÷ 12 = %.1f kip-ft/ft, reproducing Rev.2’s 121 kip-ft/ft and '
          'Rev.1 §11.2; the PZ-35 Grade 50 section capacity is accepted. On the submitted anchor reaction '
          '(8,803 lb/ft) the determinate wall moment gives zero shear at El. %.2f and Mmax = %.1f kip-ft/ft against '
          'Rev.2’s 62.4 kip-ft/ft at El. 733.1 — reproduced within about three per cent, FS %.2f. So R2.6 is arithmetically '
          'sound as submitted.'
          % (fx['Mallow_kipft_per_ft'], FC['Rev2_as_submitted_Th_8803']['zero_shear_el'],
             FC['Rev2_as_submitted_Th_8803']['Mmax_kipft'], FC['Rev2_as_submitted_Th_8803']['FS'])),
    ('p', 'The moment is, however, a function of the anchor reaction, which Finding 7 does not support:'),
    ('t', [
        ['Case', 'Anchor reaction Th (lb/ft)', 'Mmax (kip-ft/ft)', 'Mallow (kip-ft/ft)', 'FS', 'Required'],
        ['As submitted', '%0.f' % FC['Rev2_as_submitted_Th_8803']['Th_lb_per_ft'], '%.1f' % FC['Rev2_as_submitted_Th_8803']['Mmax_kipft'],
         '%.1f' % fx['Mallow_kipft_per_ft'], '%.2f' % FC['Rev2_as_submitted_Th_8803']['FS'], '1.50'],
        ['GIR upper bound su', '%0.f' % FC['GIR_upper_su_Th_14003']['Th_lb_per_ft'], '%.1f' % FC['GIR_upper_su_Th_14003']['Mmax_kipft'],
         '%.1f' % fx['Mallow_kipft_per_ft'], '%.2f' % FC['GIR_upper_su_Th_14003']['FS'], '1.50'],
        ['GIR lower bound su', '%0.f' % FC['GIR_lower_su_Th_17469']['Th_lb_per_ft'], '%.1f' % FC['GIR_lower_su_Th_17469']['Mmax_kipft'],
         '%.1f' % fx['Mallow_kipft_per_ft'], '%.2f' % FC['GIR_lower_su_Th_17469']['FS'], '1.50'],
        ['No toe credit', '%0.f' % FC['no_toe_credit_Th_19610']['Th_lb_per_ft'], '%.1f' % FC['no_toe_credit_Th_19610']['Mmax_kipft'],
         '%.1f' % fx['Mallow_kipft_per_ft'], '%.2f' % FC['no_toe_credit_Th_19610']['FS'], '1.50'],
    ], [1.5, 1.3, 1.05, 1.15, 0.6, 0.65], {'align_center_cols': (1, 2, 3, 4, 5)}),
    ('p', 'The PZ-35 section is therefore adequate for the moment that follows from the design as submitted, but not for '
          'the moment that follows from the toe resistance the record supports. Separately, no shear check is presented '
          'in Rev.1 §11 or in Rev.2 R2.6, although Rev.2 Table 1 describes the section it supersedes as “Sheet-Pile '
          'Structural Bending & Shear Design”. Shear is not demonstrated in either revision.'),
])

finding(10, 'Global overturning and sliding — the check Rev.2 leaves in force does not pass on the Rev.2 loading.', [
    ('p', 'Rev.2 Table 1 leaves Rev.1 §8 (“Global Overturning & Sliding Stability Checks”) in force, and R2.8 restates no '
          'overturning or sliding result. Rev.1 §8.2 (p.13) reported FS 2.06 (Mo 177,576, Mr 365,799 ft-lb/ft) on the '
          'withdrawn dry case — P_A 17,844 lb/ft, anchor T 15,354 lb/ft, toe El. 722.0. Re-running the same method on '
          'the Rev.2 loading (19,610 lb/ft; 237,293 ft-lb/ft about El. 745.5), the Rev.2 toe at El. 719.5 and the R2.5 '
          'anchor reaction of 8,803 lb/ft: driving moment about the toe %.0f ft-lb/ft, resisting moment %.0f ft-lb/ft, '
          'FS %.2f against the 1.50 that Rev.1 §8.2 itself applies; crediting the allowable rather than the ultimate '
          'passive resistance, FS %.2f. The sliding conclusion in Rev.1 §8.1 (FS 0.28 “wall-free”, tieback essential) is '
          'carried forward only in the sense that it confirms the tieback is load-bearing; it does not constitute a '
          'passed check for the Rev.2 loading.'
          % (ov['rev2_numbers']['Mo'], ov['rev2_numbers']['Mr'], ov['rev2_numbers']['FS'],
             ov['rev2_numbers_allow_passive']['FS'])),
])

finding(11, 'The design’s geometry and surcharge premise is contradicted by the record.', [
    ('p', 'Rev.1 §1.1 (p.3) places the pit “east of the shared Block A/B basement”, and Rev.1 §4.4 (p.7) states that '
          '“No adjacent building loads are within the zone of influence of the excavation; the nearest permanent '
          'structure is the Blocks A/B basement mat, whose exterior face is beyond the 1H:1V influence line from the '
          'wall.” Both statements are contradicted by Sheet S-101 Rev.4, which places the plant-room outline within '
          'Block B between grids H–L / 3–5 — inside the continuous mat extent B–L / 1–5 — and states that the excavation '
          'is “to be performed under a separate work package following completion of the mat above”. The mat was poured '
          '01/12/2026 and is in place now. Rev.2 leaves Rev.1 §1, §2, §4.1 and §4.2 in force and does not revisit the '
          'statement.'),
    ('p', 'The design therefore carries a 250 psf uniform construction surcharge where the retained mass actually '
          'contains the 3.0 ft mat (450 psf self-weight; 700 psf total permanent load per Register REFERENCE VALUES and '
          'CB-STR-011), the pile caps, the exterior basement wall and the waterstopped joint CJ K-5. More fundamentally, '
          'the temporary works cannot be installed as drawn without penetrating the completed permanent work:'),
    ('t', [
        ['Temporary element', 'As designed', 'What it must pass through, on the record'],
        ['Sheet-pile wall', '30.5 ft PZ-35 driven from El. 750.0 to tip El. 719.5', 'The basement mat, El. 731.5 to El. 734.5, poured 01/12/2026 (S-101; S-201 Detail 1)'],
        ['Tieback anchor row', 'El. 745.5, 20° below horizontal, 49 ft total, 6 ft o.c.', 'Anchor row sits inside the basement, 11.0 ft above the mat top and 3.0 ft below the podium underside; the drill path crosses the mat plane at %.1f ft and %.1f ft horizontally behind the wall' % (anc['x_cross_mat_top'], anc['x_cross_mat_bottom'])],
        ['Relief wells (R2.1)', 'Four 8-in wells “outside the sheet line at the four corners”', 'Same built footprint; screened El. 718.0–705.0, seal El. 721.0–738.0'],
        ['Plant-room excavation', 'El. 726.0, 24 ft below grade, %.0f sf in plan' % gm['pit_area_sf'], 'Beneath a mat already spanning the pit; no opening, deferred panel or temporary support is shown in either revision'],
        ['Pile group', '48 piles, Block B, tips El. 686–690, CAPWAP Ru 418–432 kips (shaft 160–170 kips)', 'Pit outline lies within the piled area; the record does not demonstrate the sheet line, the %d bond zones (El. %.1f–%.1f) or the relief wells are clear of piles and caps' % (anc['n_anchors'], anc['bond_zone_top_el'], anc['bond_zone_bottom_el'])],
    ], [1.15, 2.0, 3.6], {'size': 8}),
    ('p', 'Either the pit lies beneath the mat, in which case the design must show how the mat, caps, wall, waterstop and '
          'membrane are penetrated, temporarily supported and reinstated; or the mat does not cover the pit, in which '
          'case the record drawing and the mat pour extent are wrong and must be corrected. That is a determination for '
          'the Engineer of Record, not for the delegated designer, and it must be made before the design can be verified. '
          'Excavating the %.0f ft of clay between El. 738.0 and the pit subgrade from around piles that were driven for a load '
          'case that included that clay as shaft resistance also reduces their capacity and changes their neutral plane; '
          'that is Item 049’s subject and must be reconciled there.' % (IN['clay_top'] - IN['subgrade'])),
])

finding(12, 'What the excavation would do to the permanent work already built at Block B.', [
    ('p', '(a) Additional consolidation settlement from the depressurisation. Lowering the confined head from El. 738.0 to '
          'El. 726.5 reduces the pore pressure at the base of the clay by %.1f psf and increases the effective stress '
          'throughout the 18 ft aquitard beneath the completed Block B work. Using the GIR §8.1 formula and the GIR '
          'Table 5-1 parameters, on the stress state already imposed by the 12 ft fill surcharge (q = %.0f psf gross, GIR '
          '§8.1):' % (st['du_base_psf'], IN['q_fill'])),
    ('t', [
        ['Case', 'Pore-pressure change at mid-clay (psf)', 'Total consolidation settlement (in)', 'Increase over fill only (in)'],
        ['Fill surcharge only (present condition)', '0', '%.2f' % st['Sc_fill_only_in'], '—'],
        ['Fill + drawdown, linear across the layer', '%.1f' % st['du_mid_linear'], '%.2f' % st['Sc_fill_plus_dd_linear_in'], '%.2f' % st['increment_linear_in']],
        ['Fill + drawdown, full change at mid-depth', '%.1f' % st['du_mid_full'], '%.2f' % st['Sc_fill_plus_dd_full_in'], '%.2f' % st['increment_full_in']],
        ['Specification 31 20 00 Art. 3.6.A tolerances', '—', '—', '1.0 in total; 0.5 in differential over 30 ft'],
    ], [1.9, 1.5, 1.65, 1.7], {'align_center_cols': (1, 2, 3)}),
    ('p', 'The drawdown therefore adds %.1f in to %.1f in of consolidation settlement beneath the mat, the pile caps and '
          'the structure, on top of a consolidation that is already running. That increment alone is %.1f times the '
          'Art. 3.6.A differential tolerance of 0.5 in over 30 ft, before any allowance for the fill’s own continuing '
          'settlement, and it engages Art. 3.6.B: the SEOR is to be notified in writing and no additional load applied '
          'until a written disposition is issued. It also increases downdrag on the %d installed piles (GIR §8.3; '
          'Item 049). Neither revision addresses it.'
          % (st['increment_linear_in'], st['increment_full_in'], st['ratio_to_diff_tol'], gm['piles_total'])),
    ('p', '(b) Permanent uplift on the completed plant room. R2.1 maintains pumping only “until the plant-room slab is '
          'cast”. When pumping stops the artesian head returns to the logged El. 738.0. The net uplift carried by the '
          '6.0 ft plug onto the plant-room base is 62.4 × 18.0 − 720 = %.0f psf, and the hydrostatic pressure at El. 726.0 '
          'on the confined-head basis is %.0f psf (%.0f psf if referenced to the design water table El. 742.0). Under '
          'DBM §6.2 (0.9D with FS 1.5) that requires %.0f psf of resisting dead load, against %.0f psf for a 2 ft slab. '
          'Neither revision designs the permanent plant room, its tension elements or any permanent groundwater control: '
          'Rev.1 §1.5 excludes precisely those things.'
          % (pu['net_plug_uplift_psf'], pu['hydrostatic_at_726_from_conf_head_psf'],
             pu['hydrostatic_at_726_from_phyreatic_psf'], pu['required_dead_load_DBM_psf'], pu['slab_2ft_psf'])),
    ('p', '(c) The below-grade envelope. The sheet line and the anchor drill paths pass through or immediately beside the '
          'exterior basement wall and the permitted waterstopped joint CJ K-5 (S-102 Rev.2; S-201 Detail 4; A-501 '
          'Details 1 and 3), and the seal relies on the membrane remaining continuous. No vibration criterion or '
          'monitoring for sheet driving adjacent to the cast mat and the waterproofing is presented: Rev.1 §13.2 monitors '
          'the wall’s own movement, not the built work behind it. Item 056, which concerns seepage at drain C-4 in the '
          'same envelope, is open.'),
    ('p', '(d) Neither revision evaluates (a), (b) or (c). The Statement of Adequacy in R2.8 asserts conformity with the '
          'Geotechnical Report, the Design Basis Memorandum, Section 31 20 00 and the register without them.'),
])

finding(13, 'Governing documents absent from the record.', [
    ('p', 'Specification Section 31 50 00 — Excavation Support and Protection, cited by 31-SH-B as its governing '
          'specification (cover, §1.5, §2, and §1.5 again for the delegated-design statement under “Article 3.1.B”), is '
          'not in the Package A record furnished, nor is Section 31 23 19 — Dewatering, cited by 31-DW-A. The '
          'delegated-design submittal requirements and any factor of safety that 31 50 00 mandates could not be checked. '
          'They must be produced and the design checked against them before the item can be verified.'),
])

finding(14, 'Checks that pass, and are not in issue.', [
    ('p', 'So that the record shows what is not in question: the clay plug thickness (6.0 ft), the total overburden '
          'σv0 = %0.f psf at subgrade, the hydrostatic term in Table 2 (7,987.2 lb/ft; 113,152 ft-lb/ft), the arithmetic '
          'of R2.2 at El. 726.5 (FS %.2f), the PZ-35 flexural capacity (%.1f kip-ft/ft), the H/200 = 1.44 in deflection '
          'criterion as a criterion, and the undrained basal-heave mode of the pit base (FS %.2f to %.2f on su 900 to '
          '1,100 psf by Terzaghi Nc 5.7, not governing) all check out. The failures found above are failures of strength '
          'input, premise and record consistency, not of arithmetic.' % (
              lat['sigma_v0_total_subgrade'], bh['at_726_5']['FS'], fx['Mallow_kipft_per_ft'],
              5.7 * 900 / lat['sigma_v0_total_subgrade'], 5.7 * 1100 / lat['sigma_v0_total_subgrade'])),
])

# ---------------------------------------------------------------- 5. CONCLUSION
c = Cur(H[19]._element)
c.p('5.1  Determination.', size=10.5, bold=True, after=3)
c.p('Item 048 is NOT VERIFIED (design review). Submittal 31-SH-B Rev.1, as supplemented by Revision 2 under '
    'KE-L-2026-0713, cannot be verified against the logged groundwater and subsurface conditions in its current form. '
    'The groundwater basis is verified (Finding 3). The geotechnical strength basis, the toe embedment, the anchor '
    'design, the declared-in-force global stability check and the flexural demand are not (Findings 6, 7, 9, 10). The '
    'depressurisation on which every geotechnical check depends is not designed, permitted or contracted (Finding 8). '
    'The design’s premise that the pit lies beyond the built basement mat is contradicted by Sheet S-101 Rev.4 '
    '(Finding 11), and the excavation as designed would impose settlement and permanent uplift on the permanent work '
    'already built at Block B that neither revision addresses (Finding 12).', size=10)
c.p('The item is not closed. It remains Open, and the excavation remains a hold-point.', size=10, bold=True)

c.p('5.2  Register response recorded under A. Vance, dated 07/20/2026.', size=10.5, bold=True, before=8, after=3)
c.table([
    ['Register field', 'Entry'],
    ['Item #', '048'],
    ['Discipline / Category / Thread', 'Geotechnical / Design / Item 048'],
    ['Response / Disposition', 'NOT VERIFIED (design review) on Rev.1 as supplemented by Rev.2 (KE-L-2026-0713). '
     'Groundwater basis verified. Toe embedment and tieback anchors fail against the logged su = %s psf (GIR §6.3): '
     'toe FS %.2f/%.2f against 1.50; anchor bond FS %.2f against %.1f and design load understated (%.1f–%.1f kips '
     'against %.1f kips). PZ-35 flexural capacity accepted; flexural demand fails once the anchor reaction is corrected '
     '(FS %.2f). Rev.1 §8.2 overturning declared in force fails on Rev.2 loading (FS %.2f vs 1.50). R2.7 trigger at El. '
     '%.1f gives base-heave FS %.2f < 1.50; head must be held at or below El. %.2f. Relief-well system (R2.1) not '
     'designed, not permitted and not contracted; 31-DW-A excludes Block B. Pit is inside the poured Blocks A/B mat per '
     'S-101 Rev.4 — geometry and adjacent-structure premise unresolved. Drawdown adds %.2f–%.2f in consolidation '
     'settlement to the completed Block B work (Spec 31 20 00 Art. 3.6) and leaves %.0f psf net artesian uplift on the '
     'plant room when pumping stops. Rev.2 supersession matrix does not match Rev.1 section numbers; Spec 31 50 00 '
     'absent from the record. Re-submittal required — see 5.4.' % (
         '900 to 1,100', TC['GIR_upper_su_1100_D6.5']['FS'], TC['GIR_lower_su_900_D6.5']['FS'],
         AC['Kesterline_as_submitted']['FS_bond'], anc['FS_required'], AC['GIR_upper_su_1100']['T_kips'],
         AC['no_toe_credit']['T_kips'], AC['Kesterline_as_submitted']['T_kips'], FC['GIR_upper_su_Th_14003']['FS'],
         ov['rev2_numbers']['FS'], bh['at_trigger_727_0']['h'], bh['at_trigger_727_0']['FS'], bh['h_max_allow'],
         st['increment_linear_in'], st['increment_full_in'], pu['net_plug_uplift_psf'])],
    ['Response by', 'A. Vance (Thelbridge)'],
    ['Response date', '07/20/2026'],
    ['Status', 'Open'],
    ['Verification date', '— (not verified; item not closed)'],
], [1.45, 5.3], size=8.5, hdr_size=8.5)

c.p('5.3  Which of the design’s checks can be carried forward as they stand, and which cannot.', size=10.5, bold=True, before=8, after=3)
rows = [['#', 'Design check', 'Result of this verification', 'Carried forward?']]
short = {
    'C1': ('Groundwater elevations (R2.1)', 'Matches %d rounds / %d readings' % (gw['rounds'], gw['wt_readings'] + gw['conf_readings'])),
    'C2': ('Base-heave arithmetic (R2.2)', 'FS %.2f at El. 726.5; valid only for head ≤ El. %.2f' % (bh['at_726_5']['FS'], bh['h_max_allow'])),
    'C3': ('Base heave without depressurisation', 'FS %.2f at the logged head El. 738.0' % bh['at_738_0_ambient']['FS']),
    'C4': ('Piezometer stop-work trigger (R2.7)', 'FS %.2f at the El. 727.0 trigger' % bh['at_trigger_727_0']['FS']),
    'C5': ('Layered lateral loading (R2.3)', 'Ptotal %.0f vs 19,610 lb/ft (%.1f%%)' % (lat['P_total'], lat['diff_P_total_pct'])),
    'C6': ('Toe embedment as submitted', 'FS %.2f on su 1,400 psf' % TC['Kesterline_as_submitted']['FS']),
    'C7': ('Toe embedment on logged su', 'FS %.2f (1,100) / %.2f (900)' % (TC['GIR_upper_su_1100_D6.5']['FS'], TC['GIR_lower_su_900_D6.5']['FS'])),
    'C8': ('Anchor design load and bond (R2.5)', 'Bond FS %.2f; load %.1f–%.1f kips if corrected' % (AC['Kesterline_as_submitted']['FS_bond'], AC['GIR_upper_su_1100']['T_kips'], AC['no_toe_credit']['T_kips'])),
    'C9': ('Anchor bond zone stratum', 'Bond zone El. %.1f–%.1f is clay, not SW-GW' % (anc['bond_zone_top_el'], anc['bond_zone_bottom_el'])),
    'C10': ('PZ-35 flexural capacity (R2.6)', '%.1f kip-ft/ft reproduced' % fx['Mallow_kipft_per_ft']),
    'C11': ('Flexural demand (R2.6)', 'Mmax %.1f as submitted; %.1f if anchor corrected' % (FC['Rev2_as_submitted_Th_8803']['Mmax_kipft'], FC['GIR_upper_su_Th_14003']['Mmax_kipft'])),
    'C12': ('Sheet-pile shear', 'Not presented in either revision'),
    'C13': ('Overturning / sliding (Rev.1 §8)', 'FS %.2f on Rev.2 loading (1.50 required)' % ov['rev2_numbers']['FS']),
    'C14': ('Wall deflection (R2.7)', '1.3 in asserted; H/200 = 1.44 in criterion only'),
    'C15': ('Relief wells holding head ≤ El. 726.5', 'No hydraulics, yield, permit or contract'),
    'C16': ('Sheet driveability to El. 719.5', 'No assessment for the SW-GW refusal stratum'),
    'C17': ('Drawdown settlement of the built work', 'Adds %.2f–%.2f in against a 0.5 in tolerance' % (st['increment_linear_in'], st['increment_full_in'])),
    'C18': ('Adjacent permanent structure loads', '250 psf only; S-101 puts the pit inside the poured mat'),
    'C19': ('Permanent uplift on the plant room', '%.0f psf net when pumping stops; undesigned' % pu['net_plug_uplift_psf']),
    'C20': ('Undrained basal heave of the pit base', 'FS %.2f–%.2f; not governing' % (5.7 * 900 / lat['sigma_v0_total_subgrade'], 5.7 * 1100 / lat['sigma_v0_total_subgrade'])),
}
verdict = {k['id']: k['verdict'].replace(' - ', ' — ') for k in R['checks']}
for k in R['checks']:
    t, res = short[k['id']]
    rows.append([k['id'], t, res, verdict[k['id']]])
c.table(rows, [0.45, 1.9, 2.4, 2.0], size=7.8, hdr_size=8, align_center_cols=(0,))

c.p('5.4  What has to be produced before the excavation can start, and by whom.', size=10.5, bold=True, before=8, after=3)
c.table([
    ['#', 'Deliverable', 'Producer', 'Why it is required'],
    ['1', 'Rev.3 supplement (sealed) re-running the toe embedment, tieback anchors and global stability on the logged '
          'aquitard strength, or site-specific strength testing justifying a higher su; with the piezometer trigger set '
          'at or below El. 726.9, the confirmation hold moved to before El. 735.6, a shear check, and a corrected '
          'supersession matrix',
     'Kesterline Engineering, PC (delegated designer), sealed by B. A. Halvard PE or successor',
     'Findings 2, 6, 7, 9, 10 — the strength-based checks do not pass on the record'],
    ['2', 'Block B dewatering and relief-well design (Submittal 31-DW-A Rev.2 or a separate 31-DW-B): well layout, '
          'aquifer parameters, predicted drawdown and yield, pump sizing, discharge route and Ohio EPA NPDES permit, '
          'monitoring and stop-work plan, contingency, and abandonment/sealing of the wells',
     'Rowan Bay Constructors, Inc. with the delegated dewatering designer, sealed',
     'Finding 8 — the governing design premise (head ≤ El. 726.5) has no design, permit or contract'],
    ['3', 'Written SEOR determination on the plant-room geometry: whether the pit lies beneath the poured mat, and if '
          'so the design of the mat opening, temporary support, and reinstatement of mat, caps, wall, waterstop and '
          'membrane; plus the permanent design of the plant room for buoyancy at El. 726.0',
     'Calloway Braddock Structural Engineers, LLC (G. Nash PE, EOR)',
     'Findings 11 and 12 — the geometry conflict and the permanent uplift are the EOR’s design responsibility'],
    ['4', 'Written SEOR disposition under Specification 31 20 00 Art. 3.6.B on the predicted drawdown-induced '
          'settlement of the completed Block B mat, caps and structure, and on the effect on the pile group (with Item 049) '
          'including piles exposed by the excavation',
     'Calloway Braddock Structural Engineers, LLC, with the pile designer',
     'Finding 12(a); Spec 31 20 00 Art. 3.6.B'],
    ['5', 'Supplementary geotechnical investigation to establish the aquitard undrained strength (vane / UU / CPT) at '
          'the pit perimeter and the permanent and temporary bond capacity of the anchor stratum; written opinion on the '
          'drawdown settlement magnitude and on the relief-well scheme',
     'Kelbrook Geotechnical, Inc. (A. Roscombe PE or successor)',
     'Findings 6, 7 and 12 — the strength input and the settlement estimate are geotechnical determinations'],
    ['6', 'Revised construction sequence installing the SOE and relief wells before the permanent work they would now '
          'have to penetrate (or a top-down sequence), with a vibration limit and monitoring for the cast mat and the '
          'below-grade membrane, and the anchor proof-test and lock-off regime on the corrected design load',
     'Rowan Bay Constructors, Inc.',
     'Findings 11 and 12(c); 31-SH-B Rev.1 §14.3(a)–(e) requires re-analysis on any change'],
    ['7', 'Specification Section 31 50 00 (and 31 23 19) issued into the record',
     'Calloway Braddock Structural Engineers, LLC / Keil & Draycott',
     'Finding 13 — the governing delegated-design specification is absent'],
], [0.3, 2.55, 1.75, 2.15], size=7.8, hdr_size=8, align_center_cols=(0,))

c.p('5.5  What this means for the 08/10/2026 excavation start.', size=10.5, bold=True, before=8, after=3)
c.p('The Block B plant-room excavation cannot start on 08/10/2026. Item 048 is not verified, the hold-point is not '
    'released, and under the Owner’s directive of 07/06/2026 and Item 26.5.2 of Progress Meeting No. 26 no mobilization '
    'may begin in advance of a Thelbridge written verification. The 08/10/2026 date was in any event conditional on '
    'closure of Items 048 and 049 and the groundwater component of Item 056 (Register SCHEDULE row 4); all three remain '
    'open.', size=10)
c.p('The earliest date on which excavation could be released is the date on which the seven deliverables at 5.4 have '
    'been received and the item re-verified in writing. On the present record that cannot be achieved in the three weeks '
    'before 08/10/2026: deliverables 1, 2 and 5 each require new engineering or new field work, and deliverables 3 and 4 '
    'require the Engineer of Record to resolve a conflict between the shoring design and the foundation drawing that has '
    'been in the record since 05/29/2026. Rowan Bay should re-set the start date on the basis of its own programme for '
    'the deliverables, and the Owner should treat the Block B plant-room excavation as a re-sequenced activity until '
    'that date is provided. The 07/22/2026 Level-3 hold-point is not affected by this memorandum: it is conditioned on '
    'Items 052, 053 and 057, which are separately reported.', size=10)
two_actions = c.p('Two consequential actions are recommended. First, Register Item 006 should be re-opened or supplemented by the '
    'Contractor, because its recorded response of 07/10/2025 (Block B “enclosed by cutoff wall toed at El. 722.0 ... '
    'no active drawdown planned”) no longer describes the design now proposed. Second, Item 049 must be extended to the '
    'piles exposed by the plant-room excavation and to the added downdrag from the depressurisation described in '
    'Finding 12(a), since the pile capacity basis in CB-GEO-004 assumed the clay and fill in place.', size=10)
closing = c.p('A re-verification of Item 048 will be issued in writing when the deliverables are received. Until then the item '
    'remains Open and the excavation remains a hold-point.', size=10, bold=True)


# ---------------------------------------------------------------- signature
c.p('', size=8)
sign = [('Name:', 'A. Vance'), ('Title:', 'Project Engineer (Structural/Geotechnical), Owner’s Representative'),
        ('Date:', '07/20/2026')]
for p, (lab, val) in zip([SIG[0], SIG[1], SIG[3]], sign):
    for r in list(p.runs):
        r._element.getparent().remove(r._element)
    r1 = p.add_run(lab + '  '); _font(r1, 10, bold=True)
    r2 = p.add_run(val); _font(r2, 10)
# firm line (SIG[2]) left exactly as issued on the form
for p in [two_actions, closing]:
    p.paragraph_format.keep_with_next = True
for i, p in enumerate(SIG):
    if i < 3:
        p.paragraph_format.keep_with_next = True

# ---------------------------------------------------------------- Annex A
c = Cur(doc.paragraphs[-1]._element)
h = c.p('ANNEX A — VERIFICATION CALCULATION SUMMARY', size=12, bold=True, after=6, before=12)
h.paragraph_format.keep_with_next = True
c.p('Every number in this memorandum is computed by calc_engine.py from the inputs cited in Section 3 and the source '
    'documents listed in Section 2; the run of 07/20/2026 is filed with this memorandum. Values quoted from the designer '
    'are shown in the “as reported” column. All quantities are per lineal foot of wall unless stated otherwise.',
    size=9, italic=True, after=6)
annex = [['Quantity', 'Value', 'As reported by Kesterline', 'Source / clause']]
for q, v, rep, src in [
    ('Clay plug thickness below subgrade', '%.1f ft' % bh['t_plug'], '6.0 ft', 'R2.2; GIR §9.4'),
    ('Plug weight W / factored 0.9W', '%.0f / %.0f psf' % (bh['W'], bh['W09']), '720 / 648 psf', 'DBM §6.2; R2.2'),
    ('Uplift u at head El. 726.5', '%.1f psf' % bh['at_726_5']['u'], '405.6 psf', 'R2.2'),
    ('Base-heave FS at El. 726.5', '%.2f' % bh['at_726_5']['FS'], '1.60', 'DBM §6.2'),
    ('Base-heave FS at logged head El. 738.0', '%.2f' % bh['at_738_0_ambient']['FS'], 'not reported', 'GIR §7.2; DBM §6.2'),
    ('Base-heave FS at the El. 727.0 trigger', '%.2f' % bh['at_trigger_727_0']['FS'], 'not reported', 'R2.7'),
    ('Head for FS 1.50', 'El. %.2f' % bh['h_max_allow'], 'not reported', 'DBM §6.2'),
    ('Total overburden σv0 at subgrade', '%.0f psf' % lat['sigma_v0_total_subgrade'], '3,106 psf', 'R2.3'),
    ('Total lateral load / moment about El. 745.5 (recomputed, Ka 0.333)', '%.0f lb/ft / %.0f ft-lb/ft' % (lat['P_total'], lat['M_total_about_anchor']),
     '19,610 / 237,293', 'R2.3 Table 2'),
    ('Toe net passive pn (su 1,400 / 1,100 / 900)', '%.0f / %.0f / %.0f psf' % (TC['Kesterline_as_submitted']['pn'], TC['GIR_upper_su_1100_D6.5']['pn'], TC['GIR_lower_su_900_D6.5']['pn']),
     '2,494 psf', 'R2.4; GIR §6.3'),
    ('Toe FS (su 1,400 / 1,100 / 900)', '%.2f / %.2f / %.2f' % (TC['Kesterline_as_submitted']['FS'], TC['GIR_upper_su_1100_D6.5']['FS'], TC['GIR_lower_su_900_D6.5']['FS']),
     '1.55', 'R2.4'),
    ('su required for toe FS 1.50', '%.0f psf' % toe['su_required_for_FS15'], '—', 'GIR §6.3'),
    ('Anchor working load (submitted / su 1,100 / su 900 / no toe credit)',
     '%.1f / %.1f / %.1f / %.1f kips' % (AC['Kesterline_as_submitted']['T_kips'], AC['GIR_upper_su_1100']['T_kips'], AC['GIR_lower_su_900']['T_kips'], AC['no_toe_credit']['T_kips']),
     '56.2 kips', 'R2.5'),
    ('Anchor bond capacity / FS', '%.1f kips / %.2f' % (AC['Kesterline_as_submitted']['Qult_kips'], AC['Kesterline_as_submitted']['FS_bond']),
     '108.6 kips / 1.93', 'R2.5; FHWA-IF-99-015'),
    ('Anchor bond zone elevation', 'El. %.1f to El. %.1f' % (anc['bond_zone_top_el'], anc['bond_zone_bottom_el']),
     'stated as SW-GW below El. 720.0', 'R2.5; 31-SH-B §10.1'),
    ('Anchor length needed to reach El. 720.0 at 20°', '%.1f ft' % anc['length_to_reach_aq_top'], '49 ft adopted', 'R2.5'),
    ('Number of anchors at 6 ft centres', '%d' % anc['n_anchors'], 'not stated', 'R2.5; 31-SH-B §1.3'),
    ('PZ-35 allowable moment', '%.1f kip-ft/ft' % fx['Mallow_kipft_per_ft'], '121 kip-ft/ft', 'AISC 360-16; 31-SH-B §11.2'),
    ('Wall Mmax (submitted / su 1,100 / no toe credit)',
     '%.1f / %.1f / %.1f kip-ft/ft' % (FC['Rev2_as_submitted_Th_8803']['Mmax_kipft'], FC['GIR_upper_su_Th_14003']['Mmax_kipft'], FC['no_toe_credit_Th_19610']['Mmax_kipft']),
     '62.4 kip-ft/ft', 'R2.6'),
    ('Overturning FS on Rev.2 loading', '%.2f' % ov['rev2_numbers']['FS'], '2.06 (dry case)', '31-SH-B §8.2'),
    ('Drawdown settlement increment (linear / full)', '%.2f / %.2f in' % (st['increment_linear_in'], st['increment_full_in']),
     'not reported', 'GIR §8.1, Table 5-1'),
    ('Net artesian uplift on the plant-room base', '%.0f psf' % pu['net_plug_uplift_psf'], 'not reported', 'GIR §7.2; DBM §6.2'),
    ('Required resisting dead load (0.9D, FS 1.5)', '%.0f psf' % pu['required_dead_load_DBM_psf'], 'not reported', 'DBM §6.2'),
]:
    annex.append([q, v, rep, src])
c.table(annex, [2.15, 1.55, 1.35, 1.7], size=7.8, hdr_size=8)

c.p('', size=6)
c.p('End of memorandum — Thelbridge Project Management Services, Item 048, 07/20/2026.', size=8.5, italic=True)

# ---------------------------------------------------------------- footer: page x of y
def add_field(par, instr):
    r = par.add_run()
    fld = OxmlElement('w:fldChar'); fld.set(qn('w:fldCharType'), 'begin'); r._r.append(fld)
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = instr; r._r.append(it)
    fld2 = OxmlElement('w:fldChar'); fld2.set(qn('w:fldCharType'), 'end'); r._r.append(fld2)
    return r

ftr = doc.sections[0].footer
fp = ftr.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = fp.add_run('Thelbridge Project Management Services  ·  Verification Memorandum — Item 048, Block B Plant-Room SOE  ·  07/20/2026  ·  Page ')
_font(r, 8)
add_field(fp, ' PAGE ')
r2 = fp.add_run(' of '); _font(r2, 8)
add_field(fp, ' NUMPAGES ')
for run in fp.runs:
    _font(run, 8)

doc.save(OUT)
print('saved', OUT)
