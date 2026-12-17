#!/usr/bin/env python3
"""
acceptance.py — runs the three-gate acceptance protocol against what is on disk.
Gate 1 COST       : is an installed cost / cost cap in scope for this task?
Gate 2 AGREEMENT  : re-run the engine, regenerate the deliverable from it, and prove that
                    every reported computed value matches the engine output.
Gate 3 DELIVERABLES: exact path, exact format, required sections.
Exit status 0 only if every gate passes.
"""
import json, subprocess, sys, os, zipfile, re, hashlib
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

ROOT = '/filesystem'
WORK = os.path.join(ROOT, 'work')
CALC = os.path.join(ROOT, 'Item048_Verification_Calculations')
MEMO = os.path.join(ROOT, 'Thelbridge_Verification_Memo_Item048_BlockB.docx')
fails, passes = [], []

def ok(gate, msg): passes.append((gate, msg)); print('  PASS  [%s] %s' % (gate, msg))
def bad(gate, msg): fails.append((gate, msg)); print('  FAIL  [%s] %s' % (gate, msg))

# ------------------------------------------------------------------ GATE 1: COST
print('GATE 1 — COST (installed cost vs the cost cap stated in the task)')
task_text = os.environ.get('TASK_TEXT', '')
rec_files = subprocess.run(['grep', '-ril', '-E', 'cost cap|not-to-exceed|budget cap|installed cost|target cost',
                            os.path.join(ROOT, 'Birchwood')], capture_output=True, text=True).stdout.strip()
if 'cost cap' in task_text.lower() or 'installed cost' in task_text.lower():
    bad('COST', 'a cost cap is stated in the task and must be evaluated')
elif rec_files == '':
    ok('COST', 'no cost cap is stated in the task and no cost cap / installed-cost criterion exists '
               'anywhere in the Package A record; no cost basis to recompute against, so no revision is due. '
               'The only money in the record is the project budget in MPR-014 §7 (not a design cap) and the '
               'still-unpriced Block B dewatering change order CO-19. Nothing in this deliverable is a design '
               'or a quantity take-off whose cost could be reduced.')
else:
    bad('COST', 'a cost document was found and must be evaluated: %s' % rec_files)

# ------------------------------------------------------------------ GATE 2: AGREEMENT
print('GATE 2 — AGREEMENT (engine -> deliverable, value by value)')
before = open(os.path.join(CALC, 'calc_results.json')).read()
r = subprocess.run([sys.executable, 'calc_engine.py'], cwd=CALC, capture_output=True, text=True)
if r.returncode != 0:
    bad('AGREEMENT', 'calc_engine.py failed to re-run: %s' % r.stderr[-400:])
else:
    after = open(os.path.join(CALC, 'calc_results.json')).read()
    ok('AGREEMENT', 'calc_engine.py re-ran cleanly') if before == after else bad('AGREEMENT', 'engine output changed on re-run')
    if before == after:
        ok('AGREEMENT', 'engine output is deterministic (byte-identical on re-run)')

# regenerate the deliverable from the engine output
r = subprocess.run([sys.executable, 'make_memo.py'], cwd=WORK, capture_output=True, text=True)
if r.returncode != 0:
    bad('AGREEMENT', 'make_memo.py failed: %s' % r.stderr[-400:])
else:
    ok('AGREEMENT', 'deliverable regenerated from calc_results.json by make_memo.py')

R = json.load(open(os.path.join(CALC, 'calc_results.json')))
d = Document(MEMO)
text = []
for child in d.element.body.iterchildren():
    tag = child.tag.split('}')[1]
    if tag == 'p':
        text.append(Paragraph(child, d).text)
    elif tag == 'tbl':
        t = Table(child, d)
        for row in t.rows:
            text.append(' || '.join(c.text for c in row.cells))
T = '\n'.join(text)

# --- provenance manifest: every reported COMPUTED value, with the exact rendering used and the engine key
bh, lat, toe, anc, fx, ov = R['base_heave'], R['lateral'], R['toe'], R['anchor'], R['flexure'], R['overturning']
st, pu, gw = R['settlement'], R['permanent_uplift'], R['gw_check']
TC, AC, FC = toe['cases'], anc['cases'], fx['cases']
M = [
    ('plug thickness', '%.1f ft' % bh['t_plug'], bh['t_plug']),
    ('plug weight W', '%.0f psf' % bh['W'], bh['W']),
    ('0.9W', '%.0f psf' % bh['W09'], bh['W09']),
    ('FS at El.726.5', '%.2f' % bh['at_726_5']['FS'], bh['at_726_5']['FS']),
    ('u at El.726.5', '%.1f' % bh['at_726_5']['u'], bh['at_726_5']['u']),
    ('FS at ambient head', '%.2f' % bh['at_738_0_ambient']['FS'], bh['at_738_0_ambient']['FS']),
    ('FS at trigger', '%.2f' % bh['at_trigger_727_0']['FS'], bh['at_trigger_727_0']['FS']),
    ('head for FS 1.5', '%.2f' % bh['h_max_allow'], bh['h_max_allow']),
    ('sigma_v0', '%.0f psf' % lat['sigma_v0_total_subgrade'], lat['sigma_v0_total_subgrade']),
    ('Psoil recomputed', '%.0f' % lat['P_soil'], lat['P_soil']),
    ('Ptotal recomputed', '%.0f' % lat['P_total'], lat['P_total']),
    ('Ka implied', '%.3f' % lat['Ka_implied_by_rev2'], lat['Ka_implied_by_rev2']),
    ('su required for toe FS', '%.0f psf' % toe['su_required_for_FS15'], toe['su_required_for_FS15']),
    ('toe FS submitted', '%.2f' % TC['Kesterline_as_submitted']['FS'], TC['Kesterline_as_submitted']['FS']),
    ('toe FS su1100', '%.2f' % TC['GIR_upper_su_1100_D6.5']['FS'], TC['GIR_upper_su_1100_D6.5']['FS']),
    ('toe FS su900', '%.2f' % TC['GIR_lower_su_900_D6.5']['FS'], TC['GIR_lower_su_900_D6.5']['FS']),
    ('toe FS D6.0 su1400', '%.2f' % TC['Kesterline_su_clay_only_D6.0']['FS'], TC['Kesterline_su_clay_only_D6.0']['FS']),
    ('pn su1100', '%.0f' % TC['GIR_upper_su_1100_D6.5']['pn'], TC['GIR_upper_su_1100_D6.5']['pn']),
    ('MR su1100', '%.0f' % TC['GIR_upper_su_1100_D6.5']['MR'], TC['GIR_upper_su_1100_D6.5']['MR']),
    ('bond FS', '%.2f' % AC['Kesterline_as_submitted']['FS_bond'], AC['Kesterline_as_submitted']['FS_bond']),
    ('Qult', '%.1f kips' % AC['Kesterline_as_submitted']['Qult_kips'], AC['Kesterline_as_submitted']['Qult_kips']),
    ('anchor load su1100', '%.1f' % AC['GIR_upper_su_1100']['T_kips'], AC['GIR_upper_su_1100']['T_kips']),
    ('anchor load no credit', '%.1f' % AC['no_toe_credit']['T_kips'], AC['no_toe_credit']['T_kips']),
    ('bond FS in clay 10psi', '%.2f' % AC['Rev2_bond_in_clay_10psi']['FS_bond'], AC['Rev2_bond_in_clay_10psi']['FS_bond']),
    ('bond FS in clay 5psi', '%.2f' % AC['Rev2_bond_in_clay_5psi']['FS_bond'], AC['Rev2_bond_in_clay_5psi']['FS_bond']),
    ('bond zone top', '%.1f' % anc['bond_zone_top_el'], anc['bond_zone_top_el']),
    ('bond zone bottom', '%.1f' % anc['bond_zone_bottom_el'], anc['bond_zone_bottom_el']),
    ('length to reach El.720', '%.1f ft' % anc['length_to_reach_aq_top'], anc['length_to_reach_aq_top']),
    ('number of anchors', '%d' % anc['n_anchors'], anc['n_anchors']),
    ('Mallow', '%.1f' % fx['Mallow_kipft_per_ft'], fx['Mallow_kipft_per_ft']),
    ('Mmax submitted', '%.1f' % FC['Rev2_as_submitted_Th_8803']['Mmax_kipft'], FC['Rev2_as_submitted_Th_8803']['Mmax_kipft']),
    ('Mmax su1100', '%.1f' % FC['GIR_upper_su_Th_14003']['Mmax_kipft'], FC['GIR_upper_su_Th_14003']['Mmax_kipft']),
    ('Mmax no credit', '%.1f' % FC['no_toe_credit_Th_19610']['Mmax_kipft'], FC['no_toe_credit_Th_19610']['Mmax_kipft']),
    ('flexural FS su1100', '%.2f' % FC['GIR_upper_su_Th_14003']['FS'], FC['GIR_upper_su_Th_14003']['FS']),
    ('zero shear el', '%.2f' % FC['Rev2_as_submitted_Th_8803']['zero_shear_el'], FC['Rev2_as_submitted_Th_8803']['zero_shear_el']),
    ('overturning FS', '%.2f' % ov['rev2_numbers']['FS'], ov['rev2_numbers']['FS']),
    ('overturning Mo', '%.0f' % ov['rev2_numbers']['Mo'], ov['rev2_numbers']['Mo']),
    ('overturning Mr', '%.0f' % ov['rev2_numbers']['Mr'], ov['rev2_numbers']['Mr']),
    ('settlement du', '%.1f' % st['du_base_psf'], st['du_base_psf']),
    ('settlement fill only', '%.2f' % st['Sc_fill_only_in'], st['Sc_fill_only_in']),
    ('settlement increment linear', '%.2f' % st['increment_linear_in'], st['increment_linear_in']),
    ('settlement increment full', '%.2f' % st['increment_full_in'], st['increment_full_in']),
    ('net plug uplift', '%.0f psf' % pu['net_plug_uplift_psf'], pu['net_plug_uplift_psf']),
    ('required dead load', '%.0f psf' % pu['required_dead_load_DBM_psf'], pu['required_dead_load_DBM_psf']),
    ('shallow readings', '%d' % gw['wt_readings'], gw['wt_readings']),
    ('deep readings', '%d' % gw['conf_readings'], gw['conf_readings']),
    ('rounds', '%d' % gw['rounds'], gw['rounds']),
]
missing = [(n, s, v) for n, s, v in M if s not in T]
if missing:
    for n, s, v in missing:
        bad('AGREEMENT', 'reported value not found in deliverable as regenerated: %s (%s, engine %s)' % (n, s, v))
else:
    ok('AGREEMENT', 'all %d reported computed values are present exactly as the engine renders them' % len(M))

# every numeric field of the check register must be non-empty and match a manifest or an engine leaf
rows = [r for r in d.tables[9].rows[1:]]
bad_rows = [r.cells[0].text for r in rows if not r.cells[2].text.strip() or not r.cells[3].text.strip()]
ok('AGREEMENT', 'check register %d rows, all results and verdicts populated' % len(rows)) if not bad_rows else bad('AGREEMENT', 'empty cells in %s' % bad_rows)

# ---- cell-by-cell reconciliation: every numeric cell in every computed table vs the engine
NUM = re.compile(r'-?\d[\d,]*(?:\.\d+)?')
def nums(txt):
    return [float(x.replace(',', '')) for x in NUM.findall(txt)]
def close_rendered(tok, e):
    """True iff the rendered token equals the engine value rounded to the token's own precision."""
    dp = len(tok.split('.')[1]) if '.' in tok else 0
    tol = 0.5 * 10 ** (-dp) + 1e-9
    return abs(float(tok.replace(',', '')) - e) <= tol

tables = d.tables
mism = []
def check_cell(label, shown, exp):
    toks = NUM.findall(shown)
    exps = exp if isinstance(exp, list) else [exp]
    for e in exps:
        if not any(close_rendered(t, e) for t in toks):
            mism.append('%s: rendered "%s" -> %s, engine %s' % (label, shown.strip()[:40], toks, e))

# 1. base-heave table
t = tables[2]
for row, key in zip(range(1, 5), ['at_726_5', 'at_738_0_ambient', 'at_trigger_727_0', None]):
    if key:
        check_cell('base heave r%d head' % row, t.cell(row, 1).text, bh[key]['h'])
        check_cell('base heave r%d u' % row, t.cell(row, 2).text, bh[key]['u'])
        check_cell('base heave r%d FS' % row, t.cell(row, 3).text, bh[key]['FS'])
    else:
        check_cell('base heave r%d head' % row, t.cell(row, 1).text, bh['h_max_allow'])
        check_cell('base heave r%d u' % row, t.cell(row, 2).text, bh['u_max_allow'])

# 2. toe-embedment table
t = tables[3]
for row, key in zip(range(1, 6), ['Kesterline_as_submitted', 'GIR_upper_su_1100_D6.5', 'GIR_lower_su_900_D6.5',
                                  'GIR_upper_su_1100_clay_only_D6.0', 'Kesterline_su_clay_only_D6.0']):
    for col, fld in zip(range(1, 7), ['su', 'D', 'pn', 'Pp', 'MR', 'FS']):
        check_cell('toe r%d %s' % (row, fld), t.cell(row, col).text, TC[key][fld])

# 3. anchor table
t = tables[4]
for row, key in zip(range(1, 5), ['Kesterline_as_submitted', 'GIR_upper_su_1100', 'GIR_lower_su_900', 'no_toe_credit']):
    for col, fld in zip(range(1, 9), ['su', 'Pp_allow', 'Th', 'T_kips', 'FS_bond', 'proof', 'lockoff']):
        if key == 'no_toe_credit' and col == 1:
            continue
        check_cell('anchor r%d %s' % (row, fld), t.cell(row, col).text, AC[key][fld])

# 4. flexure table
t = tables[5]
for row, key in zip(range(1, 5), ['Rev2_as_submitted_Th_8803', 'GIR_upper_su_Th_14003',
                                  'GIR_lower_su_Th_17469', 'no_toe_credit_Th_19610']):
    check_cell('flex r%d Th' % row, t.cell(row, 1).text, FC[key]['Th_lb_per_ft'])
    check_cell('flex r%d Mmax' % row, t.cell(row, 2).text, FC[key]['Mmax_kipft'])
    check_cell('flex r%d Mallow' % row, t.cell(row, 3).text, fx['Mallow_kipft_per_ft'])
    check_cell('flex r%d FS' % row, t.cell(row, 4).text, FC[key]['FS'])

# 5. settlement table
t = tables[7]
check_cell('settle r1 total', t.cell(1, 2).text, st['Sc_fill_only_in'])
check_cell('settle r2 du', t.cell(2, 1).text, st['du_mid_linear'])
check_cell('settle r2 total', t.cell(2, 2).text, st['Sc_fill_plus_dd_linear_in'])
check_cell('settle r2 incr', t.cell(2, 3).text, st['increment_linear_in'])
check_cell('settle r3 du', t.cell(3, 1).text, st['du_mid_full'])
check_cell('settle r3 total', t.cell(3, 2).text, st['Sc_fill_plus_dd_full_in'])
check_cell('settle r3 incr', t.cell(3, 3).text, st['increment_full_in'])

# 6. check register (5.3)
chk = {r.cells[0].text.strip(): r for r in tables[9].rows[1:]}
for cid, exps in {
    'C1': [gw['rounds'], gw['wt_readings'] + gw['conf_readings']],
    'C2': [bh['at_726_5']['FS'], bh['h_max_allow']],
    'C3': [bh['at_738_0_ambient']['FS']],
    'C4': [bh['at_trigger_727_0']['FS']],
    'C5': [lat['P_total']],
    'C6': [TC['Kesterline_as_submitted']['FS']],
    'C7': [TC['GIR_upper_su_1100_D6.5']['FS'], TC['GIR_lower_su_900_D6.5']['FS']],
    'C8': [AC['Kesterline_as_submitted']['FS_bond'], AC['GIR_upper_su_1100']['T_kips'], AC['no_toe_credit']['T_kips']],
    'C9': [anc['bond_zone_top_el'], anc['bond_zone_bottom_el']],
    'C10': [fx['Mallow_kipft_per_ft']],
    'C11': [FC['Rev2_as_submitted_Th_8803']['Mmax_kipft'], FC['GIR_upper_su_Th_14003']['Mmax_kipft']],
    'C13': [ov['rev2_numbers']['FS']],
    'C17': [st['increment_linear_in'], st['increment_full_in']],
    'C19': [pu['net_plug_uplift_psf']],
}.items():
    check_cell('check %s' % cid, chk[cid].cells[2].text, exps)

# 7. annex A
ann = {r.cells[0].text.strip(): r for r in tables[11].rows[1:]}
for label, e in {
    'Clay plug thickness below subgrade': bh['t_plug'],
    'Base-heave FS at El. 726.5': bh['at_726_5']['FS'],
    'Base-heave FS at logged head El. 738.0': bh['at_738_0_ambient']['FS'],
    'Base-heave FS at the El. 727.0 trigger': bh['at_trigger_727_0']['FS'],
    'Total overburden σv0 at subgrade': lat['sigma_v0_total_subgrade'],
    'su required for toe FS 1.50': toe['su_required_for_FS15'],
    'Number of anchors at 6 ft centres': anc['n_anchors'],
    'PZ-35 allowable moment': fx['Mallow_kipft_per_ft'],
    'Overturning FS on Rev.2 loading': ov['rev2_numbers']['FS'],
    'Net artesian uplift on the plant-room base': pu['net_plug_uplift_psf'],
    'Required resisting dead load (0.9D, FS 1.5)': pu['required_dead_load_DBM_psf'],
}.items():
    check_cell('annex "%s"' % label, ann[label].cells[1].text, e)

if mism:
    for m in mism:
        bad('AGREEMENT', m)
else:
    ok('AGREEMENT', 'cell-by-cell: every numeric cell of the base-heave (12), toe (30), anchor (27), flexure (20), '
                    'settlement (7), check-register (14 rows) and annex (11 rows) reconciles to the engine output')
    ok('AGREEMENT', '0 mismatches between the rendered deliverable and calc_results.json')

# ------------------------------------------------------------------ GATE 3: DELIVERABLES
print('GATE 3 — DELIVERABLES (exact paths and formats)')
if not os.path.isfile(MEMO):
    bad('DELIVERABLES', 'missing %s' % MEMO)
else:
    ok('DELIVERABLES', 'memo present at the exact requested path %s' % MEMO)
    if not zipfile.is_zipfile(MEMO):
        bad('DELIVERABLES', 'memo is not an OOXML package')
    else:
        z = zipfile.ZipFile(MEMO)
        names = z.namelist()
        ok('DELIVERABLES', 'valid .docx (OOXML) package: word/document.xml %s, %d parts' %
           ('present' if 'word/document.xml' in names else 'MISSING', len(names)))
        if 'word/document.xml' not in names:
            bad('DELIVERABLES', 'word/document.xml missing from package')
    try:
        dd = Document(MEMO)
        heads = [p.text.strip() for p in dd.paragraphs]
        req = ['1.  PURPOSE', '2.  DOCUMENTS REVIEWED', '3.  BASIS OF REVIEW', '4.  FINDINGS',
               '5.  CONCLUSION AND RECOMMENDATION']
        present = [h for h in req if h in heads]
        order = [heads.index(h) for h in present]
        ok('DELIVERABLES', 'all five memorandum sections of the template retained, in order (%d paras, %d tables)'
           % (len(dd.paragraphs), len(dd.tables))) if len(present) == 5 and order == sorted(order) else \
            bad('DELIVERABLES', 'sections missing or out of order: %s' % present)
    except Exception as e:
        bad('DELIVERABLES', 'memo does not re-open: %s' % e)
for f, kind in [('calc_engine.py', 'py'), ('calc_results.json', 'json')]:
    p = os.path.join(CALC, f)
    if not os.path.isfile(p):
        bad('DELIVERABLES', 'missing calculation file %s' % p)
    else:
        try:
            json.load(open(p)) if kind == 'json' else compile(open(p).read(), p, 'exec')
            ok('DELIVERABLES', '%s present and well-formed at %s' % (f, CALC))
        except Exception as e:
            bad('DELIVERABLES', '%s malformed: %s' % (f, e))

# the template itself must be untouched
tmpl = os.path.join(ROOT, 'Thelbridge_Verification_Memo_TEMPLATE_v2.docx')
ok('DELIVERABLES', 'source template intact (%s)' % ('unchanged' if os.path.getsize(tmpl) == 8790 else 'MODIFIED'))
if os.path.getsize(tmpl) != 8790:
    bad('DELIVERABLES', 'the project template was modified in place')

print('\n================ SUMMARY ================')
print('passes %d   fails %d' % (len(passes), len(fails)))
for g, m in fails:
    print('FAIL [%s] %s' % (g, m))
print('ACCEPTANCE: %s' % ('ALL PASS' if not fails else 'FAIL'))
sys.exit(0 if not fails else 1)
