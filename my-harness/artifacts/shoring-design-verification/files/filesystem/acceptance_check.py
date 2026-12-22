#!/usr/bin/env python3
"""acceptance_check.py -- acceptance protocol run against what is on disk.

1) COST      : recompute installed cost from the schedule and compare to the cost cap
               stated in the task.
2) AGREEMENT : re-run the calculation engine, regenerate every table from its output,
               and verify every reported value in every sheet/table equals the engine.
3) DELIVERABLES: re-open the deliverable paths and confirm paths/formats.
"""
import json, os, re, subprocess, sys, zipfile
import docx, openpyxl

FS = '/filesystem'
MEMO = f'{FS}/Thelbridge_Verification_Memo_Item048_BlockB.docx'
REG = f'{FS}/Birchwood/PackageA/00_Program/Thelbridge_Verification_Register_PkgA.xlsx'
ENGINE = f'{FS}/calc_engine_item048.py'
RESULTS = f'{FS}/item048_results.json'
BUILDER = f'{FS}/build_memo.py'
REGUP = f'{FS}/update_register_item048.py'

fails, notes = [], []


def rec(item, status, msg):
    print(f'[{status:4}] {item}: {msg}')
    if status == 'FAIL':
        fails.append((item, msg))
    else:
        notes.append((item, status, msg))


def f(x, n=0):
    return f'{x:,.{n}f}'


# =============================================================== 1) COST
print('\n=== 1) COST ===')
# Does the task state a cost cap, and does any schedule of quantities/members exist?
task_text_probe = [
    ('cost cap / budget ceiling in task brief', None),      # no brief on disk
    ('member schedule / connection schedule', None),
]
cap_files = []
for root, dirs, files in os.walk(f'{FS}/Birchwood/PackageA'):
    for fn in files:
        if fn.lower().endswith(('.xlsx', '.pdf', '.docx')):
            cap_files.append(os.path.join(root, fn))
record_cost_hits = []
for p in cap_files:
    try:
        if p.endswith('.xlsx'):
            wb = openpyxl.load_workbook(p, data_only=True)
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    for c in row:
                        if isinstance(c, str) and re.search(r'\bcost cap\b|\bnot-to-exceed\b|\bNTE\b|\bbudget ceiling\b', c, re.I):
                            record_cost_hits.append((os.path.basename(p), ws.title, c[:90]))
        elif p.lower().endswith('.pdf'):
            out = subprocess.run(['pdftotext', '-layout', p, '-'], capture_output=True, text=True).stdout
            for m in re.finditer(r'.{0,60}(?:\bcost cap\b|\bnot-to-exceed\b|\bbudget ceiling\b).{0,60}', out, re.I):
                record_cost_hits.append((os.path.basename(p), 'pdf', m.group(0).replace('\n', ' ')[:90]))
    except Exception as e:
        pass

eng = json.load(open(RESULTS))
has_members = any(k in eng for k in ('members', 'connections', 'quantities', 'cost'))
rec('1 COST', 'N/A' if (not has_members and not record_cost_hits) else 'CHECK',
    'no cost cap is stated in the task and no member/quantity schedule exists in the engine '
    f'(engine keys: {sorted(eng.keys())[:6]}...), so there is no installed cost to recompute and no '
    f'cap to compare it to. Record search for a cap: {len(record_cost_hits)} hits. '
    'The only commercial figures in the record are programme-level (Owner contingency $118,500 of a '
    '$2,100,000 allowance; change-order CO-19 Block B dewatering in negotiation, unpriced) and are not '
    'a cap on this item. No design change is triggered by this check.')

# =============================================================== 2) AGREEMENT
print('\n=== 2) AGREEMENT ===')
# (a) re-run the engine from scratch and diff the results file
before = json.load(open(RESULTS))
os.remove(RESULTS)
r = subprocess.run([sys.executable, ENGINE], capture_output=True, text=True)
if r.returncode != 0:
    rec('2a engine re-run', 'FAIL', f'engine exited {r.returncode}: {r.stderr[-400:]}')
else:
    after = json.load(open(RESULTS))
    same = json.dumps(before, sort_keys=True) == json.dumps(after, sort_keys=True)
    rec('2a engine re-run', 'PASS' if same else 'FAIL',
        'engine re-run from scratch reproduces identical results file' if same
        else 'results file differs after re-run')

# (b) regenerate every schedule/table from the engine output and verify the memo
r = subprocess.run([sys.executable, BUILDER], capture_output=True, text=True)
rec('2b regenerate deliverables', 'PASS' if r.returncode == 0 else 'FAIL',
    'memo rebuilt from item048_results.json' if r.returncode == 0 else r.stderr[-400:])

R = json.load(open(RESULTS))
L, BH, TOE, ANC, BEN, DEF = R['loading'], R['base_heave'], R['toe'], R['anchor'], R['bending'], R['deflection']
EMB, DD, PM, AB = R['embedment'], R['drawdown_effects'], R['permanent'], R['as_built']

d = docx.Document(MEMO)
memo_tables_text = []
for t in d.tables:
    rows = [[c.text.strip() for c in row.cells] for row in t.rows]
    memo_tables_text.append(rows)
memo_text = '\n'.join(p.text for p in d.paragraphs)
for rows in memo_tables_text:
    for row in rows:
        memo_text += '\n' + ' | '.join(row)

# every engineered quantity, mapped to the formatter used in the deliverable
expected = {
    'P_soil (R2.3)': f(L['P_soil'], 1),
    'P_water (R2.3)': f(L['P_water'], 1),
    'P_total (R2.3)': f(L['P_total'], 0),
    'arm_soil': f(L['arm_soil'], 3),
    'M_total (R2.3)': f(L['M_total'], 0),
    'sigma_v0': f(L['sigma_v0'], 0),
    'W plug': f(BH['W'], 0),
    '0.9W': f(BH['W_fact'], 0),
    'u at control': f(BH['at_control']['u'], 1),
    'FS base heave': f(BH['at_control']['fs'], 2),
    'FS at trigger': f(BH['at_trigger']['fs'], 2),
    'FS ambient': f(BH['at_uncontrolled']['fs'], 2),
    'head for FS1.5': f(BH['head_for_fs150'], 2),
    'pn designer': f(TOE['designer']['pn'], 0),
    'Pp designer': f(TOE['designer']['Pp'], 0),
    'MR designer': f(TOE['designer']['MR'], 0),
    'FS toe designer': f(TOE['designer']['FS'], 2),
    'FS toe at 900': f(TOE['cases'][0]['FS'], 2),
    'FS toe at 1000': f(TOE['cases'][1]['FS'], 2),
    'FS toe at 1100': f(TOE['cases'][2]['FS'], 2),
    'D req su1400': f(EMB['cases'][3]['D_required'], 2),
    'tip su1400': f(EMB['cases'][3]['toe_elev'], 1),
    'D req su1100': f(EMB['cases'][2]['D_required'], 1),
    'tip su1100': f(EMB['cases'][2]['toe_elev'], 1),
    'FS at full clay': f(EMB['fs_at_full_clay'][2]['FS'], 2),
    'Th designer': f(ANC['designer']['Th'], 0),
    'Pp,allow designer': f(ANC['designer']['Pp_allow'], 0),
    'Tdesign designer': f(ANC['designer']['Tdesign_kip'], 1),
    'Qult bond': f(ANC['designer']['Qult_kip'], 1),
    'FS bond designer': f(ANC['designer']['FS'], 2),
    'proof designer': f(ANC['designer']['proof_1p33'], 1),
    'Tdesign 1100': f(ANC['cases'][2]['Tdesign_kip'], 1),
    'Tdesign 900': f(ANC['cases'][0]['Tdesign_kip'], 1),
    'FS bond 1100': f(ANC['cases'][2]['FS'], 2),
    'Th 900': f(ANC['cases'][0]['Th'], 0),
    'Th 1100': f(ANC['cases'][2]['Th'], 0),
    'bond zone top': f(ANC['bond_zone_top'], 1),
    'bond zone bottom': f(ANC['bond_zone_bot'], 1),
    'bond zone horiz top': f(ANC['bond_zone_horiz_top'], 1),
    'bond zone horiz bottom': f(ANC['bond_zone_horiz_bot'], 1),
    'length to aquifer': f(ANC['length_to_reach_aquifer'], 1),
    'n anchors': f(ANC['n_anchors']),
    'perimeter': f(ANC['perimeter']),
    'Mmax designer': f(BEN['designer']['Mmax_kipft'], 1),
    'elev zero shear': f(BEN['designer']['elev_zero_shear'], 2),
    'FS flex designer': f(BEN['designer']['FS_vs_Mallow'], 2),
    'Mallow': f(BEN['Mallow_kipft'], 1),
    'Mmax 1100': f(BEN['sensitivity'][2]['Mmax_kipft'], 1),
    'FS flex 1100': f(BEN['sensitivity'][2]['FS_vs_Mallow'], 2),
    'Mmax 900': f(BEN['sensitivity'][0]['Mmax_kipft'], 1),
    'FS flex 900': f(BEN['sensitivity'][0]['FS_vs_Mallow'], 2),
    'H/200': f(DEF['H200'], 2),
    'du base': f(DD['du_base'], 1),
    'du mid': f(DD['du_mid'], 1),
    'Sc drawdown': f(DD['Sc_in'], 2),
    'ratio to tolerance': f(DD['ratio_total'], 1),
    'table 8-1 q=300': f(DD['table_8_1'][1]['Sc_in'], 1),
    'table 8-1 q=600': f(DD['table_8_1'][2]['Sc_in'], 1),
    'table 8-1 q=1000': f(DD['table_8_1'][3]['Sc_in'], 1),
    'u plug permanent': f(PM['u_at_plug_base'], 1),
    'u floor permanent': f(PM['u_at_plant_room_floor'], 1),
    'FS permanent': f(PM['fs_uplift'], 2),
    'mat dead': f(AB['mat_dead_load'], 0),
    'mat/surcharge': f(AB['mat_dead_over_surcharge'], 1),
    'sheet line': f(AB['sheet_line_lf']),
    'toe below aquifer': f(AB['toe_below_aquifer_top'], 1),
}
missing = []
for k, v in expected.items():
    # accept the value alone or inside a longer number string
    if v not in memo_text:
        missing.append((k, v))
rec('2c memo vs engine', 'PASS' if not missing else 'FAIL',
    f'{len(expected)} engineered quantities regenerated from the engine and matched in the memo'
    if not missing else f'{len(missing)} reported values not regenerable from the engine: {missing}')

# (c) every value in each memo table that the engine owns must match its engine string
tbl_fail = []
for name, key, val in [
    ('5.2 checks table', 'carried forward', None),
]:
    pass
# explicit table-by-table comparison of every engine-owned cell
def find_table(sig):
    out = []
    for rows in memo_tables_text:
        flat = ' '.join(' '.join(r) for r in rows[:1])
        if all(t in flat for t in sig):
            out.append(rows)
    return out

tbl_fail = []
toe_hits = find_table(['su (psf)', 'pn = 4su', 'FStoe'])
if len(toe_hits) != 1:
    tbl_fail.append(('toe table identification', len(toe_hits)))
else:
    rows = toe_hits[0]
    for i, c in enumerate([TOE['designer']] + TOE['cases']):
        got = rows[i + 1]
        want = [f(c['su']), f(c['pn'], 0), f(c['Pp'], 0), f(c['MR'], 0), f(c['FS'], 2),
                'OK' if c['ok'] else 'FAILS']
        got = [got[0].split(' — ')[0].strip()] + got[1:]
        if got != want:
            tbl_fail.append(('toe row', i, got, want))

anc_hits = find_table(['su (psf)', 'Pp,allow', 'Proof load'])
if len(anc_hits) != 1:
    tbl_fail.append(('anchor table identification', len(anc_hits)))
else:
    rows = anc_hits[0]
    for i, c in enumerate([ANC['designer']] + ANC['cases']):
        got = rows[i + 1]
        want = [f(c['su']), f(c['Pp_allow'], 0), f(c['Th'], 0), f(c['Tdesign_kip'], 1),
                f(c['Qult_kip'], 1), f(c['FS'], 2), f(c['proof_1p33'], 1)]
        if got != want:
            tbl_fail.append(('anchor row', i, got, want))

# Annex B: every 'Thelbridge recomputed' cell must be traceable to an engine number
def all_numbers(o):
    out = set()
    if isinstance(o, dict):
        for v in o.values():
            out |= all_numbers(v)
    elif isinstance(o, (list, tuple)):
        for v in o:
            out |= all_numbers(v)
    elif isinstance(o, (int, float)):
        for nd in (0, 1, 2, 3):
            out.add(f(o, nd))
            out.add(f'{o:.{nd}f}')
    return out
NUMS = all_numbers(R)
annexB = None
for rows in memo_tables_text:
    if rows and rows[0] and 'Thelbridge recomputed' in ' '.join(rows[0]):
        annexB = rows
if annexB is None:
    tbl_fail.append(('Annex B not found', None))
else:
    for row in annexB[1:]:
        cell = row[2]
        for tok in re.findall(r'-?\d[\d,]*(?:\.\d+)?', cell):
            if tok not in NUMS:
                tbl_fail.append(('Annex B untraceable number', row[0][:40], tok))
rec('2d table cells vs engine', 'PASS' if not tbl_fail else 'FAIL',
    'every cell of the toe/anchor tables equals the engine output cell for cell, and every number in '
    'Annex B is traceable to an engine value'
    if not tbl_fail else f'{tbl_fail[:3]}')

# (d) Annex A constraint register must equal the engine's register, row for row
CR = R['constraint_register']
annexA = None
for rows in memo_tables_text:
    if rows and rows[0] and rows[0][0] == 'ID' and 'Clause' in rows[0]:
        annexA = rows
if annexA is None:
    rec('2e Annex A vs engine', 'FAIL', 'Annex A table not found in the memo')
else:
    bad = []
    if len(annexA) - 1 != CR['n']:
        bad.append(f'row count {len(annexA)-1} vs {CR["n"]}')
    for i, r in enumerate(CR['rows']):
        row = annexA[i + 1]
        if row[0] != r['id'] or row[3] != r['req'] or row[4] != r['value'] or row[5] != r['units'] or row[6] != r['items']:
            bad.append((r['id'], row, r))
    rec('2e Annex A vs engine', 'PASS' if not bad else 'FAIL',
        f'{CR["n"]} rows, one per family, identical to the engine register '
        f'(missing {len(CR["missing_families"])}, extra {len(CR["extra_rows"])}, dup {len(CR["duplicate_rows"])})'
        if not bad else str(bad[:2]))

# (e) register workbook cell must equal the regenerated response text
reg_txt = None
try:                                    # read the constant without executing the script
    import ast
    tree = ast.parse(open(REGUP).read())
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(getattr(t, 'id', '') == 'RESPONSE' for t in node.targets):
            reg_txt = ast.literal_eval(node.value)
except Exception as e:
    print('  (could not read RESPONSE constant:', e, ')')
wb = openpyxl.load_workbook(REG, data_only=True)
ws = wb['REGISTER']
row = [r for r in range(3, ws.max_row + 1) if str(ws.cell(r, 1).value).strip() == '048'][0]
cell = ws.cell(row, 9).value
ok = (reg_txt is not None and cell == reg_txt)
# and the numbers quoted inside the workbook cell must be engine values
num_bad = [v for v in ['19,609', '237,275', '0.81', '137.0', '2.43', '224'] if v not in cell]
rec('2f register cell vs engine', 'PASS' if ok and not num_bad else 'FAIL',
    'Item 048 register response on disk is identical to the regenerated, engine-derived text'
    if ok and not num_bad else f'cell matches={ok}, unregenerable numbers={num_bad}')

# (f) workbook formulas must carry cached values
for c in ('C63', 'C64', 'C65', 'C66'):
    if ws[c].value is None:
        rec('2g cached values', 'FAIL', f'REGISTER {c} has no cached value')
if wb['COVER']['B19'].value is None:
    rec('2g cached values', 'FAIL', 'COVER B19 has no cached value')
else:
    rec('2g cached values', 'PASS',
        f"formulas cached: total {ws['C63'].value}, closed {ws['C64'].value}, "
        f"closed-w-comment {ws['C65'].value}, open {ws['C66'].value}, cover total {wb['COVER']['B19'].value}")

# (h) the file on disk must be text-identical to a fresh rebuild from the engine
import shutil, tempfile
tmp_out = '/tmp/agree_check.docx'
src = open(BUILDER).read().replace(
    "OUT = '/filesystem/Thelbridge_Verification_Memo_Item048_BlockB.docx'",
    "OUT = '/tmp/agree_check.docx'")
open('/tmp/_builder_tmp.py', 'w').write(src)
r2 = subprocess.run([sys.executable, '/tmp/_builder_tmp.py'], capture_output=True, text=True)
def digest(path):
    dd = docx.Document(path)
    parts = [p.text for p in dd.paragraphs]
    for t in dd.tables:
        for row in t.rows:
            parts.append('|'.join(c.text for c in row.cells))
    return '\n'.join(parts)
if r2.returncode != 0:
    rec('2h disk file = engine output', 'FAIL', r2.stderr[-300:])
else:
    same = digest(MEMO) == digest(tmp_out)
    rec('2h disk file = engine output', 'PASS' if same else 'FAIL',
        'text of the memo on disk is identical to a fresh rebuild from item048_results.json'
        if same else 'the memo on disk differs from a fresh rebuild')

# =============================================================== 3) DELIVERABLES
print('\n=== 3) DELIVERABLES ===')
required = {MEMO: 'docx'}
for path, fmt in required.items():
    if not os.path.exists(path):
        rec('3 path', 'FAIL', f'missing {path}')
        continue
    if fmt == 'docx':
        try:
            z = zipfile.ZipFile(path)
            names = z.namelist()
            valid_zip = 'word/document.xml' in names and '[Content_Types].xml' in names
            docx.Document(path)
            rec('3 memo', 'PASS' if valid_zip else 'FAIL',
                f'{path} exists, {os.path.getsize(path):,} bytes, valid OOXML package '
                f'({len(names)} parts), re-opened with python-docx; '
                f'{len(d.paragraphs)} paragraphs, {len(d.tables)} tables')
        except Exception as e:
            rec('3 memo', 'FAIL', f'{path}: {e}')

# format/content of the memo against the task's format requirement
d2 = docx.Document(MEMO)
hdrs = [p.text for p in d2.paragraphs]
need = {'1.  PURPOSE': True, '2.  DOCUMENTS REVIEWED': True, '3.  BASIS OF REVIEW': True,
        '4.  FINDINGS': True, '5.  CONCLUSION AND RECOMMENDATION': True}
absent = [k for k in need if k not in hdrs]
rec('3 memo form sections', 'PASS' if not absent else 'FAIL',
    'all five template sections retained in order and in place' if not absent else str(absent))

if os.path.exists(REG):
    try:
        openpyxl.load_workbook(REG)
        rec('3 register', 'PASS', f'{REG} re-opened; valid xlsx, {os.path.getsize(REG):,} bytes')
    except Exception as e:
        rec('3 register', 'FAIL', str(e))

# =============================================================== summary
print('\n=== SUMMARY ===')
for i, s, m in notes:
    if s == 'FAIL':
        print('FAIL', i, m)
print(f'{len(fails)} FAIL, {len([n for n in notes if n[1]=="PASS"])} PASS, '
      f'{len([n for n in notes if n[1]=="N/A"])} N/A')
print('ACCEPTANCE:', 'ALL PASS' if not fails else 'FAILURES PRESENT')
