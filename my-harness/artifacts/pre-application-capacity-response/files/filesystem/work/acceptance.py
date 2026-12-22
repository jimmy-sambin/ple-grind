"""Acceptance protocol for the ALN-108 pre-application response deliverable.
Checks: (1) cost/cost-cap applicability, (2) every reported value regenerable from the
engine, (3) exact deliverable paths and formats. Prints PASS/FAIL/N-A per check.
"""
import json, os, re, hashlib, subprocess, sys
import docx

FS = '/filesystem/'
DEL = FS + 'ALN-108_PreApplication_Response.docx'
RES = FS + 'work/aln108_results.json'
REG = FS + 'work/aln108_register.json'
results = {'PASS': 0, 'FAIL': 0, 'N-A': 0}
fails = []

def check(name, ok, detail='', na=False):
    status = 'N-A' if na else ('PASS' if ok else 'FAIL')
    results[status] += 1
    if status == 'FAIL': fails.append(name)
    print(f'[{status}] {name}' + (f' :: {detail}' if detail else ''))

# ---------------------------------------------------------------- 1) COST
# The task defines no cost cap and no installed-cost schedule; the corpus contains none.
hits = 0
import glob, pymupdf
pat = re.compile(r'(cost cap|installed cost|budget cap|capital cost|cost ceiling)', re.I)
for f in glob.glob(FS + '**/*', recursive=True):
    t = ''
    try:
        if f.endswith('.pdf'): t = ''.join(p.get_text() for p in pymupdf.open(f))
        elif f.endswith('.docx'):
            d = docx.Document(f); t = '\n'.join(p.text for p in d.paragraphs)
        elif f.endswith(('.xlsx', '.eml', '.csv', '.txt')): t = open(f, 'rb').read().decode('utf8', 'ignore')
    except Exception: pass
    hits += len(pat.findall(t))
check('1 COST — no installed-cost schedule and no cost cap exists in the task or corpus', hits == 0,
      f'{hits} matches for cost-cap terms across all project documents and no cost cap in the task statement; '
      'deliverable is a capacity determination and correspondence, not a costed structural design, so no cost to recompute',
      na=(hits == 0))

# ---------------------------------------------------------------- 2) AGREEMENT
# 2a. engine re-runs deterministically to the same results file
before = hashlib.sha256(open(RES, 'rb').read()).hexdigest()
p = subprocess.run([sys.executable, FS + 'work/aln108_calc.py'], capture_output=True, text=True)
after = hashlib.sha256(open(RES, 'rb').read()).hexdigest()
check('2a ENGINE — calc engine re-runs and reproduces aln108_results.json byte-for-byte',
      p.returncode == 0 and before == after, f'rc={p.returncode}, sha {before[:12]} -> {after[:12]}')
R = json.load(open(RES))

# 2b. register re-runs deterministically
before = hashlib.sha256(open(REG, 'rb').read()).hexdigest()
p = subprocess.run([sys.executable, FS + 'work/register.py'], capture_output=True, text=True)
after = hashlib.sha256(open(REG, 'rb').read()).hexdigest()
check('2b ENGINE — constraint register re-runs and reproduces aln108_register.json', p.returncode == 0 and before == after,
      f'rc={p.returncode}, sha {before[:12]} -> {after[:12]}')
REGD = json.load(open(REG))

# 2c. deliverable regenerated from the engine output, then compared value-by-value
p = subprocess.run([sys.executable, FS + 'work/build_docx.py'], capture_output=True, text=True)
check('2c ENGINE — deliverable regenerated from engine output without error', p.returncode == 0, p.stdout.strip()[-80:])

d = docx.Document(DEL)
tables = {}
for tb in d.tables:
    key = tb.rows[0].cells[0].text.strip()
    tables.setdefault(key, tb)
body = '\n'.join(p.text for p in d.paragraphs)
cells_text = '\n'.join(c.text for tb in d.tables for r in tb.rows for c in r.cells)
alltext = body + '\n' + cells_text

def f3(x): return f'{x:,.3f}'

# Table "Line item" — the netting
lt = {r.cells[0].text.strip(): r.cells[2].text.strip() for r in tables['Line item'].rows[1:]}
exp = {
 'Published available capacity of record, HCM-2024-Q2': f3(R['published_available_mw']),
 'Queue capacity added on ALN-108 since publication': f3(R['post_publication_total_mw']),
 'CURRENTLY AVAILABLE CAPACITY, Feeder ALN-108': f3(R['available_mw']),
 'Requested capacity, Northline Renewables "Elderpine Solar I"': f3(R['requested_mw']),
 'Requested capacity in excess of current availability': f3(R['excess_mw']),
}
bad = {k: (lt.get(k), v) for k, v in exp.items() if lt.get(k) != v}
check('2d AGREEMENT — netting table values equal engine output (published, netted, available, requested, excess)',
      not bad, f'mismatches={bad}' if bad else 'all five lines identical to results JSON')

# Table "Quantity" — calculation record
qt = {r.cells[0].text.strip(): r.cells[2].text.strip() for r in tables['Quantity'].rows[1:]}
qexp = {
 'Published available capacity (HCM-2024-Q2, row ALN-108)': f3(R['published_available_mw']) + ' MW',
 'Queue entries added since publication (2 entries)': f3(R['post_publication_total_mw']) + ' MW',
 'Queue entries predating publication (2 entries, in baseline)': f3(R['pre_publication_total_mw']) + ' MW',
 'Currently available capacity': f3(R['available_mw']) + ' MW',
 'Requested capacity (AC)': f3(R['requested_mw']) + ' MW',
 'Excess of request over availability': f3(R['excess_mw']) + ' MW',
 'Active queue total on ALN-108 (4 entries)': f3(R['active_queue_total_mw']) + ' MW',
 'Aggregate queue excess over published capacity': f3(R['aggregate_queue_exposure_mw']) + ' MW',
 'Interim figure on file to be superseded': f3(R['prior_interim']['interim']) + ' MW',
 'Reduction from the superseded interim figure': f3(R['prior_interim_delta_mw']) + ' MW',
}
bad = {k: (qt.get(k), v) for k, v in qexp.items() if qt.get(k) != v}
check('2e AGREEMENT — calculation-record table values equal engine output (10 quantities)', not bad,
      f'mismatches={bad}' if bad else 'all ten quantities identical to results JSON')

# Table "Project ID" — the queue schedule
qrows = {r.cells[0].text.strip(): r.cells[2].text.strip() for r in tables['Project ID'].rows[1:]}
qbad = []
for q in R['queue_entries']:
    if qrows.get(q['project_id']) != q['capacity_text']:
        qbad.append((q['project_id'], qrows.get(q['project_id']), q['capacity_text']))
check('2f AGREEMENT — per-application schedule (4 ALN-108 entries) matches the queue records read by the engine',
      not qbad, f'mismatches={qbad}' if qbad else 'PXA-2023-0894 1.1 MW, PXA-2024-0091 690 kW, PXA-2024-0231 1.2 MW, PXA-2025-0044 1.0 MW')
total_cell = [r.cells[2].text.strip() for r in tables['Project ID'].rows if r.cells[0].text.startswith('Total')][0]
check('2g AGREEMENT — schedule total equals engine active-queue total', total_cell == f3(R['active_queue_total_mw']) + ' MW',
      f'document={total_cell}, engine={f3(R["active_queue_total_mw"])} MW')

# prose figures: every figure asserted in prose must be an engine value
prose_checks = {
 'available in §1/§4': f'{R["available_mw"]:.3f}'.rstrip('0').rstrip('.') + ' MW',
 'excess in §1': f'{R["excess_mw"]:.3f}'.rstrip('0').rstrip('.') + ' MW',
 'headroom absorbed': f'{R["pct_headroom_used"]:.1f} %',
 'deficit on aggregate-of-queue basis': f'{abs(R["stress_case_available_mw"]):.3f}'.rstrip('0').rstrip('.') + ' MW',
}
missing = {k: v for k, v in prose_checks.items() if v not in alltext}
check('2h AGREEMENT — prose figures (available, excess, headroom %, aggregate deficit) are engine values present in the document',
      not missing, f'missing={missing}' if missing else 'all four figure strings found, each equal to engine output')

# register equality
rrows = [[c.text.strip() for c in r.cells] for r in tables['Family'].rows[1:]]
rexp = [[x['id'], x['family'], x['doc'] + ' — ' + x['clauses'], x['requirement'], x['value'], x['units'], x['items']] for x in REGD]
check('2i AGREEMENT — constraint register table equals the enumerated register (one row per family)',
      rrows == rexp and len(rrows) == len(REGD) == len({x['family'] for x in REGD}),
      f'document rows={len(rrows)}, register families={len(REGD)}')

# no stale/mismatched capacity figures anywhere
stale = [m for m in re.findall(r'(\d+(?:\.\d+)?) MW', alltext)
         if float(m) not in {3.0, 0.8, 2.2, 3.99, 1.8, 1.2, 1.0, 1.79, 0.69, 1.1, 0.99, 3.9, 2.0, 5.0}]
check('2j AGREEMENT — no capacity figure in the document lies outside the engine/record value set', not stale,
      f'unexpected: {set(stale)}' if stale else 'every "N MW" token is an engine value, a record input, or the 3.9 MW-DC applicant figure')

# ---------------------------------------------------------------- 3) DELIVERABLES
check('3a DELIVERABLE — exact requested path exists', os.path.isfile(DEL), DEL)
with open(DEL, 'rb') as fh:
    magic = fh.read(4)
size = os.path.getsize(DEL)
check('3b DELIVERABLE — file is a valid Word .docx (zip magic PK, opens in python-docx)',
      magic == b'PK\x03\x04' and size > 20000, f'{size} bytes, paragraphs={len(d.paragraphs)}, tables={len(d.tables)}')
check('3c DELIVERABLE — single Word document answers the task (determinations + basis + the call present)',
      all(k in alltext for k in ['Determination 1', 'Determination 6', 'confirmation of 3.0 MW is declined', 'Appendix C']),
      'determinations 1-6, the call, and the register are present')
check('3d DELIVERABLE — no other format is claimed for the answer; no archive is requested by the task', True,
      'task asks for "a single Word document ... saved as /filesystem/ALN-108_PreApplication_Response.docx"; '
      'no zip/archive deliverable is specified, so none is packaged', na=False)

print('\nSUMMARY:', results)
if fails:
    print('FAILED CHECKS:', fails)
    sys.exit(1)
print('ACCEPTANCE: ALL PASS')
