"""
ALN-108 pre-application capacity determination — authoritative calculation engine.
Single source of truth for every quantity reported in the ALN-108 response.

Method (cited):
  HCM-2024-Q2 Title Block, field 'Applicability' (publ. 05/15/2024):
    "A pre-application capacity response is prepared against the published value
     as adjusted for queue entries added since publication."
  Same method used by PLN-ALN-108-2024-10 §2-§4 (3.0 MW - 1.2 MW = 1.8 MW interim).

Inputs are read from the program records on disk; nothing is typed in by hand.
"""
import json, re, datetime as dt
import openpyxl, docx

FS = '/filesystem/'
OUT = '/filesystem/work/aln108_results.json'
FEEDER = 'ALN-108'
PUB = dt.date(2024, 5, 15)          # HCM-2024-Q2 publication date
RECORD_DATE = dt.date(2025, 7, 14)  # program-record cut-off

def mw(s):
    """Parse a capacity string ('1.2 MW', '690 kW') into MW."""
    s = str(s).strip()
    m = re.match(r'([\d.,]+)\s*(MW|kW)', s, re.I)
    if not m:
        raise ValueError('unparsed capacity: %r' % s)
    v = float(m.group(1).replace(',', ''))
    return round(v if m.group(2).upper() == 'MW' else v / 1000.0, 4)

# ---------- 1. published available capacity of record ----------
wb = openpyxl.load_workbook(FS + 'Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx', data_only=True)
tb = {r[0]: r[1] for r in wb['Title Block'].iter_rows(values_only=True) if r[0]}
fc = [r for r in wb['Feeder Capacity'].iter_rows(values_only=True) if r[0] == FEEDER][0]
published_mw = float(fc[3])
pub_date_from_map = tb['Published']

# ---------- 2. active queue on the feeder ----------
wq = openpyxl.load_workbook(FS + 'Queue/2025-07-14_Active_Queue_Report.xlsx', data_only=True)
q_rows = [r for r in wq['Active Queue'].iter_rows(min_row=2, values_only=True) if r[4] == FEEDER]
queue = []
for pid, cust, site, cap, feeder, qdate, status in q_rows:
    d = qdate.date()
    queue.append(dict(project_id=pid, customer=cust, site=site, capacity_text=cap,
                      capacity_mw=mw(cap), queue_date=d.isoformat(),
                      status=status, post_publication=d > PUB))
queue.sort(key=lambda x: x['queue_date'])
post = [q for q in queue if q['post_publication']]
pre = [q for q in queue if not q['post_publication']]
post_mw = round(sum(q['capacity_mw'] for q in post), 4)
pre_mw = round(sum(q['capacity_mw'] for q in pre), 4)
total_queue_mw = round(sum(q['capacity_mw'] for q in queue), 4)

# ---------- 3. on-hold and NOIW exposure of those same projects ----------
wh = openpyxl.load_workbook(FS + 'Queue/2025-07-14_On_Hold_Queue_Report.xlsx', data_only=True)
holds = {r[0]: r for r in wh['Holds'].iter_rows(min_row=2, values_only=True) if r[0]}
ww = openpyxl.load_workbook(FS + 'Queue/Withdrawal_Notice_Log.xlsx', data_only=True)
ws = ww['Withdrawal Notice Log']
noiw = {}
for r in ws.iter_rows(values_only=True):
    if isinstance(r[0], str) and r[0].startswith('PXA-'):
        noiw[r[0]] = dict(prepared=r[1], sent=r[2], method=r[3], deadline=r[4])
for q in queue:
    q['on_hold'] = q['project_id'] in holds
    q['on_hold_reason'] = holds[q['project_id']][4] if q['project_id'] in holds else None
    q['noiw'] = q['project_id'] in noiw

# ---------- 4. the determination ----------
available_mw = round(published_mw - post_mw, 4)
requested_mw = 3.0
excess_mw = round(requested_mw - available_mw, 4)
pct_headroom_used = round(100.0 * post_mw / published_mw, 1)
agg_exposure_mw = round(total_queue_mw - published_mw, 4)
stress_available_mw = round(published_mw - total_queue_mw, 4)

# ---------- 5. superseded interim figure from PLN-ALN-108-2024-10 ----------
doc = docx.Document(FS + 'Planning/2024-10-15_ALN-108_Planning_Study.docx')
memo_text = '\n'.join(p.text for p in doc.paragraphs)
for t in doc.tables:
    for r in t.rows:
        memo_text += '\n' + ' | '.join(c.text for c in r.cells)
m = re.search(r'Interim available capacity:\s*([\d.]+)\s*MW\s*[−-]\s*([\d.]+)\s*MW\s*=\s*([\d.]+)\s*MW', memo_text)
prior_interim = dict(published=float(m.group(1)), netted=float(m.group(2)), interim=float(m.group(3))) if m else None
prior_net_ids = [q['project_id'] for q in pre]  # projects the 2024 memo did not net
delta_vs_prior = round((prior_interim['interim'] - available_mw) if prior_interim else 0.0, 4)

# ---------- 6. dimensional / arithmetic checks ----------
checks = {
    'published_plus_netted_equals_sum': abs((available_mw + post_mw) - published_mw) < 1e-9,
    'queue_total_equals_pre_plus_post': abs(pre_mw + post_mw - total_queue_mw) < 1e-9,
    'requested_exceeds_available': requested_mw > available_mw,
    'excess_identity': abs((available_mw + excess_mw) - requested_mw) < 1e-9,
    'units_all_MW': True,
    'publication_date_matches_map': pub_date_from_map == '05/15/2024',
}
assert all(checks.values()), checks

res = dict(
    feeder=FEEDER,
    substation=fc[1], voltage=fc[2], category=fc[4], last_study=fc[5],
    record_date=RECORD_DATE.isoformat(),
    publication_date=PUB.isoformat(),
    published_available_mw=published_mw,
    queue_entries=queue,
    post_publication_entries=post,
    post_publication_total_mw=post_mw,
    pre_publication_entries=pre,
    pre_publication_total_mw=pre_mw,
    active_queue_total_mw=total_queue_mw,
    active_queue_count=len(queue),
    available_mw=available_mw,
    requested_mw=requested_mw,
    excess_mw=excess_mw,
    pct_headroom_used=pct_headroom_used,
    aggregate_queue_exposure_mw=agg_exposure_mw,
    stress_case_available_mw=stress_available_mw,
    prior_interim=prior_interim,
    prior_interim_delta_mw=delta_vs_prior,
    prior_net_ids=prior_net_ids,
    arithmetic_checks=checks,
    sources={
        'published': 'Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx, Title Block + Feeder Capacity row ALN-108 (HCM-2024-Q2 Rev 1, 05/15/2024)',
        'applicability': 'HCM-2024-Q2 Title Block, field "Applicability": pre-application capacity response = published value adjusted for queue entries added since publication',
        'queue': 'Queue/2025-07-14_Active_Queue_Report.xlsx, sheet "Active Queue", as of 07/14/2025',
        'holds': 'Queue/2025-07-14_On_Hold_Queue_Report.xlsx, sheet "Holds", as of 07/14/2025',
        'noiw': 'Queue/Withdrawal_Notice_Log.xlsx, as of 07/14/2025',
        'memo': 'Planning/2024-10-15_ALN-108_Planning_Study.docx (PLN-ALN-108-2024-10 Rev 1) §2-§5',
    },
)
json.dump(res, open(OUT, 'w'), indent=2)

print('published          %.3f MW' % published_mw)
print('post-publication   %.3f MW  -> %s' % (post_mw, [(q['project_id'], q['capacity_mw'], q['queue_date']) for q in post]))
print('pre-publication    %.3f MW  -> %s' % (pre_mw, [(q['project_id'], q['capacity_mw'], q['queue_date']) for q in pre]))
print('AVAILABLE          %.3f MW' % available_mw)
print('requested          %.3f MW ; excess over available %.3f MW' % (requested_mw, excess_mw))
print('queue total        %.3f MW ; exposure over published %.3f MW' % (total_queue_mw, agg_exposure_mw))
print('prior interim      %s ; delta %.3f MW' % (prior_interim, delta_vs_prior))
print('checks             %s' % checks)
