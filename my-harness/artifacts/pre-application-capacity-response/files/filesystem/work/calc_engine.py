#!/usr/bin/env python3
"""
calc_engine.py — single source of truth for the Feeder ALN-108 pre-application
capacity determination (Northline Renewables LLC, request dated 07/02/2025).

Every number reported in the response letter / determination record is produced
here and written to work/results.json. Nothing is typed into the deliverable by
hand.

Inputs (all from the project record, as it stands at 07/14/2025):
  Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx   published available capacity
  Queue/2025-07-14_Active_Queue_Report.xlsx              queue entries on ALN-108
  Planning/2024-10-15_ALN-108_Planning_Study.docx        interim netted figure
  Planning/2025-07-02_PreApp_Request_ALN-108.pdf         requested capacity
  Queue/2025-07-14_On_Hold_Queue_Report.xlsx             held entries (must not be netted twice)
  Queue/Withdrawal_Notice_Log.xlsx                       withdrawals (release headroom)
  Screening/Existing_DER_Register_Extract.xlsx           in-service DER on the feeder
"""
import json, re, datetime, os
import openpyxl, pymupdf, docx

ROOT = "/filesystem"
OUT  = os.path.join(ROOT, "work", "results.json")
FEEDER = "ALN-108"
PUB_DATE = datetime.date(2024, 5, 15)          # HCM-2024-Q2 publication date
ASOF     = datetime.date(2025, 7, 14)          # record cut-off for the response
REQ_DATE = datetime.date(2025, 7, 2)

# ---------------------------------------------------------------- helpers
def mw(cell):
    """Parse '900 kW' / '1.4 MW' / '1.2 MW' / numeric -> MW float."""
    if isinstance(cell, (int, float)):
        return float(cell)
    s = str(cell).strip().replace(",", "")
    m = re.match(r"^([0-9.]+)\s*(kW|MW)$", s, re.I)
    if not m:
        raise ValueError("unparsable capacity: %r" % cell)
    v = float(m.group(1))
    return v/1000.0 if m.group(2).lower() == "kw" else v

def kw(x):  # convenience
    return round(x*1000.0, 1)

# ---------------------------------------------------------------- 1. published value
wb = openpyxl.load_workbook(os.path.join(ROOT, "Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx"),
                            data_only=True)
title = {r[0]: r[1] for r in wb["Title Block"].iter_rows(values_only=True) if r[0]}
rows = [r for r in wb["Feeder Capacity"].iter_rows(values_only=True)]
pub = None
for r in rows:
    if r[0] == FEEDER and isinstance(r[3], (int, float)):
        pub = dict(feeder=r[0], substation=r[1], kv=r[2], published_mw=float(r[3]),
                   category=r[4], last_study=r[5])
assert pub, "ALN-108 not found in the published map"
pub["doc_no"] = title["Document control"]
pub["published_label"] = title["Published"]
pub["refresh_commitment"] = title["Refresh commitment"]
pub["refresh_priority"] = title["Refresh prioritization criteria"]
pub["applicability"] = title["Applicability"]

# ---------------------------------------------------------------- 2. queue activity
def load_queue(path, sheet, cap_col, feeder_col, date_col, status_col, cust=1, name=2, pid=0):
    w = openpyxl.load_workbook(os.path.join(ROOT, path), data_only=True)
    ws = w[sheet]
    it = ws.iter_rows(values_only=True)
    hdr = next(it)
    out = []
    while True:
        try: r = next(it)
        except StopIteration: break
        if r[pid] is None: continue
        if str(r[feeder_col]).strip() != FEEDER:
            # on-hold export has no feeder column; handled separately
            continue
        d = r[date_col]
        d = d.date() if isinstance(d, datetime.datetime) else (d if isinstance(d, datetime.date) else None)
        out.append(dict(project_id=r[pid], customer=r[cust], site=r[name],
                        capacity_mw=mw(r[cap_col]), capacity_as_filed=str(r[cap_col]),
                        queue_date=d.isoformat() if d else None,
                        status=r[status_col]))
    return out

aq = load_queue("Queue/2025-07-14_Active_Queue_Report.xlsx", "Active Queue",
                cap_col=3, feeder_col=4, date_col=5, status_col=6)
for e in aq:
    d = datetime.date.fromisoformat(e["queue_date"])
    e["post_publication"] = d > PUB_DATE

# on-hold export (columns: id, customer, site, capacity kW, reason, hold start) — no feeder column,
# so scan for the ALN-108 project ids to confirm none of them is on hold.
w = openpyxl.load_workbook(os.path.join(ROOT, "Queue/2025-07-14_On_Hold_Queue_Report.xlsx"), data_only=True)
hold_ids = {r[0] for r in w["Holds"].iter_rows(values_only=True) if r[0]}
on_hold_on_feeder = [e["project_id"] for e in aq if e["project_id"] in hold_ids]

# withdrawal log
w = openpyxl.load_workbook(os.path.join(ROOT, "Queue/Withdrawal_Notice_Log.xlsx"), data_only=True)
ws = w["Withdrawal Notice Log"]
withdrawn_ids = {r[0] for r in ws.iter_rows(values_only=True)
                 if r[0] and str(r[0]).startswith("PXA-")}
withdrawn_on_feeder = [e["project_id"] for e in aq if e["project_id"] in withdrawn_ids]

# existing-DER register (in-service, not queue)
w = openpyxl.load_workbook(os.path.join(ROOT, "Screening/Existing_DER_Register_Extract.xlsx"), data_only=True)
existing_hits = []
for r in w["Register"].iter_rows(values_only=True):
    s = " ".join(str(c) for c in r if c is not None)
    if FEEDER in s or "Elderpine" in s:
        existing_hits.append(r)

pre  = [e for e in aq if not e["post_publication"]]
post = [e for e in aq if e["post_publication"]]
pre_mw  = round(sum(e["capacity_mw"] for e in pre), 4)
post_mw = round(sum(e["capacity_mw"] for e in post), 4)

# ---------------------------------------------------------------- 3. interim planning study
d = docx.Document(os.path.join(ROOT, "Planning/2024-10-15_ALN-108_Planning_Study.docx"))
tables = [[[c.text.strip() for c in row.cells] for row in t.rows] for t in d.tables]
baseline_tbl = tables[0]
queue_tbl    = tables[1]
base_row = next(r for r in baseline_tbl if r[0] == "Published available capacity")
pub_from_memo = float(base_row[1].split()[0])
q_row = next(r for r in queue_tbl if r[1] == FEEDER)
memo_queue_date = q_row[0]; memo_queue_mw = mw(q_row[2]); memo_queue_cat = q_row[3]
interim_text = next(p.text for p in d.paragraphs if "Interim available capacity:" in p.text)
interim_mw = float(re.search(r"=\s*([0-9.]+)\s*MW", interim_text).group(1))
memo_date = datetime.date(2024, 10, 15)
memo_adds_after = [e for e in aq if datetime.date.fromisoformat(e["queue_date"]) > memo_date]

# ---------------------------------------------------------------- 4. the request
doc = pymupdf.open(os.path.join(ROOT, "Planning/2025-07-02_PreApp_Request_ALN-108.pdf"))
req_text = "\n".join(p.get_text() for p in doc)
# the PDF prints the field-label column and the value column as separate text blocks,
# so the values are located by their own labels in the "Additional information" table.
req_ac_mw  = float(re.search(r"Nameplate AC \(interconnection\s*\n\s*request\)\s*\n\s*([0-9.]+) MW-AC",
                             req_text).group(1))
req_dc_mw  = float(re.search(r"Nameplate DC\s*\n\s*approximately ([0-9.]+) MW-DC", req_text).group(1))
req_field  = float(re.search(r"13\.2 kV distribution segment\s*\n\s*([0-9.]+) MW\s*\n", req_text).group(1))
assert req_ac_mw == req_field, "requested-capacity field and AC nameplate disagree"
req_mw = req_ac_mw
req_feeder = re.search(r"Pre-Application Request - 3 MW project on Feeder (ALN-\d+)", req_text).group(1)
assert req_feeder == FEEDER

# ---------------------------------------------------------------- 5. determination
available_mw = round(pub["published_mw"] - post_mw, 4)
shortfall_mw = round(req_mw - available_mw, 4)
util_ratio   = round(req_mw / available_mw, 4)            # request as multiple of remaining headroom
pct_available= round(100.0*available_mw/req_mw, 2)        # % of the request that is covered
memo_vs_now  = round(interim_mw - available_mw, 4)        # amount by which the memo is stale
pub_age_days = (ASOF - PUB_DATE).days
quarters_due = 0
q = PUB_DATE
while True:                                              # quarterly refresh cycles elapsed
    y, m = q.year, q.month + 3
    while m > 12: m -= 12; y += 1
    q = datetime.date(y, m, min(q.day, 28))
    if q <= ASOF: quarters_due += 1
    else: break
confirm_3mw = available_mw >= req_mw

res = dict(
    feeder=FEEDER, as_of=ASOF.isoformat(), request_date=REQ_DATE.isoformat(),
    published=pub, publication_date=PUB_DATE.isoformat(),
    queue_entries=aq, pre_publication=pre, post_publication=post,
    pre_publication_mw=pre_mw, post_publication_mw=post_mw,
    total_queued_mw=round(pre_mw+post_mw, 4),
    on_hold_on_feeder=on_hold_on_feeder, withdrawn_on_feeder=withdrawn_on_feeder,
    existing_der_hits=existing_hits,
    interim_memo=dict(doc_no="PLN-ALN-108-2024-10", date=memo_date.isoformat(),
                      baseline_mw=pub_from_memo, queue_date=memo_queue_date,
                      queue_mw=memo_queue_mw, queue_category=memo_queue_cat,
                      interim_mw=interim_mw, interim_text=interim_text,
                      queue_adds_after_memo=memo_adds_after),
    request=dict(feeder=req_feeder, mw=req_mw, dc_mw=req_dc_mw, kw=kw(req_mw), dc_kw=kw(req_dc_mw) if req_dc_mw else None),
    determination=dict(
        available_mw=available_mw, available_kw=kw(available_mw),
        shortfall_mw=shortfall_mw, shortfall_kw=kw(shortfall_mw),
        utilisation_ratio=util_ratio, pct_of_request_available=pct_available,
        memo_vs_now_mw=memo_vs_now,
        confirm_3mw=confirm_3mw,
        call=("CONFIRMED" if confirm_3mw else "NOT CONFIRMED"),
        published_age_days=pub_age_days, refresh_cycles_elapsed=quarters_due,
        request_ratio_to_published=round(req_mw/pub["published_mw"], 4),
    ),
    reconciliation=None,   # built below from the queue records
)
recon = [dict(item="Published available capacity, HCM-2024-Q2, dated %s" % PUB_DATE.strftime("%m/%d/%Y"),
              mw=pub["published_mw"], component=True)]
for e in sorted(post, key=lambda x: x["queue_date"]):
    recon.append(dict(item="- %s %s, %.2f MW, queued %s (post-publication queue entry)"
                           % (e["project_id"], e["customer"], e["capacity_mw"],
                              datetime.date.fromisoformat(e["queue_date"]).strftime("%m/%d/%Y")),
                      mw=-e["capacity_mw"], component=True, project_id=e["project_id"]))
recon.append(dict(item="= Available capacity for a new pure-generation request, as of %s"
                       % ASOF.strftime("%m/%d/%Y"), mw=available_mw, component=False))
recon.append(dict(item="Requested project capacity, Northline Renewables LLC, request dated %s"
                       % REQ_DATE.strftime("%m/%d/%Y"), mw=-req_mw, component=False))
recon.append(dict(item="= Capacity requested in excess of available headroom", mw=-shortfall_mw, component=False))
res["reconciliation"] = recon
os.makedirs(os.path.dirname(OUT), exist_ok=True)
json.dump(res, open(OUT, "w"), indent=1, default=str)

# ---------------------------------------------------------------- 6. sanity checks
checks = []
checks.append(("published value identical in map export and planning memo",
               abs(pub["published_mw"] - pub_from_memo) < 1e-9))
checks.append(("planning memo queue entry == the queue record for that project",
               any(abs(e["capacity_mw"] - memo_queue_mw) < 1e-9 and e["queue_date"] ==
                   datetime.datetime.strptime(memo_queue_date, "%m/%d/%Y").date().isoformat() for e in aq)))
checks.append(("memo arithmetic reproduces its own interim figure",
               abs((pub_from_memo - memo_queue_mw) - interim_mw) < 1e-9))
checks.append(("no ALN-108 entry is on hold (would not reduce headroom twice)",
               on_hold_on_feeder == []))
checks.append(("no ALN-108 entry has a withdrawal notice on file",
               withdrawn_on_feeder == []))
components = [r["mw"] for r in res["reconciliation"] if r.get("component")]
checks.append(("reconciliation components (published - queue additions) equal the available figure",
               abs(sum(components) - available_mw) < 1e-9))
checks.append(("available + shortfall == requested",
               abs((available_mw + shortfall_mw) - req_mw) < 1e-9))
checks.append(("0.8 MW available < 3.0 MW requested", available_mw < req_mw))
print("=== ALN-108 DETERMINATION ===")
print("published %.4f MW (%s)  post-publication queue %.4f MW  ->  available %.4f MW"
      % (pub["published_mw"], PUB_DATE, post_mw, available_mw))
print("requested %.2f MW -> shortfall %.2f MW; call: %s" % (req_mw, shortfall_mw, res["determination"]["call"]))
print("pre-publication queue %.4f MW (not re-netted)" % pre_mw)
print("interim memo %.2f MW (%s) is %.2f MW stale; queue adds after memo: %s"
      % (interim_mw, memo_date, memo_vs_now, [e["project_id"] for e in memo_adds_after]))
print("published figure age %d days; %d quarterly refresh cycles elapsed" % (pub_age_days, quarters_due))
for name, ok in checks:
    print(("  PASS " if ok else "  FAIL ") + name)
assert all(ok for _, ok in checks), "sanity check failed"
print("wrote", OUT)
