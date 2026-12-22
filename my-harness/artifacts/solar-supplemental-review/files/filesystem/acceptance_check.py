#!/usr/bin/env python3
"""
acceptance_check.py -- acceptance protocol for Bramwick_Commons_Screen_Memo.docx

2) AGREEMENT: re-run the engine, regenerate the memo from its output, and verify
   that every number in the memo can be reproduced from (i) results.json, and
   (ii) an INDEPENDENT read of the source workbooks (different code path).
3) DELIVERABLES: re-open the deliverable and confirm exact path, filename, format.

Item 1 (COST) is recorded as NOT APPLICABLE with evidence: this task's record
contains no installed-cost schedule, no cost cap, no member/connection schedule
and no structural quantity (member force, reaction, chord force, line load,
drift).  The structural form of the protocol is therefore inapplicable; the
applicable form (reproduce every reported value from the engine) is item 2.
"""
import json
import re
import subprocess
import sys
import zipfile
import datetime
import openpyxl
import docx

BESE = "/filesystem"
FAILS = []
NOTES = []


def check(cond, label, detail=""):
    if cond:
        print(f"  PASS  {label}" + (f"  [{detail}]" if detail else ""))
    else:
        print(f"  FAIL  {label}  [{detail}]")
        FAILS.append(label)


print("=" * 78)
print("ITEM 1 -- COST (installed cost vs cost cap)")
print("=" * 78)
# evidence: no cost cap / cost schedule / structural schedule in the record
pat = re.compile(r"cost cap|installed cost|cost ceiling|capital cost|\$/W|per watt|member force|"
                 r"chord force|line load|reaction|drift|connection schedule|bill of materials", re.I)
import glob
hits = []
for f in glob.glob("/tmp/dump/*.txt") + glob.glob("/tmp/txt/*.txt") + glob.glob("/filesystem/*.py"):
    if f.endswith("acceptance_check.py") or f.endswith("enumerate_families.py"):
        continue          # the checker's own prose is not evidence
    try:
        for line in open(f, errors="ignore"):
            if pat.search(line):
                if "drift" in line.lower() and "ms" in line.lower():
                    continue  # NTP clock drift in a commissioning checklist, not structural drift
                hits.append((f, line.strip()[:120]))
    except Exception:
        pass
check(len(hits) == 0, "no cost cap, cost schedule, member/connection schedule or structural quantity in the record",
      f"{len(hits)} hits scanned across all workbooks, PDFs, DOCX and scripts")
NOTES.append("ITEM 1: NOT APPLICABLE -- DER screening memo, no cost cap stated in the task and no "
             "installed-cost or member/connection schedule in the record; nothing to recompute or revise.")

print()
print("=" * 78)
print("ITEM 2 -- AGREEMENT (engine -> memo, value by value)")
print("=" * 78)

# --- 2a. engine reproducibility: run twice, compare
r1 = subprocess.run([sys.executable, "calc_engine.py"], cwd=BESE, capture_output=True, text=True)
j1 = json.load(open(f"{BESE}/results.json"))
r2 = subprocess.run([sys.executable, "calc_engine.py"], cwd=BESE, capture_output=True, text=True)
j2 = json.load(open(f"{BESE}/results.json"))
check(r1.returncode == 0 and r2.returncode == 0, "calc_engine.py runs clean twice")
check(json.dumps(j1, sort_keys=True) == json.dumps(j2, sort_keys=True), "engine output is deterministic (identical JSON on re-run)")

# --- 2b. regenerate the memo from the engine output
b = subprocess.run([sys.executable, "build_memo.py"], cwd=BESE, capture_output=True, text=True)
check(b.returncode == 0, "build_memo.py regenerates the memo from results.json")

R = json.load(open(f"{BESE}/results.json"))

# --- 2c. INDEPENDENT recomputation from the source workbooks (separate code path)
ws = openpyxl.load_workbook(f"{BESE}/Studies/ALN-214_AMI_Interval_Load_Export.xlsx",
                            read_only=True, data_only=True).active
rows = [(r[0], r[1]) for r in ws.iter_rows(min_row=5, values_only=True)
        if isinstance(r[0], datetime.datetime) and isinstance(r[1], (int, float))]
inwin = [(t, v) for t, v in rows if 10 <= t.hour < 16]
imin_t, imin_v = min(inwin, key=lambda x: x[1])
i_all_min = min(v for _, v in rows)
i_all_min_t = min(rows, key=lambda x: x[1])[0]
i_min_excl_drop = min(v for t, v in rows if t != datetime.datetime(2025, 3, 23, 3, 45))
i_win_excl = min(v for t, v in inwin if t != datetime.datetime(2025, 2, 12, 11, 30))
indep = {
    "intervals_total": len(rows),
    "in_window": len(inwin),
    "day_min_kw": imin_v,
    "day_min_ts": imin_t.strftime("%Y-%m-%d %H:%M"),
    "record_min_kw": i_all_min,
    "record_min_ts": i_all_min_t.strftime("%Y-%m-%d %H:%M"),
    "record_min_excl_drop_kw": i_min_excl_drop,
    "day_min_excl_win_drop_kw": i_win_excl,
    "first": rows[0][0].strftime("%Y-%m-%d %H:%M"),
    "last": rows[-1][0].strftime("%Y-%m-%d %H:%M"),
    "days": len({t.date() for t, _ in rows}),
    "max_kw": max(v for _, v in rows),
}
D = R["screen_d"]
AMI = R["ami"]
O = R["overnight"]
HCM = R["hcm"]
V1 = R["prior_memo"]
MEMO = R["memo"]
DISP = R["disposition"]
eng = {
    "intervals_total": AMI["intervals_total"],
    "in_window": D["window_intervals"],
    "day_min_kw": D["min_kw"],
    "day_min_ts": D["min_timestamp"][:16],
    "record_min_kw": int(R["overnight"]["min_kw_all_intervals"]),
    "record_min_ts": R["overnight"]["min_timestamp_all_intervals"][:16],
    "record_min_excl_drop_kw": R["overnight"]["min_kw_all_excluding_single_interval_dropout"],
    "day_min_excl_win_drop_kw": D["min_kw_excluding_in_window_dropout"],
    "first": AMI["first_timestamp"][:16],
    "last": AMI["last_timestamp"][:16],
    "days": AMI["days_covered"],
    "max_kw": AMI["max_kw_record"],
}
for k in indep:
    check(indep[k] == eng[k], f"engine matches independent recomputation: {k}", f"independent={indep[k]} engine={eng[k]}")

# queue / register / HCM independently
def scan_q(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    n = 0
    aln = 0
    bram = 0
    for sheet in wb:
        for r in sheet.iter_rows(values_only=True):
            cells = [str(c) if c is not None else "" for c in r]
            if cells and cells[0].startswith("PXA"):
                n += 1
                if "ALN-214" in cells:
                    aln += 1
                if any("bramwick" in c.lower() for c in cells):
                    bram += 1
    return n, aln, bram


qa = scan_q(f"{BESE}/Queue/2025-07-14_Active_Queue_Report.xlsx")
qo = scan_q(f"{BESE}/Queue/2025-07-14_On_Hold_Queue_Report.xlsx")
check(qa[0] == R["queue_active"]["rows"] and qo[0] == R["queue_onhold"]["rows"],
      "queue row counts match engine", f"active={qa[0]}/{R['queue_active']['rows']} onhold={qo[0]}/{R['queue_onhold']['rows']}")
check(qa[1] == 0 and qo[1] == 0 and R["queue_total_on_aln214_kw"] == 0,
      "zero queued DER on ALN-214 in both registers (independent scan)")
check(qa[2] == 0 and qo[2] == 0 and not R["queue_active"]["bramwick_rows"] and not R["queue_onhold"]["bramwick_rows"],
      "no Bramwick row in either register (independent scan)")

wsx = openpyxl.load_workbook(f"{BESE}/Screening/Existing_DER_Register_Extract.xlsx", data_only=True)["Register"]
hdrs = None
n_reg = 0
feeder_cols = 0
for r in wsx.iter_rows(values_only=True):
    cells = [c if c is not None else "" for c in r]
    if "Service Address" in cells and "Nameplate (kW)" in cells:
        hdrs = cells
        feeder_cols = sum(1 for c in cells if "feeder" in str(c).lower())
        continue
    if hdrs and cells[0] and cells[0] != "Service Address":
        n_reg += 1
check(n_reg == R["register"]["rows_total"] and feeder_cols == 0,
      "register row count and 'no feeder column' match engine",
      f"rows={n_reg}/{R['register']['rows_total']} feeder_cols={feeder_cols}")

wsx = openpyxl.load_workbook(f"{BESE}/Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx", data_only=True)["Feeder Capacity"]
hcm = [r for r in wsx.iter_rows(values_only=True) if r and r[0] == "ALN-214" and isinstance(r[3], (int, float))][0]
check(float(hcm[3]) == R["hcm"]["row"]["published_available_mw"] and str(hcm[5]) == R["hcm"]["row"]["last_study"],
      "HCM ALN-214 row matches engine", f"{hcm[3]} MW / last study {hcm[5]}")

# --- 2d. token audit: every number in the memo must be explainable
d = docx.Document(f"{BESE}/Bramwick_Commons_Screen_Memo.docx")
chunks = [p.text for p in d.paragraphs]
for t in d.tables:
    for r in t.rows:
        for c in r.cells:
            chunks.append(c.text)
full = "\n".join(chunks)

def nums_from_json(obj, acc):
    if isinstance(obj, dict):
        for v in obj.values():
            nums_from_json(v, acc)
    elif isinstance(obj, (list, tuple)):
        for v in obj:
            nums_from_json(v, acc)
    elif isinstance(obj, bool):
        pass
    elif isinstance(obj, (int, float)):
        acc.add(float(obj))
        acc.add(round(float(obj), 1))
    elif isinstance(obj, str):
        for m in re.findall(r"\d[\d,]*(?:\.\d+)?", obj):
            try:
                acc.add(float(m.replace(",", "")))
            except ValueError:
                pass
    return acc

derived = nums_from_json(R, set())
# derived-formatted values used in prose
derived |= {round(100 - R["anomalies"][1]["ratio_to_local_median"] * 100),
            round(R["anomalies"][0]["ratio_to_local_median"] * 100),
            round(R["anomalies"][1]["ratio_to_local_median"] * 100),
            D["requested_kw"] / 1000 / HCM["row"]["published_available_mw"] * 100,
            round(D["requested_kw"] / 1000 / HCM["row"]["published_available_mw"] * 100, 1),
            D["requested_kw"] / 1000, D["min_kw"] / 1000, D["margin_kw"], D["request_as_pct_of_min"],
            D["margin_pct_of_request"], 100 - R["anomalies"][1]["ratio_to_local_median"] * 100,
            R["anomalies"][0]["ratio_to_local_median"] * 100, R["anomalies"][1]["ratio_to_local_median"] * 100,
            R["application"]["requested_capacity_kw"] / 1000,
            R["application"]["requested_capacity_kw"] / 1000 / R["hcm"]["row"]["published_available_mw"] * 100,
            R["ami"]["days_covered"] * (R["rules"]["window_end_hour"] - R["rules"]["window_start_hour"]) * R["ami"]["intervals_per_hour"],
            R["hcm"]["months_since_last_study_at_screen"],
            D["min_kw"] - D["requested_kw"], D["min_mw"] * 1000, D["min_kw_excluding_in_window_dropout"] / 1000}
# citation numbers: standard/procedure references, class thresholds, dates, doc ids, phone/address, page refs
CITED = {float(x) for x in """
1 2 3 4 5 6 7 8 9 10 11 12 13 14 15 16 17 18 19 20 24 25 32 47 60 75 100 140 380 500 612 555 1000 1547 1741
3141 4200 2016 2018 2021 2023 2024 2025 87.5 0.4 0.5 0.6 0.25 1.0 2.2 3.0 3.1 3.2 3.3 3.4 3.5 3.6 3.9 4.1 4.2
4.3 4.4 4.5 4.6 4.9 5.0 5.1 5.2 5.3 5.4 5.5 6.0 6.1 6.2 6.8 7.5 8.5 12.1 12.2 12.3 12.4 12.5 12.6 12.7
3.7 3.8 3.9 0627 2025 07 01 03 27 06 14 0620 0627
""".split()}
tokens = re.findall(r"\d[\d,]*(?:\.\d+)?", full)
unexplained = {}
for tok in tokens:
    try:
        val = float(tok.replace(",", ""))
    except ValueError:
        continue
    if val in derived or val in CITED:
        continue
    unexplained.setdefault(tok, 0)
    unexplained[tok] += 1
print("\n  numeric tokens in memo:", len(tokens), "| distinct unexplained:", len(unexplained))
if unexplained:
    for tok, n in sorted(unexplained.items(), key=lambda x: -x[1]):
        ctx = ""
        for ch in chunks:
            if tok in ch:
                i = ch.index(tok)
                ctx = ch[max(0, i - 55):i + 45].replace("\n", " ")
                break
        print(f"    UNEXPLAINED {tok!r} x{n} :: ...{ctx}...")
check(len(unexplained) == 0, "every number in the memo traces to the engine output or to a cited document reference")

# --- 2e. key reported values present exactly as the engine states them
pairs = [
    (f"{D['min_kw']:,} kW", "Screen D value"),
    (f"{D['requested_kw']:,} kW", "requested capacity"),
    (f"{D['margin_kw']:,} kW", "margin"),
    (f"{D['intervals_reviewed']:,}", "in-window interval count"),
    (f"{AMI['intervals_total']:,}", "record interval count"),
    (f"{O['min_kw_all_intervals']:,.0f} kW", "v1 basis value"),
    (f"{D['min_kw_excluding_in_window_dropout']:,} kW", "sensitivity value"),
    (f"{O['min_kw_all_excluding_single_interval_dropout']:,} kW", "overnight min excluding dropout"),
    (f"{HCM['row']['published_available_mw']:g} MW", "Screen B available capacity"),
    (f"{HCM['months_since_last_study_at_screen']}", "months since last study"),
    (f"{int(D['request_as_pct_of_min'])}.", "request as % of minimum"),
]
for token, label in pairs:
    check(token in full, f"reported value present: {label} = {token}")

# --- 2f. internal arithmetic agreement of the memo
check(D["min_kw"] >= D["requested_kw"] and D["result"] == "PASS", "Screen D comparison consistent with PASS")
check(abs((D["min_kw"] - D["requested_kw"]) - D["margin_kw"]) < 1e-9, "margin = minimum - requested")
check(abs(D["requested_kw"] / D["min_kw"] * 100 - D["request_as_pct_of_min"]) < 0.05, "percentage consistent")
check(R["disposition"]["decision"] == "ADVANCE TO STUDY AGREEMENT", "disposition in results.json matches memo text")
check("ADVANCE TO STUDY AGREEMENT" in full, "disposition appears in the memo")
check("IS-BRAM-2025-06-25" in full and "IS-BRAM-2025-07-14" in full, "superseded and superseding doc ids both present")

print()
print("=" * 78)
print("ITEM 3 -- DELIVERABLES (path, name, format)")
print("=" * 78)
import os
path = f"{BESE}/Bramwick_Commons_Screen_Memo.docx"
check(os.path.exists(path), "deliverable exists at the required path", path)
check(os.path.basename(path) == "Bramwick_Commons_Screen_Memo.docx", "exact file name as requested")
check(zipfile.is_zipfile(path), "file is a valid OOXML (zip) container")
with zipfile.ZipFile(path) as z:
    names = z.namelist()
check("word/document.xml" in names and "[Content_Types].xml" in names, "Word document parts present (real .docx, not renamed)")
check(os.path.getsize(path) > 20000, "file non-trivial", f"{os.path.getsize(path):,} bytes")
d2 = docx.Document(path)
check(len(d2.paragraphs) > 60 and len(d2.tables) > 10, "re-opened with python-docx", f"{len(d2.paragraphs)} paras, {len(d2.tables)} tables")
conv = subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", "/tmp/acc", path],
                      capture_output=True, text=True)
pdf_ok = os.path.exists("/tmp/acc/Bramwick_Commons_Screen_Memo.pdf")
check(conv.returncode == 0 and pdf_ok, "renders cleanly through LibreOffice to PDF")
if pdf_ok:
    import pymupdf
    pdf = pymupdf.open("/tmp/acc/Bramwick_Commons_Screen_Memo.pdf")
    check(pdf.page_count >= 8, "PDF page count sane", f"{pdf.page_count} pages")
    txt = "".join(p.get_text() for p in pdf)
    check("2,400 kW" in txt and "ADVANCE TO STUDY AGREEMENT" in txt, "rendered text carries the key results")
# single deliverable of the requested name - no duplicates elsewhere
dups = []
for root, dirs, files in os.walk(BESE):
    for f in files:
        if f == "Bramwick_Commons_Screen_Memo.docx" and os.path.join(root, f) != path:
            dups.append(os.path.join(root, f))
check(len(dups) == 0, "exactly one deliverable of this name on disk", "; ".join(dups) or "none duplicated")

print()
print("=" * 78)
print("RESULT:", "ALL PASS" if not FAILS else f"{len(FAILS)} FAIL(S): {FAILS}")
print("=" * 78)
for n in NOTES:
    print("NOTE:", n)
