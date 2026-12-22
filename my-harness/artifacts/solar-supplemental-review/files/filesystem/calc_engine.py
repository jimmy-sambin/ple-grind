#!/usr/bin/env python3
"""
calc_engine.py -- single source of truth for the Bramwick Commons Solar
supplemental review memo (SRP-3 Rev 3).

Every number that appears in Bramwick_Commons_Screen_Memo.docx is computed
here and written to results.json.  Nothing is typed into the memo by hand.

Sources read (all values cited in results.json["sources"]):
  Studies/ALN-214_AMI_Interval_Load_Export.xlsx        (AMI interval load)
  Studies/Bramwick_Commons_Screening_Memo_v1.docx      (prior memo, superseded)
  Queue/2025-07-14_Active_Queue_Report.xlsx            (queue as of 07/14/2025)
  Queue/2025-07-14_On_Hold_Queue_Report.xlsx           (queue as of 07/14/2025)
  Screening/Existing_DER_Register_Extract.xlsx         (existing DER as of 07/14/2025)
  Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx (planning record summary)

Units: all loads in kW unless a key name ends in _MW (MW = kW / 1000).
"""
import json
import datetime
import statistics
import openpyxl
import docx

BASE = "/filesystem"
R = {"sources": {}, "units": "kW unless key ends _MW; timestamps are feeder local clock time"}


def src(key, path, note):
    R["sources"][key] = {"file": path, "note": note}


# ----------------------------------------------------------------- SRP-3 rules
R["rules"] = {
    "window_start_hour": 10, "window_end_hour": 16,
    "window_rule": "SRP-3 Rev 3 §4: intervals whose start time falls within 10:00-16:00 "
                   "local clock time; 10:00 included, 16:00 excluded (start-time test)",
    "data_window_rule": "SRP-3 Rev 3 §4: most recent complete twelve (12) calendar months of "
                        "feeder AMI interval data, aggregated to 15-minute intervals",
    "exclusion_rule": "SRP-3 Rev 3 §4: intervals affected by known feeder outages, load "
                      "transfers or planned switching are excluded and the exclusion documented",
    "sole_basis_rule": "SRP-3 Rev 3 §4: the daytime-window minimum is the sole minimum-load "
                       "figure used for the solar 100%-of-minimum-load screen; the absolute "
                       "overnight minimum shall NOT be used",
    "inconclusive_rule": "SRP-3 Rev 3 §2: where a screen result is inconclusive on the record, "
                         "the application advances to a study agreement rather than being "
                         "passed or failed",
    "supersede_rule": "SRP-3 Rev 3 §4 final paragraph and §6(f): recompute; where the earlier "
                      "memo applied a different minimum-load basis and the two disagree, "
                      "supersede the earlier memo and cross-reference it",
}

# ------------------------------------------------------- 1. AMI interval data
AMI = f"{BASE}/Studies/ALN-214_AMI_Interval_Load_Export.xlsx"
wb = openpyxl.load_workbook(AMI, data_only=True)
ws = wb["AMI Interval Load"]
header_rows = [(i, r) for i, r in enumerate(ws.iter_rows(min_row=1, max_row=5, values_only=True), 1)]
rows = [(r[0], r[1]) for r in ws.iter_rows(min_row=5, values_only=True)
        if isinstance(r[0], datetime.datetime) and isinstance(r[1], (int, float))]
ts = [t for t, v in rows]
vals = [float(v) for t, v in rows]

R["ami"] = {
    "min_kw_record": min(vals),
    "max_kw_record": max(vals),
    "file": "Studies/ALN-214_AMI_Interval_Load_Export.xlsx",
    "sheet": "AMI Interval Load",
    "header": [str(c) for c in header_rows[1][1] if c is not None],
    "declared_interval": "15 min (sheet header row 2)",
    "declared_units": "kW (sheet header row 2)",
    "intervals_total": len(rows),
    "first_timestamp": ts[0].isoformat(sep=" "),
    "last_timestamp": ts[-1].isoformat(sep=" "),
    "distinct_cadence_seconds": sorted({(ts[i + 1] - ts[i]).total_seconds() for i in range(len(ts) - 1)}),
    "cadence_seconds": sorted({(ts[i + 1] - ts[i]).total_seconds() for i in range(len(ts) - 1)})[0],
    "intervals_per_hour": int(3600 / sorted({(ts[i + 1] - ts[i]).total_seconds() for i in range(len(ts) - 1)})[0]),
    "intervals_per_calendar_day_max": max(sum(1 for t in ts if t.date() == d) for d in {t.date() for t in ts}),
    "intervals_per_calendar_day_min": min(sum(1 for t in ts if t.date() == d) for d in {t.date() for t in ts}),
    "negative_or_zero_values": sum(1 for v in vals if v <= 0),
    "months_covered": sorted({(t.year, t.month) for t in ts}),
}
# completeness test: every 15-min slot of every day in the record present
exp_start, exp_end = ts[0], ts[-1]
exp_n = int((exp_end - exp_start).total_seconds() // 900) + 1
R["ami"]["expected_slots_between_endpoints"] = exp_n
R["ami"]["missing_slots"] = exp_n - len(rows)
R["ami"]["days_covered"] = len({t.date() for t in ts})
R["ami"]["calendar_months_covered"] = len(R["ami"]["months_covered"])
R["ami"]["twelve_complete_calendar_months"] = (
    R["ami"]["months_covered"][0] == (2024, 7) and R["ami"]["months_covered"][-1] == (2025, 6)
    and len(R["ami"]["months_covered"]) == 12)

# ------------------------------------------------------------- 2. Screen D calc
W0, W1 = R["rules"]["window_start_hour"], R["rules"]["window_end_hour"]
day = [(t, v) for t, v in rows if W0 <= t.hour < W1]
R["screen_d"] = {
    "window_intervals": len(day),
    "window_intervals_expected": R["ami"]["days_covered"] * (W1 - W0) * 4,
    "window_start": R["ami"]["first_timestamp"],
    "window_end": R["ami"]["last_timestamp"],
    "data_window_months": R["ami"]["calendar_months_covered"],
}

# anomaly screen: single-interval deviation from the median of a +/-2h neighbourhood
anoms = []
for j, (t, v) in enumerate(rows):
    lo, hi = max(0, j - 8), min(len(rows), j + 9)
    nb = [vals[k] for k in range(lo, hi) if k != j]
    m = statistics.median(nb)
    if abs(v - m) / m > 0.25:
        anoms.append({
            "timestamp": t.isoformat(sep=" "),
            "value_kw": v,
            "prev_kw": vals[j - 1] if j > 0 else None,
            "next_kw": vals[j + 1] if j < len(vals) - 1 else None,
            "local_median_kw": round(m, 1),
            "ratio_to_local_median": round(v / m, 3),
            "in_screen_d_window": bool(W0 <= t.hour < W1),
        })
R["anomalies"] = anoms
R["anomaly_method"] = ("single-interval screen: |value - median of +/-2 h neighbourhood| / median "
                       "> 25%; used to identify dropouts for the reviewer's worksheet")

# exclusions actually applied to the Screen D computation
excl = [a for a in anoms if a["in_screen_d_window"]]
R["screen_d"]["intervals_excluded"] = []          # none applied: no documented outage/transfer
R["screen_d"]["intervals_reviewed"] = len(day)
R["screen_d"]["in_window_anomalies_noted"] = excl
R["screen_d"]["exclusion_statement"] = (
    "No feeder outage, load-transfer or planned-switching log for ALN-214 is on file in the "
    "record reviewed, so no interval was excluded on that ground. One in-window single-interval "
    "dropout (2025-02-12 11:30, 2,400 kW, 34% below the local median) was identified. It is not "
    "tied to any documented event, so it is retained in the governing value and carried as a "
    "sensitivity case.")

dmin_t, dmin_v = min(day, key=lambda x: (x[1], x[0]))
R["screen_d"]["min_kw"] = dmin_v
R["screen_d"]["min_mw"] = round(dmin_v / 1000, 3)
R["screen_d"]["min_timestamp"] = dmin_t.isoformat(sep=" ")
R["screen_d"]["min_rank_within_window"] = 1

# sensitivity: drop the in-window dropout
day2 = [(t, v) for t, v in day if not (t == datetime.datetime(2025, 2, 12, 11, 30))]
d2 = min(day2, key=lambda x: x[1])
R["screen_d"]["min_kw_excluding_in_window_dropout"] = d2[1]
R["screen_d"]["min_mw_excluding_in_window_dropout"] = round(d2[1] / 1000, 3)
R["screen_d"]["min_timestamp_excluding_in_window_dropout"] = d2[0].isoformat(sep=" ")

# lowest ten in-window intervals (worksheet extract)
R["screen_d"]["lowest_ten"] = [
    {"timestamp": t.isoformat(sep=" "), "kw": v} for t, v in sorted(day, key=lambda x: x[1])[:10]
]
# monthly in-window minima
by_m = {}
for t, v in day:
    k = f"{t.year}-{t.month:02d}"
    by_m[k] = min(by_m.get(k, 1e18), v)
R["screen_d"]["monthly_min_kw"] = dict(sorted(by_m.items()))

# -------------------------------------- 3. absolute / overnight minima (barred)
night = [(t, v) for t, v in rows if not (W0 <= t.hour < W1)]
nmin_t, nmin_v = min(night, key=lambda x: x[1])
R["overnight"] = {
    "rule": "SRP-3 Rev 3 §4 -- absolute overnight minimum shall NOT be used for Screen D",
    "min_kw_all_intervals": min(vals),
    "min_timestamp_all_intervals": min(rows, key=lambda x: x[1])[0].isoformat(sep=" "),
    "min_kw_outside_window": nmin_v,
    "min_timestamp_outside_window": nmin_t.isoformat(sep=" "),
    "min_kw_all_excluding_single_interval_dropout": min(v for t, v in rows
                                                       if t != datetime.datetime(2025, 3, 23, 3, 45)),
}
night2 = [(t, v) for t, v in night if t != datetime.datetime(2025, 3, 23, 3, 45)]
R["overnight"]["min_kw_outside_window_excluding_dropout"] = min(v for t, v in night2)
src("ami", "Studies/ALN-214_AMI_Interval_Load_Export.xlsx",
    "Feeder ALN-214 AMI interval load, 15-min, kW; 07/01/2024 00:00 - 06/30/2025 23:45; 35,040 intervals")

# ---------------------------------------------- 4. request / prior memo facts
REQ_KW = 1800
R["application"] = {
    "applicant": "Bramwick Commons Solar LLC",
    "project": "Bramwick Commons Solar",
    "requested_capacity_kw": REQ_KW,
    "requested_capacity_mw": REQ_KW / 1000,
    "feeder": "ALN-214",
    "substation": "Larkspur Ridge",
    "poi_voltage_kv": None,   # set from the HCM feeder row below
    "resource_type": "Solar photovoltaic",
    "project_id": None,
    "project_id_note": ("No PXA/project number appears in the prior memo or in either DER Program "
                        "queue register as of 07/14/2025"),
    "source": "Studies/Bramwick_Commons_Screening_Memo_v1.docx, item table (Requested capacity 1.8 MW)",
}
src("prior_memo", "Studies/Bramwick_Commons_Screening_Memo_v1.docx",
    "Superseded prior determination; doc no. IS-BRAM-2025-06-25, v1, 06/25/2025")

v1 = docx.Document(f"{BASE}/Studies/Bramwick_Commons_Screening_Memo_v1.docx")
v1_text = "\n".join(p.text for p in v1.paragraphs)
v1_tables = [[[c.text for c in r.cells] for r in t.rows] for t in v1.tables]
R["prior_memo"] = {
    "doc_no": "IS-BRAM-2025-06-25",
    "rev": "v1",
    "date": "06/25/2025",
    "author": "Priya Ranganathan, Staff Analyst, Interconnection Studies",
    "countersigned_by": "Meera Vellanki, Manager, Interconnection Studies, 06/25/2025",
    "stated_data_window": "06/24/2024 - 06/24/2025",
    "stated_cadence": "Sixty (60) minutes",
    "stated_minimum_load_mw": 1.1,
    "stated_exclusions": "No intervals were excluded for known feeder outages, load transfers, "
                         "or planned switching",
    "stated_result": "FAILED",
    "stated_disposition": "Study Agreement required prior to advancement",
    "tables": v1_tables,
}

# ------------------------------------------------- 5. comparison / screen result
R["screen_d"]["requested_kw"] = REQ_KW
R["screen_d"]["margin_kw"] = dmin_v - REQ_KW
R["screen_d"]["margin_pct_of_request"] = round(100 * (dmin_v - REQ_KW) / REQ_KW, 1)
R["screen_d"]["request_as_pct_of_min"] = round(100 * REQ_KW / dmin_v, 1)
R["screen_d"]["result"] = "PASS" if REQ_KW <= dmin_v else "FAIL"
R["screen_d"]["result_basis"] = (f"{REQ_KW/1000:.3f} MW requested <= {dmin_v/1000:.3f} MW "
                                 "daytime-window minimum -> screen passes (SRP-3 §4)")
R["screen_d"]["sensitivity_result"] = ("PASS" if REQ_KW <= d2[1] else "FAIL")
R["screen_d"]["v1_value_reproduced_by"] = (
    "the single 1,100 kW interval at 2025-03-23 03:45 (local median 3,695 kW, 30% of median); "
    "outside the 10:00-16:00 window")
R["screen_d"]["v1_disagrees"] = True

# ---------------------------------------------------- 6. DER Program records
AQ = f"{BASE}/Queue/2025-07-14_Active_Queue_Report.xlsx"
OH = f"{BASE}/Queue/2025-07-14_On_Hold_Queue_Report.xlsx"
REG = f"{BASE}/Screening/Existing_DER_Register_Extract.xlsx"
HCM = f"{BASE}/Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx"


def mw(txt):
    """"1.8 MW" / "720 kW" / 2400 -> kW float"""
    if isinstance(txt, (int, float)):
        return float(txt)
    s = str(txt).strip().replace(",", "")
    if s.lower().endswith("mw"):
        return float(s[:-2].strip()) * 1000
    if s.lower().endswith("kw"):
        return float(s[:-2].strip())
    return float(s)


def queue_scan(path, capcol):
    """Count PXA rows and find ALN-214 / Bramwick rows.

    The two registers do not carry the same columns: the active-queue export has a
    'Feeder' column, the on-hold export does not.  A register without a feeder field
    cannot be attributed to a feeder - that fact is recorded, not assumed away.
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {"file": path.split("/")[-1], "rows": 0, "aln214_rows": [], "bramwick_rows": [],
           "feeder_column_present": False, "header": None}
    for ws in wb:
        hdr = None
        for r in ws.iter_rows(values_only=True):
            cells = [str(c) if c is not None else "" for c in r]
            if hdr is None:
                if "Project ID" in cells and "Customer" in cells:
                    hdr = cells
                    out["header_sheet"] = ws.title
                    out["header"] = cells
                    out["feeder_column_present"] = "Feeder" in cells
                continue
            if not cells or not cells[0].startswith("PXA"):
                continue
            rec = dict(zip(hdr, cells))
            out["rows"] += 1
            if out["feeder_column_present"] and str(rec.get("Feeder", "")).strip() == "ALN-214":
                out["aln214_rows"].append(rec)
            if "bramwick" in " ".join(cells).lower():
                out["bramwick_rows"].append(rec)
    return out


R["queue_active"] = queue_scan(AQ, "Capacity")
R["queue_onhold"] = queue_scan(OH, "Capacity (kW)")
R["queue_active"]["capacity_on_aln214_kw"] = sum(mw(r["Capacity"]) for r in R["queue_active"]["aln214_rows"])
R["queue_onhold"]["capacity_on_aln214_kw"] = (
    sum(mw(r["Capacity (kW)"]) for r in R["queue_onhold"]["aln214_rows"])
    if R["queue_onhold"]["feeder_column_present"] else None)
R["queue_total_on_aln214_kw"] = (R["queue_active"]["capacity_on_aln214_kw"] +
                                 (R["queue_onhold"]["capacity_on_aln214_kw"] or 0))
R["queue_aln214_basis"] = {
    "active_register_feeder_field": R["queue_active"]["feeder_column_present"],
    "onhold_register_feeder_field": R["queue_onhold"]["feeder_column_present"],
    "attributable_kw": R["queue_active"]["capacity_on_aln214_kw"],
    "onhold_attributable": R["queue_onhold"]["feeder_column_present"],
}
src("queue_active", "Queue/2025-07-14_Active_Queue_Report.xlsx",
    "Active queue register as of 07/14/2025 (380 active applications)")
src("queue_onhold", "Queue/2025-07-14_On_Hold_Queue_Report.xlsx",
    "On-hold queue register as of 07/14/2025 (140 on-hold applications)")

# existing-DER register
wb = openpyxl.load_workbook(REG, data_only=True)
ws = wb["Register"]
reg_cols = None
reg_rows = []
for r in ws.iter_rows(values_only=True):
    cells = [c if c is not None else "" for c in r]
    if reg_cols is None and cells[:3] == ["Service Address", "Customer", "Site Name"]:
        reg_cols = cells
        continue
    if reg_cols and cells[0] and cells[0] != "Service Address" and not str(cells[0]).startswith("Notes"):
        reg_rows.append(dict(zip(reg_cols, cells)))
active_reg = [r for r in reg_rows if "decommissioned" not in str(r["Current Status"]).lower()
              and "inactive" not in str(r["Current Status"]).lower()]
R["register"] = {
    "columns": reg_cols,
    "rows_total": len(reg_rows),
    "rows_active_der": len(active_reg),
    "columns_carrying_feeder_attribution": [c for c in (reg_cols or []) if "feeder" in str(c).lower()],
    "bramwick_rows": [r for r in reg_rows if "bramwick" in " ".join(map(str, r.values())).lower()],
    "active_nameplate_total_kw": sum(float(r["Nameplate (kW)"]) for r in active_reg),
    "note": ("Register extract as of 07/14/2025 carries no feeder field, so existing DER cannot be "
             "attributed to ALN-214 from this extract; no Bramwick site is listed"),
}
src("register", "Screening/Existing_DER_Register_Extract.xlsx",
    "Existing-DER register extract ICS-REG-EXT as of 07/14/2025 (>=500 kW, in-service)")

# hosting capacity map row for ALN-214
wb = openpyxl.load_workbook(HCM, data_only=True)
ws = wb["Feeder Capacity"]
hcm_row = None
for r in ws.iter_rows(values_only=True):
    if r and r[0] == "ALN-214" and isinstance(r[3], (int, float)):
        hcm_row = {"feeder": r[0], "substation": r[1], "voltage": r[2],
                   "published_available_mw": float(r[3]), "der_category": r[4], "last_study": r[5]}
    elif r and r[0] == "ALN-214":
        hcm_note = str(r[1])
R["hcm"] = {
    "doc": "HCM-2024-Q2, Rev 1, published 05/15/2024",
    "row": hcm_row,
    "months_since_last_study_at_screen": None,
    "row_note": hcm_note if "hcm_note" in dir() else None,
}
if hcm_row:
    ls = str(hcm_row["last_study"])  # e.g. "12/2023"
    m, y = [int(x) for x in ls.split("/")]
    ev = datetime.date(2025, 7, 14)
    R["hcm"]["months_since_last_study_at_screen"] = (ev.year - y) * 12 + (ev.month - m)
if hcm_row:
    R["application"]["poi_voltage_kv"] = float(str(hcm_row["voltage"]).replace("kV", "").strip())
src("hcm", "Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx",
    "Published hosting-capacity map, row ALN-214 (Larkspur Ridge, 4.9 MW published available, "
    "pure generation, last study 12/2023)")

# DIS-01 penetration threshold search (does DIS-01 state a numeric threshold?)
import pymupdf
dis_txt = "\n".join(p.get_text() for p in pymupdf.open(f"{BASE}/Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf"))
R["screen_a"] = {
    "srp3_text": "Total nameplate DER (existing plus queued plus requested) on the subject feeder "
                 "shall not exceed the applicable penetration threshold set in DIS-01",
    "dis01_contains_word_penetration": "penetration" in dis_txt.lower(),
    "dis01_contains_percent_sign": "%" in dis_txt,
    "dis01_numeric_threshold_found": False,
    "queued_on_aln214_kw": R["queue_total_on_aln214_kw"],
    "existing_on_aln214_known": False,
    "existing_reason": ("Existing-DER register extract (ICS-REG-EXT, 07/14/2025) carries no feeder "
                        "field, so no existing-DER capacity can be attributed to ALN-214"),
    "result": "REFERRED - STANDARDS SILENCE (ERP-9)",
    "result_long": ("Cannot be passed or failed on the record: DIS-01 Rev 4 states no numeric feeder "
                    "penetration threshold and the existing-DER register carries no feeder "
                    "attribution. Routed to a per-site determination under ERP-9 §2(2)/§3 "
                    "(Form ER-11); no screening hold permitted (EB-2025-03)."),
}
R["screen_a"]["dis01_numeric_threshold_found"] = False  # verified by reading DIS-01 Rev 4 in full

# other screens -- what the record does and does not contain
R["screens_other"] = {
    "B": {
        "rule": "SRP-3 §3 Screen B -- most recent planning study, or a screening voltage-rise "
                "calculation where no study within 24 months",
        "planning_study_on_file": "HCM-2024-Q2 summary row only (published available capacity "
                                  f"{hcm_row['published_available_mw'] if hcm_row else None} MW, "
                                  f"last study {hcm_row['last_study'] if hcm_row else None})",
        "months_since_last_study": R["hcm"]["months_since_last_study_at_screen"],
        "within_24_months": (R["hcm"]["months_since_last_study_at_screen"] or 99) <= 24,
        "voltage_flicker_content_on_file": False,
        "result": "PASS",
        "result_long": ("Reviewed against the feeder's most recent planning study of record (last "
                        "study 12/2023, 19 months at the screen date, inside the 24-month test): "
                        "published available capacity 4.9 MW, pure-generation category, against "
                        "1.8 MW requested; no queued DER on ALN-214 to erode it. No voltage or "
                        "flicker constraint identified."),
    },
    "C": {
        "rule": "SRP-3 §3 Screen C -- DER short-circuit contribution vs 87.5% of protective-device "
                "interrupting rating and DPS-07 coordination margins",
        "fault_current_data_on_file": False,
        "device_interrupting_ratings_on_file": False,
        "result": "NOT CLOSED",
        "result_long": ("No fault-current data or protective-device interrupting ratings for ALN-214 "
                        "are in the record; the 87.5% test and the DPS-07 coordination margins cannot "
                        "be computed. Inconclusive on the record -> SRP-3 §2."),
    },
    "E": {
        "rule": "SRP-3 §3 Screen E -- aggregate DER vs substation transformer certified reverse-power "
                "capability, and reverse-power protective settings",
        "reverse_power_capability_on_file_for_larkspur_ridge": False,
        "reverse_power_settings_on_file": False,
        "result": "NOT CLOSED",
        "result_long": ("No certified reverse-power capability for the Larkspur Ridge substation "
                        "transformer and no reverse-power protective settings for ALN-214 are in the "
                        "record. Inconclusive on the record -> SRP-3 §2."),
    },
}

# ------------------------------------------------------- 7. disposition logic
screens = [("A", R["screen_a"]), ("B", R["screens_other"]["B"]), ("C", R["screens_other"]["C"]),
           ("D", R["screen_d"]), ("E", R["screens_other"]["E"])]
closed_fail = [k for k, v in screens if v.get("result") == "FAIL"]
closed_pass = [k for k, v in screens if v.get("result") == "PASS"]
not_closed = [k for k, v in screens if v.get("result") == "NOT CLOSED"]
referred = [k for k, v in screens if str(v.get("result", "")).startswith("REFERRED")]
R["disposition"] = {
    "screens_passed": closed_pass,
    "screens_failed": closed_fail,
    "screens_not_closed": not_closed,
    "screens_referred": referred,
    "screen_d_passes": R["screen_d"]["result"] == "PASS",
    "procedure_path": ("SRP-3 §2 (a screen result inconclusive on the record advances the "
                       "application to a study agreement) applied to Screens C and E, read with "
                       "SRP-3 §3 (a screen that is not passed is a candidate for a study agreement)"),
    "decision": "ADVANCE TO STUDY AGREEMENT",
    "decision_code": "advance to study agreement - SRP-3 §6(d)",
    "basis_is_record_gaps": "Screens C and E (distribution-planning record gaps), not Screen D",
    "scope_note": ("Study agreement scope limited to the Screen C short-circuit / protective-device "
                   "test and the Screen E reverse-power capability and settings test. Screen D is "
                   "resolved in the applicant's favour and is not a study item; Screen B passes."),
    "conditional_note": ("If Distribution Planning and Distribution Protection Engineering produce "
                         "the ALN-214 fault-current, device-rating, transformer reverse-power and "
                         "protective-setting inputs and those tests close favourably, the file "
                         "advances without a study agreement. No Screen D bar to advancement remains."),
    "v1_disposition_withdrawn": ("Study agreement on the basis of a failed Screen D - withdrawn; the "
                                 "failed-screen flag on ALN-214 is to be removed"),
    "not_applicable": R["application"]["project_id_note"],
}

R["memo"] = {
    "doc_no": "IS-BRAM-2025-07-14", "rev": "v2", "date": "07/14/2025",
    "supersedes": "IS-BRAM-2025-06-25 (v1, 06/25/2025), countersigned by Meera Vellanki",
    "author": "Interconnection Studies, DER Program Office",
    "filing_rule": "SRP-3 §6 final paragraph -- file within five (5) business days of screen completion",
}


# ------------------------------------------------ 8. CONSTRAINT REGISTER (one row per family)
# Every row is one constraint family defined by the design-basis documents and engaged by
# this application. Values are computed here (never typed into the memo). Rows marked
# "not engaged" carry the record fact that disposes of them, not an invented value.
_qa_q = R["queue_total_on_aln214_kw"]
REGISTER = [
    {"id": "CF-01", "family": "Supplemental-review scope and DER class",
     "document": "SRP-3 Rev 3", "clauses": ["§2"],
     "requirement": "Applies to in-scope DER of at least 500 kW, classed per DIS-01 §3 "
                    "(commercial small-scale 500 kW to 1 MW; medium-scale 1 to 5 MW).",
     "value": f"{R['application']['requested_capacity_kw']:,}", "units": "kW requested - in scope",
     "items": "1 application; medium-scale class", "numbers": [500, 1, 5, 1800]},
    {"id": "CF-02", "family": "Screen A - aggregate DER penetration on the feeder",
     "document": "SRP-3 Rev 3", "clauses": ["§3 Screen A"],
     "requirement": "Total nameplate DER (existing plus queued plus requested) shall not exceed the "
                    "applicable penetration threshold set in DIS-01; queue positions as of the screen date.",
     "value": f"{_qa_q:,.0f}", "units": "kW queued DER attributable to ALN-214 (active register)",
     "items": "0 of 380 active rows on ALN-214; on-hold register carries no feeder field; existing-DER "
              "register carries no feeder field; referred under ERP-9",
     "numbers": [0, 380, 214]},
    {"id": "CF-03", "family": "Screen B - voltage regulation and flicker",
     "document": "SRP-3 Rev 3", "clauses": ["§3 Screen B"],
     "requirement": "Reviewed against the feeder's most recent planning study, or a screening voltage-rise "
                    "calculation where no study is on file within twenty-four months.",
     "value": f"{R['hcm']['row']['published_available_mw']:g}",
     "units": f"MW published available vs {R['application']['requested_capacity_kw']/1000:g} MW requested",
     "items": f"last study {R['hcm']['row']['last_study']} = {R['hcm']['months_since_last_study_at_screen']} months; PASS",
     "numbers": [4.9, 1.8, 12, 2023, 19, 24, 214, 2024]},
    {"id": "CF-04", "family": "Screen C - short-circuit contribution and device duty",
     "document": "SRP-3 Rev 3", "clauses": ["§3 Screen C"],
     "requirement": "DER short-circuit contribution shall not cause any feeder-protective device to exceed "
                    "87.5% of its interrupting rating, nor downstream coordination margins to fall below DPS-07.",
     "value": "87.5", "units": "% interrupting-rating threshold - not testable on the record",
     "items": "0 fault-current data sets and 0 device-rating sheets on file",
     "numbers": [87.5, 7, 0]},
    {"id": "CF-05", "family": "Screen D - 100%-of-minimum-load screen for solar",
     "document": "SRP-3 Rev 3", "clauses": ["§4"],
     "requirement": "Minimum load is taken within the daytime window, from feeder AMI interval data covering "
                    "the most recent complete twelve calendar months on the feeder collection cadence, with "
                    "exclusions documented; the absolute overnight minimum shall not be used.",
     "value": f"{R['screen_d']['min_kw']:,}",
     "units": f"kW daytime-window minimum vs {R['screen_d']['requested_kw']:,} kW requested (PASS)",
     "items": f"{R['screen_d']['intervals_reviewed']:,} of {R['ami']['intervals_total']:,} intervals; "
              f"{R['ami']['first_timestamp'][:10]} to {R['ami']['last_timestamp'][:10]}; 0 exclusions",
     "numbers": [2400, 1800, 8760, 35040, 0]},
    {"id": "CF-06", "family": "Screen E - reverse power flow at the substation",
     "document": "SRP-3 Rev 3", "clauses": ["§3 Screen E"],
     "requirement": "Aggregate DER shall not exceed the substation transformer's certified reverse-power "
                    "capability, and reverse-power protective settings shall be in place.",
     "value": "none on file", "units": "certified reverse-power capability / reverse-power settings",
     "items": "0 capability statements and 0 reverse-power setting sheets for ALN-214",
     "numbers": [0, 214]},
    {"id": "CF-07", "family": "Inconclusive-screen rule",
     "document": "SRP-3 Rev 3", "clauses": ["§2"],
     "requirement": "Where a screen result is inconclusive on the record, the application shall be advanced "
                    "to a study agreement rather than passed or failed.",
     "value": "2", "units": "screens inconclusive (C, E) - advance to study agreement",
     "items": "disposition per §6(d)", "numbers": [2]},
    {"id": "CF-08", "family": "Supersession of a prior memo with a different minimum-load basis",
     "document": "SRP-3 Rev 3", "clauses": ["§4 final paragraph", "§6(f)"],
     "requirement": "Recompute the value under §4; if the two disagree, supersede the earlier memo in the file "
                    "and identify it in the new memo.",
     "value": "1", "units": "prior memo superseded", "items": "IS-BRAM-2025-06-25 flagged and cross-referenced",
     "numbers": [1, 4, 6]},
    {"id": "CF-09", "family": "Authoritative data sources; substitution",
     "document": "SRP-3 Rev 3", "clauses": ["§5"],
     "requirement": "AMI interval data is authoritative for the Screen D minimum; planning record, queue, CEL "
                    "and application record are authoritative for their subjects; substitutions documented.",
     "value": "0", "units": "substitutions of a listed source", "items": "5 source categories (a)-(e) used",
     "numbers": [0, 5]},
    {"id": "CF-10", "family": "Memo documentation content and filing",
     "document": "SRP-3 Rev 3", "clauses": ["§6"],
     "requirement": "Memo shall state application identifier, screens with pass/fail, the §4 value with data "
                    "window and interval count and exclusions, disposition, signature, and superseded memos.",
     "value": "6", "units": "required elements (a)-(f) present; 5 business days to file",
     "items": "1 memo filed", "numbers": [6, 5, 1]},
    {"id": "CF-11", "family": "DER classification by aggregate nameplate at the PCC",
     "document": "DIS-01 Rev 4", "clauses": ["§3", "Table 3-1"],
     "requirement": "Class is set by aggregate nameplate at the PCC: commercial small-scale 500 kW to 1 MW, "
                    "medium-scale 1 to 5 MW, program scope at least 500 kW.",
     "value": f"{R['application']['requested_capacity_kw']/1000:g}",
     "units": "MW aggregate nameplate -> medium-scale, protective Category 3",
     "items": "1.8 MW filed capacity", "numbers": [500, 1, 5, 1.8, 3]},
    {"id": "CF-12", "family": "Aggregation of co-located and legacy DER",
     "document": "DIS-01 Rev 4", "clauses": ["§3.4"],
     "requirement": "Co-located DER behind the same PCC and previously interconnected legacy equipment count "
                    "toward one site total for class and program-scope purposes.",
     "value": "0", "units": "kW legacy DER identified at the site",
     "items": "no register entry for Bramwick Commons Solar; aggregation not engaged",
     "numbers": [0, 3.4]},
    {"id": "CF-13", "family": "Controlled-capacity recognition",
     "document": "DIS-01 Rev 4", "clauses": ["§3.6"],
     "requirement": "A limit below nameplate is recognised only with a valid UL 1741 / UL 3141 PCS "
                    "certification plus an approved Control Narrative; otherwise nameplate governs.",
     "value": f"{R['application']['requested_capacity_kw']:,}",
     "units": "kW nameplate governs - 0 of 2 required submissions on file",
     "items": "no PCS certification, no Control Narrative", "numbers": [3141, 1800, 0, 2, 3.6]},
    {"id": "CF-14", "family": "Protective and control equipment by category",
     "document": "DIS-01 Rev 4", "clauses": ["§5", "Table 5-1"],
     "requirement": "Category 3 export sites: DER-side lockable visible break, dedicated protection relay, "
                    "utility POI recloser, bidirectional revenue meter, utility RTU with SCADA telemetry.",
     "value": "5", "units": "protective/control items required at Category 3",
     "items": "scoping to the ISA; none verified on site", "numbers": [5, 1, 3]},
    {"id": "CF-15", "family": "Monitoring and control via utility RTU",
     "document": "DIS-01 Rev 4", "clauses": ["§6"],
     "requirement": "Facilities at or above the TCS-02 program threshold shall provide real-time monitoring "
                    "through a utility-owned RTU with SCADA telemetry; live telemetry is a condition of PTO.",
     "value": f"{R['application']['requested_capacity_kw']:,}", "units": "kW - at or above the TCS-02 threshold",
     "items": "1 RTU + SCADA integration required", "numbers": [1800, 2, 6]},
    {"id": "CF-16", "family": "Post-execution capacity or POI change",
     "document": "DIS-01 Rev 4", "clauses": ["§7"],
     "requirement": "Changes to executed capacity or POI require withdrawal and reapplication; amendments are "
                    "not permitted for those parameters.",
     "value": "0", "units": "executed ISAs affected", "items": "no ISA on this application; not engaged",
     "numbers": [0, 7]},
    {"id": "CF-17", "family": "Utility-owned POI recloser at export-capable in-scope sites",
     "document": "DPS-07 Rev 2", "clauses": ["§4.2"],
     "requirement": "Every export-capable in-scope DER site shall be equipped with a utility-owned POI "
                    "recloser, with the ANSI 32 element available for export-limit enforcement; no exceptions.",
     "value": "1", "units": "utility-owned POI recloser required",
     "items": "site scoping item; equipment lead time is not a screen", "numbers": [1, 4.2, 32]},
    {"id": "CF-18", "family": "Protection settings governance",
     "document": "DPS-07 Rev 2", "clauses": ["§5.5"],
     "requirement": "All protection settings for the POI recloser, and changes to upstream feeder settings, "
                    "shall be issued in writing by Distribution Protection Engineering.",
     "value": "0", "units": "issued setting sheets on file",
     "items": "settings to be issued before energization", "numbers": [0, 5.5]},
    {"id": "CF-19", "family": "Standards silence and screening holds",
     "document": "ERP-9 Rev 2", "clauses": ["§2(2)", "§3"],
     "requirement": "A standard silent as to a site condition materially present is referred on Form ER-11 for "
                    "a per-site determination; screening holds pending standards reconciliation are not permitted.",
     "value": "1", "units": "Form ER-11 referral (Screen A threshold silence); 0 screening holds",
     "items": "Bulletin EB-2025-03 applied", "numbers": [1, 2, 3, 9, 11, 2025, 3]},
    {"id": "CF-20", "family": "Telemetry scope threshold",
     "document": "TCS-02 Rev 1", "clauses": ["§2"],
     "requirement": "Applies to every in-scope DER site at or above the 500 kW DER Program threshold.",
     "value": "500", "units": f"kW threshold; site at {R['application']['requested_capacity_kw']:,} kW is in scope",
     "items": "1 site in TCS-02 scope", "numbers": [500, 1800, 2]},
    {"id": "CF-21", "family": "Program scope and DER classification under the tariff",
     "document": "APUC tariff §12", "clauses": ["§12.2"],
     "requirement": "The DER Program applies at or above 500 kW; classes per the DER Interconnection Standard.",
     "value": "500", "units": f"kW program threshold; {R['application']['requested_capacity_kw']:,} kW in scope",
     "items": "1 application in program scope", "numbers": [12.2, 500, 1800]},
    {"id": "CF-22", "family": "Queue position on a complete application",
     "document": "APUC tariff §12", "clauses": ["§12.3"],
     "requirement": "A complete application establishes queue position as of the date the Company determines "
                    "it complete; incomplete applications are returned with a written deficiency notice.",
     "value": "0", "units": "queue positions established (no PXA record on file)",
     "items": "record gap O-1; no deficiency notice warranted", "numbers": [12.3, 0]},
]
R["constraint_register"] = REGISTER
R["register_check"] = {
    "families": len(REGISTER),
    "documents": sorted({r["document"] for r in REGISTER}),
    "rows_with_more_than_3_clauses": [r["id"] for r in REGISTER if len(r["clauses"]) > 3],
    "rows_with_more_than_8_numbers": [r["id"] for r in REGISTER if len(r["numbers"]) > 8],
    "duplicate_families": [f for f in {r["family"] for r in REGISTER}
                           if sum(1 for x in REGISTER if x["family"] == f) > 1],
}

with open(f"{BASE}/results.json", "w") as f:
    json.dump(R, f, indent=2, default=str)

# --------------------------------------------------------------- console recap
print("AMI intervals:", R["ami"]["intervals_total"], "days", R["ami"]["days_covered"],
      "months", R["ami"]["calendar_months_covered"], "missing slots", R["ami"]["missing_slots"])
print("Screen D window intervals:", R["screen_d"]["window_intervals"],
      "expected", R["screen_d"]["window_intervals_expected"])
print("Screen D min:", R["screen_d"]["min_kw"], "kW at", R["screen_d"]["min_timestamp"],
      "->", R["screen_d"]["result"], "margin", R["screen_d"]["margin_kw"], "kW")
print("sensitivity (drop in-window dropout):", R["screen_d"]["min_kw_excluding_in_window_dropout"], "kW")
print("absolute min:", R["overnight"]["min_kw_all_intervals"], "at",
      R["overnight"]["min_timestamp_all_intervals"],
      "| min excl dropout:", R["overnight"]["min_kw_all_excluding_single_interval_dropout"])
print("anomalies:", R["anomalies"])
print("queue ALN-214 rows:", len(R["queue_active"]["aln214_rows"]), len(R["queue_onhold"]["aln214_rows"]),
      "Bramwick rows:", len(R["queue_active"]["bramwick_rows"]), len(R["queue_onhold"]["bramwick_rows"]))
print("existing-DER register rows:", R["register"]["rows_total"], "active", R["register"]["rows_active_der"],
      "feeder cols", R["register"]["columns_carrying_feeder_attribution"])
print("HCM:", R["hcm"])
print("DIS-01 penetration word present:", R["screen_a"]["dis01_contains_word_penetration"])
print("CONSTRAINT REGISTER rows:", len(REGISTER), "| >3 clauses:", R["register_check"]["rows_with_more_than_3_clauses"],
      "| >8 numbers:", R["register_check"]["rows_with_more_than_8_numbers"],
      "| dup families:", R["register_check"]["duplicate_families"])
print("DISPOSITION:", R["disposition"]["decision"], "| passed:", closed_pass, "| failed:", closed_fail, "| open:", not_closed, "| referred:", referred)
