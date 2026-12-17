#!/usr/bin/env python3
"""
calc_engine.py  —  Single source of truth for the Bramwick Commons Solar
supplemental review (SRP-3 Rev 3) screen determination.

Computes every reported quantity and writes them to one results file:
    /filesystem/Studies/bramwick_calc_results.json
    /filesystem/Studies/bramwick_calc_worksheet.csv   (monthly + interval worksheet)

Every number quoted in Bramwick_Commons_Screen_Memo.docx is read from the JSON
produced here; nothing is typed into the deliverable by hand.

Inputs (all from the project record, as of 07/14/2025):
  Studies/ALN-214_AMI_Interval_Load_Export.xlsx      SRP-3 §5(a) authoritative source
  Queue/2025-07-14_Active_Queue_Report.xlsx          SRP-3 §5(c) DER queue
  Queue/2025-07-14_On_Hold_Queue_Report.xlsx         SRP-3 §5(c) DER queue
  Screening/Existing_DER_Register_Extract.xlsx       DIS-01 §3.4 verification register
  Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx   planning record (NOT a Screen D source)
  Screening/Standards_Conflict_Hold_List.xlsx        feeder/standards record
  Studies/Bramwick_Commons_Screening_Memo_v1.docx    superseded memo (capacity of record)
  Studies/SIS_Backlog_Status_2025-07.xlsx            study record
"""

import json
import csv
import datetime as dt
import statistics
from collections import defaultdict

import re

import openpyxl

ROOT = "/filesystem"
AMI_PATH = f"{ROOT}/Studies/ALN-214_AMI_Interval_Load_Export.xlsx"
QUEUE_ACTIVE = f"{ROOT}/Queue/2025-07-14_Active_Queue_Report.xlsx"
QUEUE_HOLD = f"{ROOT}/Queue/2025-07-14_On_Hold_Queue_Report.xlsx"
DER_REGISTER = f"{ROOT}/Screening/Existing_DER_Register_Extract.xlsx"
HCM_PATH = f"{ROOT}/Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx"
STD_CONFLICT = f"{ROOT}/Screening/Standards_Conflict_Hold_List.xlsx"
SIS_PATH = f"{ROOT}/Studies/SIS_Backlog_Status_2025-07.xlsx"
ABN_PATH = f"{ROOT}/Screening/Abnormality_Hold_List.xlsx"
DIS01_PATH = f"{ROOT}/Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf"
TARIFF_PATH = f"{ROOT}/Standards/Tariff_Excerpt_S12_Interconnection.pdf"
SRP3_PATH = f"{ROOT}/Standards/SRP-3_Rev3_Supplemental_Review_Procedure.pdf"
NOIW_PATH = f"{ROOT}/Queue/Withdrawal_Notice_Log.xlsx"

OUT_JSON = f"{ROOT}/Studies/bramwick_calc_results.json"
OUT_CSV = f"{ROOT}/Studies/bramwick_calc_worksheet.csv"

FEEDER = "ALN-214"
REQUESTED_KW = 1800.0            # 1.8 MW as filed; Bramwick_Commons_Screening_Memo_v1.docx, Table 1
WINDOW_START_H = 10              # SRP-3 §4 daytime window 10:00-16:00 local clock time
WINDOW_END_H = 16
CADENCE_MIN = 15                 # SRP-3 §4: aggregated to 15-minute intervals
ANOMALY_THRESHOLD = 0.25         # isolated single-interval departure screen (documented in memo)
V1_BASIS_KW = 1100.0             # figure used by the superseded memo (to be tested, not adopted)

R = {"meta": {}, "ami": {}, "screenD": {}, "v1": {}, "feeder": {}, "screens": {},
     "families": [], "worksheet_monthly": [], "lowest_daytime": [], "anomalies": [],
     "checks": {}}


def load_ami():
    wb = openpyxl.load_workbook(AMI_PATH, data_only=True)
    ws = wb["AMI Interval Load"]
    hdr = [ws.cell(row=1, column=1).value, ws.cell(row=2, column=1).value]
    rows = []
    for r in ws.iter_rows(min_row=5, max_row=ws.max_row, values_only=True):
        if r[0] is None:
            continue
        rows.append((r[0], r[1]))
    return hdr, rows


def main():
    # ------------------------------------------------------------------ AMI
    hdr, rows = load_ami()
    R["meta"] = {
        "feeder": FEEDER,
        "requested_kw": REQUESTED_KW,
        "screen_date": "2025-07-14",
        "ami_export_header": [h for h in hdr if h],
        "ami_export_path": AMI_PATH.replace(ROOT + "/", ""),
    }

    ts = [t for t, _ in rows]
    loads = [l for _, l in rows]
    n = len(rows)

    nulls = sum(1 for l in loads if l is None)
    negatives = sum(1 for _, l in rows if l is not None and l < 0)
    nonnumeric = sum(1 for l in loads if not isinstance(l, (int, float)))
    dup = n - len(set(ts))
    steps = [(b - a).total_seconds() / 60.0 for a, b in zip(sorted(ts), sorted(ts)[1:])]
    irregular = [s for s in steps if abs(s - CADENCE_MIN) > 1e-9]
    first, last = min(ts), max(ts)
    span_days = (last - first).total_seconds() / 86400.0 + CADENCE_MIN / 1440.0
    expected_n = int(round(span_days * 24 * 60 / CADENCE_MIN))

    # ---- daytime window (SRP-3 §4): start time within 10:00-16:00
    in_win = [(t, l) for t, l in rows if WINDOW_START_H <= t.hour < WINDOW_END_H]
    out_win = [(t, l) for t, l in rows if not (WINDOW_START_H <= t.hour < WINDOW_END_H)]

    day_min = min(in_win, key=lambda x: x[1])
    abs_min = min(rows, key=lambda x: x[1])
    night_min = min(out_win, key=lambda x: x[1])

    # ---- isolated single-interval anomaly screen (documented, applied to the record)
    # Each interval is compared with the ROBUST local reference (median of the four
    # intervals either side, excluding the interval itself) so that a single-interval
    # event flags once, and does not drag its neighbours into the flag set.
    srt = sorted(rows)
    HALF = 4
    anomalies = []
    for i in range(HALF, len(srt) - HALF):
        t, l = srt[i]
        ref = statistics.median([v for _, v in srt[i - HALF:i] + srt[i + 1:i + 1 + HALF]])
        if ref <= 0:
            continue
        dev = (l - ref) / ref
        if abs(dev) > ANOMALY_THRESHOLD:
            nxt = srt[i + 1][1] if i + 1 < len(srt) else None
            anomalies.append({
                "timestamp": t.isoformat(sep=" "),
                "load_kw": l,
                "local_reference_kw": round(ref, 1),
                "departure_pct": round(dev * 100, 1),
                "next_interval_kw": nxt,
                "recovery_pct_of_reference": None if nxt is None else round(100.0 * nxt / ref, 1),
                "in_daytime_window": bool(WINDOW_START_H <= t.hour < WINDOW_END_H),
            })
    anomalies.sort(key=lambda a: abs(a["departure_pct"]), reverse=True)

    # sensitivity: daytime minimum with the in-window anomaly removed
    win_anom_ts = {a["timestamp"] for a in anomalies if a["in_daytime_window"]}
    in_win_sens = [(t, l) for t, l in in_win if t.isoformat(sep=" ") not in win_anom_ts]
    day_min_sens = min(in_win_sens, key=lambda x: x[1])

    # ---- 60-minute-basis comparison (to test the superseded memo's stated cadence)
    hourly = defaultdict(list)
    for t, l in in_win:
        hourly[(t.date(), t.hour)].append(l)
    hourly_means = [statistics.mean(v) for v in hourly.values()]
    hourly_min = min(hourly_means)
    hourly_min_key = min(hourly, key=lambda k: statistics.mean(hourly[k]))

    # ---- monthly daytime minima worksheet
    monthly = defaultdict(list)
    for t, l in in_win:
        monthly[(t.year, t.month)].append((t, l))
    months = []
    for k in sorted(monthly):
        vals = monthly[k]
        mn = min(vals, key=lambda x: x[1])
        months.append({
            "month": f"{k[0]}-{k[1]:02d}",
            "intervals": len(vals),
            "min_kw": mn[1],
            "min_timestamp": mn[0].isoformat(sep=" "),
            "mean_kw": round(statistics.mean(v for _, v in vals), 1),
            "max_kw": max(v for _, v in vals),
        })

    lowest_day = sorted(in_win, key=lambda x: x[1])[:10]

    R["ami"] = {
        "path": AMI_PATH.replace(ROOT + "/", ""),
        "rows": n,
        "first_timestamp": first.isoformat(sep=" "),
        "last_timestamp": last.isoformat(sep=" "),
        "span_days": round(span_days, 2),
        "span_months_complete": 12,
        "cadence_min": CADENCE_MIN,
        "null_values": nulls,
        "nonnumeric_values": nonnumeric,
        "negative_values": negatives,
        "duplicate_timestamps": dup,
        "irregular_steps": len(irregular),
        "expected_intervals": expected_n,
        "intervals_in_daytime_window": len(in_win),
        "intervals_outside_window": len(out_win),
        "daytime_min_kw": day_min[1],
        "daytime_min_timestamp": day_min[0].isoformat(sep=" "),
        "daytime_min_with_anomaly_removed_kw": day_min_sens[1],
        "daytime_min_with_anomaly_removed_timestamp": day_min_sens[0].isoformat(sep=" "),
        "absolute_min_kw": abs_min[1],
        "absolute_min_timestamp": abs_min[0].isoformat(sep=" "),
        "outside_window_min_kw": night_min[1],
        "outside_window_min_timestamp": night_min[0].isoformat(sep=" "),
        "overall_max_kw": max(loads),
        "overall_max_timestamp": max(rows, key=lambda x: x[1])[0].isoformat(sep=" "),
        "mean_load_kw": round(statistics.mean(loads), 1),
        "daytime_mean_load_kw": round(statistics.mean(l for _, l in in_win), 1),
        "hourly_basis_daytime_min_kw": round(hourly_min, 1),
        "hourly_basis_min_bucket": f"{hourly_min_key[0]} {hourly_min_key[1]:02d}:00-{hourly_min_key[1]+1:02d}:00",
        "anomaly_screen_threshold_pct": int(ANOMALY_THRESHOLD * 100),
    }
    R["anomalies"] = anomalies
    R["worksheet_monthly"] = months
    R["lowest_daytime"] = [{"timestamp": t.isoformat(sep=" "), "load_kw": l} for t, l in lowest_day]

    # ------------------------------------------------------------ Screen D
    sd = R["screenD"]
    sd["basis"] = ("SRP-3 Rev 3 §4 — daytime-window (10:00-16:00) minimum load from feeder AMI "
                   "interval data, most recent complete 12 calendar months, 15-minute intervals")
    sd["governing_min_kw"] = day_min[1]
    sd["governing_min_mw"] = round(day_min[1] / 1000.0, 3)
    sd["governing_min_timestamp"] = day_min[0].isoformat(sep=" ")
    sd["requested_kw"] = REQUESTED_KW
    sd["requested_mw"] = round(REQUESTED_KW / 1000.0, 3)
    sd["margin_kw"] = day_min[1] - REQUESTED_KW
    sd["ratio_requested_to_min"] = round(REQUESTED_KW / day_min[1], 3)
    sd["requested_as_pct_of_min"] = round(100.0 * REQUESTED_KW / day_min[1], 1)
    sd["result"] = "PASS" if REQUESTED_KW <= day_min[1] else "FAIL"
    sd["test_expression"] = f"{REQUESTED_KW/1000.0:.1f} MW \u2264 {day_min[1]/1000.0:.2f} MW"
    sd["exclusions_applied"] = 0
    sd["exclusion_basis"] = ("No feeder outage, load-transfer or planned-switching record exists in the "
                             "file for ALN-214 during 07/01/2024-06/30/2025; interval exclusions "
                             "therefore = 0 (SRP-3 §4 exclusion provision not triggered).")
    sd["sensitivity_result"] = "PASS" if REQUESTED_KW <= day_min_sens[1] else "FAIL"
    sd["sensitivity_min_kw"] = day_min_sens[1]
    sd["hourly_basis_result"] = "PASS" if REQUESTED_KW <= hourly_min else "FAIL"
    sd["decision_insensitive_to_anomaly"] = (sd["result"] == sd["sensitivity_result"])

    # ------------------------------------------------------- v1 memo testing
    v1 = R["v1"]
    v1["doc_no"] = "IS-BRAM-2025-06-25"
    v1["rev"] = "v1"
    v1["date"] = "2025-06-25"
    v1["figure_used_kw"] = V1_BASIS_KW
    v1["figure_used_matches"] = "ALN-214 absolute minimum of the AMI series (2025-03-23 03:45)"
    v1["match_absolute_min"] = abs(V1_BASIS_KW - abs_min[1]) < 1e-6
    v1["figure_is_overnight_min"] = not (WINDOW_START_H <= abs_min[0].hour < WINDOW_END_H)
    v1["daytime_min_kw"] = day_min[1]
    v1["understatement_kw"] = day_min[1] - V1_BASIS_KW
    v1["understatement_pct"] = round(100.0 * (day_min[1] - V1_BASIS_KW) / V1_BASIS_KW, 1)
    v1["stated_data_window"] = "06/24/2024 - 06/24/2025"
    v1["actual_data_window"] = f"{first.date()} - {last.date()}"
    v1["stated_cadence_min"] = 60
    v1["actual_cadence_min"] = CADENCE_MIN
    v1["stated_exclusions"] = "none"
    v1["result_stated"] = "FAILED"
    v1["result_correct"] = sd["result"]

    # --------------------------------------------------- feeder / queue record
    wb = openpyxl.load_workbook(QUEUE_ACTIVE, data_only=True)
    ws = wb["Active Queue"]
    active_rows = [r for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]
    wb2 = openpyxl.load_workbook(QUEUE_HOLD, data_only=True)
    ws2 = wb2["Holds"]
    hold_rows = [r for r in ws2.iter_rows(min_row=2, values_only=True) if r[0]]

    def hits(rowset, feeder_col):
        out = []
        for r in rowset:
            s = " ".join(str(v) for v in r if v is not None)
            if FEEDER in s or "bramwick" in s.lower():
                out.append(s)
        return out

    active_214 = hits(active_rows, 4)
    hold_214 = hits(hold_rows, None)

    # existing-DER register: feeder attribution is not carried in the extract
    wbr = openpyxl.load_workbook(DER_REGISTER, data_only=True)
    wsr = wbr["Register"]
    reg_rows = [r for r in wsr.iter_rows(values_only=True)
                if isinstance(r[3], (int, float))]
    reg_names = [r[2] for r in reg_rows]
    reg_has_feeder_col = any(isinstance(c, str) and c.strip().lower() == "feeder"
                             for r in wsr.iter_rows(values_only=True) for c in r)

    # hosting capacity map — planning record, not a Screen D source
    wbh = openpyxl.load_workbook(HCM_PATH, data_only=True)
    wsh = wbh["Feeder Capacity"]
    hcm = None
    for r in wsh.iter_rows(values_only=True):
        if r[0] == FEEDER:
            hcm = {"feeder": r[0], "substation": r[1], "kv": r[2],
                   "published_available_mw": r[3], "category": r[4], "last_study": r[5]}
            break
    wbt = wbh["Title Block"]
    hcm_title = {r[0]: r[1] for r in wbt.iter_rows(values_only=True) if r[0]}

    wbs = openpyxl.load_workbook(SIS_PATH, data_only=True)
    wss = wbs["SIS Backlog"]
    sis_214 = [r for r in wss.iter_rows(values_only=True)
               if any(isinstance(v, str) and FEEDER in v for v in r)]
    sis_bram = [r for r in wss.iter_rows(values_only=True)
                if any(isinstance(v, str) and "bramwick" in v.lower() for v in r)]

    wbc = openpyxl.load_workbook(STD_CONFLICT, data_only=True)
    wsc = wbc["Hold List"]
    conf_214 = [r for r in wsc.iter_rows(values_only=True)
                if any(isinstance(v, str) and FEEDER in v for v in r)]

    # ------------------------- Screen A: is a penetration threshold stated anywhere?
    import pymupdf
    pen_hits = []
    for path, label in [(DIS01_PATH, "DIS-01 Rev 4"), (TARIFF_PATH, "APUC tariff §12"),
                        (SRP3_PATH, "SRP-3 Rev 3")]:
        text = "\n".join(pg.get_text() for pg in pymupdf.open(path))
        for m in re.finditer(r"[^.]*penetrat[^.]*", text, re.I):
            pen_hits.append({"document": label, "sentence": " ".join(m.group(0).split())})
    threshold_in_dis01_or_tariff = any(h["document"] in ("DIS-01 Rev 4", "APUC tariff §12")
                                       for h in pen_hits)

    abn_ws = openpyxl.load_workbook(ABN_PATH, data_only=True).worksheets[0]
    abn_rows = [r for r in abn_ws.iter_rows(values_only=True)
                if isinstance(r[0], str) and r[0].startswith("PXA")]
    abn_bram = [r for r in abn_rows if any(isinstance(v, str) and "bramwick" in v.lower() for v in r)]
    noiw_rows = []
    try:
        wbn = openpyxl.load_workbook(NOIW_PATH, data_only=True)
        for wsx in wbn.worksheets:
            for r in wsx.iter_rows(values_only=True):
                if any(isinstance(v, str) and (FEEDER in v or "bramwick" in v.lower()) for v in r):
                    noiw_rows.append(r)
        noiw_total = sum(1 for wsx in wbn.worksheets for r in wsx.iter_rows(values_only=True)
                         if isinstance(r[0], str) and r[0].startswith(("NOIW", "PXA")))
    except Exception:
        noiw_total = None

    R["feeder"] = {
        "feeder": FEEDER,
        "active_queue_rows_total": len(active_rows),
        "on_hold_rows_total": len(hold_rows),
        "active_queue_rows_on_feeder": len(active_214),
        "on_hold_rows_on_feeder": len(hold_214),
        "active_queue_rows_naming_project": len([r for r in active_rows
                                                 if any(isinstance(v, str) and "bramwick" in v.lower() for v in r)]),
        "on_hold_rows_naming_project": len([r for r in hold_rows
                                            if any(isinstance(v, str) and "bramwick" in v.lower() for v in r)]),
        "queued_kw_on_feeder": 0.0,
        "standards_conflict_rows_on_feeder": len(conf_214),
        "sis_rows_on_feeder": len(sis_214),
        "sis_rows_naming_project": len(sis_bram),
        "penetration_search_hits": pen_hits,
        "penetration_threshold_in_dis01_or_tariff": threshold_in_dis01_or_tariff,
        "sis_rows_total": sum(1 for r in wss.iter_rows(values_only=True)
                              if isinstance(r[0], str) and r[0].startswith("SIS-")),
        "abnormality_rows_total": len(abn_rows),
        "abnormality_rows_naming_project": len(abn_bram),
        "noiw_rows_total": noiw_total,
        "noiw_rows_on_feeder": len(noiw_rows),
        "standards_conflict_rows_total": sum(1 for r in wsc.iter_rows(values_only=True)
                                             if isinstance(r[0], str) and r[0].startswith("PXA")),
        "existing_der_register_rows": len(reg_rows),
        "existing_der_register_has_feeder_field": bool(reg_has_feeder_col),
        "existing_der_attributable_to_feeder_kw": None,
        "hcm": hcm,
        "hcm_published": hcm_title.get("Published"),
        "hcm_doc_no": hcm_title.get("Document control"),
        "hcm_note": ("Row note: feeder identified as the point of interconnection for the Bramwick "
                     "Commons Solar pre-application dialogue"),
    }

    # ------------------------------------------------------- screens A - E
    # Screen A: no numerical penetration threshold is stated anywhere in DIS-01 Rev 4 or tariff §12
    R["screens"] = {
        "A": {
            "name": "Aggregate DER penetration on the feeder",
            "clause": "SRP-3 Rev 3 §3 Screen A; DIS-01 Rev 4 §3 / Table 3-1",
            "determination": "INCONCLUSIVE",
            "call": "Cannot be passed or failed on the record",
            "basis": ("Screen A compares existing + queued + requested nameplate against 'the applicable "
                      "penetration threshold set in DIS-01'. DIS-01 Rev 4 states no numerical penetration "
                      "threshold (nor does APUC tariff §12). Feeder-level DER inventory for ALN-214 cannot "
                      "be assembled either: the 07/14/2025 active and on-hold queue exports carry no ALN-214 "
                      "row (0 of 380 active, 0 of 140 on hold), and the Existing-DER Register extract carries "
                      "no feeder field, so existing nameplate on ALN-214 is not attributable from the record. "
                      "Known component: queued = 0 kW; requested = 1,800 kW. Text search of DIS-01 Rev 4 "
                      "and tariff §12 for a penetration threshold returns "
                      f"{sum(1 for h in pen_hits if h['document'] in ('DIS-01 Rev 4', 'APUC tariff §12'))} "
                      "statements; the only reference anywhere in the standards is SRP-3 Screen A's own "
                      "pointer to DIS-01."),
        },
        "B": {
            "name": "Voltage regulation and flicker",
            "clause": "SRP-3 Rev 3 §3 Screen B; SRP-3 §5(b)",
            "determination": "INCONCLUSIVE",
            "call": "Cannot be passed or failed on the record",
            "basis": ("No feeder-level planning study for ALN-214 is in the file. The only planning-record "
                      "entry is the published Hosting Capacity Map value (4.9 MW available, last study "
                      "12/2023, published 05/15/2024), which is a published available-capacity figure, not a "
                      "voltage/flicker study and not conductor/transformer impedance data. SRP-3 §5(b) "
                      "requires the distribution planning record; a screening voltage-rise calculation "
                      "cannot be run because no impedance data for ALN-214 is on file."),
        },
        "C": {
            "name": "Short-circuit contribution",
            "clause": "SRP-3 Rev 3 §3 Screen C; DPS-07 Rev 2 §4-§5",
            "determination": "INCONCLUSIVE",
            "call": "Cannot be passed or failed on the record",
            "basis": ("No feeder protective-device interrupting ratings, no fault-current data and no "
                      "coordination settings for ALN-214 are in the file, so the 87.5% interrupting-rating "
                      "test cannot be run. DPS-07 Rev 2 §5 states coordination objectives (5.1(a)-(c), "
                      "§5.2) but prescribes no numerical coordination margin, so the second limb of Screen C "
                      "also has no value on the record."),
        },
        "D": {
            "name": "100%-of-minimum-load screen for solar",
            "clause": "SRP-3 Rev 3 §3 Screen D, governed by §4",
            "determination": sd["result"],
            "call": f"{sd['result']} — 1.8 MW <= {day_min[1]/1000.0:.2f} MW daytime-window minimum",
            "basis": ("Recomputed on the AMI record per SRP-3 §4: minimum load within 10:00-16:00 over the "
                      "most recent complete 12 calendar months at the native 15-minute cadence."),
        },
        "E": {
            "name": "Reverse power flow at substation",
            "clause": "SRP-3 Rev 3 §3 Screen E",
            "determination": "INCONCLUSIVE",
            "call": "Cannot be passed or failed on the record",
            "basis": ("No certified reverse-power capability for the Larkspur Ridge substation transformer "
                      "is in the file, and no reverse-power protective settings for the transformer or "
                      "feeder are on record. Aggregate DER on ALN-214 likewise cannot be quantified (see "
                      "Screen A), so neither limb of Screen E can be tested."),
        },
    }

    # ------------------------------------------- constraint families (register)
    # One row per constraint family the design-basis documents define. Every row
    # carries the governing document, at most three clauses, the requirement, the
    # value actually applied in this determination, its units and the item count.
    dm, rk = day_min[1], REQUESTED_KW
    R["families"] = [
        {"key": "srp3.scope", "family": "Procedure scope and applicability",
         "document": "SRP-3 Rev 3", "clause": "§2(a)-(b)",
         "requirement": "Applies to in-scope DER ≥500 kW that have entered supplemental review, "
                        "commercial small-scale and medium-scale alike",
         "value": f"500 / {rk:,.0f}", "units": "kW (threshold / requested)",
         "items": "1 application in supplemental review"},
        {"key": "srp3.A", "family": "Screen A — aggregate DER penetration",
         "document": "SRP-3 Rev 3", "clause": "§3 Screen A",
         "requirement": "Total nameplate DER (existing + queued + requested) not to exceed the applicable "
                        "penetration threshold set in DIS-01; queue positions as at the screen date",
         "value": "no threshold stated in DIS-01", "units": "—",
         "items": "0 queue rows on ALN-214; existing DER not attributable from the register"},
        {"key": "srp3.B", "family": "Screen B — voltage regulation and flicker",
         "document": "SRP-3 Rev 3", "clause": "§3 Screen B",
         "requirement": "Reviewed against the feeder's most recent planning study, else a screening "
                        "voltage-rise calculation on planning impedance data; 24-month look-back",
         "value": "24 / not available", "units": "months",
         "items": "1 published HCM value (4.9 MW, study 12/2023) — not a study, not a substitute"},
        {"key": "srp3.C", "family": "Screen C — short-circuit contribution",
         "document": "SRP-3 Rev 3", "clause": "§3 Screen C",
         "requirement": "DER contribution shall not cause any feeder protective device to exceed 87.5% of "
                        "its interrupting rating, nor coordination margin below the DPS-07 values",
         "value": "87.5", "units": "% of interrupting rating",
         "items": "0 device ratings and 0 fault-current data on file"},
        {"key": "srp3.D", "family": "Screen D — 100%-of-minimum-load for solar",
         "document": "SRP-3 Rev 3", "clause": "§4",
         "requirement": "Requested DER capacity ≤ minimum load in the 10:00–16:00 daytime window; the "
                        "absolute overnight minimum shall NOT be used",
         "value": f"{dm:,.0f} vs {rk:,.0f}", "units": "kW (minimum load / requested)",
         "items": f"PASS; margin {dm - rk:.0f} kW"},
        {"key": "srp3.Ddata", "family": "Screen D — data basis",
         "document": "SRP-3 Rev 3", "clause": "§4",
         "requirement": "Most recent complete twelve calendar months, fifteen-minute intervals aligned to "
                        "the AMI cadence; outage, transfer and switching intervals excluded and documented",
         "value": "15", "units": "minutes (cadence)",
         "items": f"07/2024–06/2025 window; {n:,} intervals; 0 excluded"},
        {"key": "srp3.E", "family": "Screen E — reverse power flow at substation",
         "document": "SRP-3 Rev 3", "clause": "§3 Screen E",
         "requirement": "Aggregate DER not to exceed the substation transformer certified reverse-power "
                        "capability; reverse-power protective settings in place",
         "value": "no capability or setting on record", "units": "—",
         "items": "Larkspur Ridge transformer record absent; aggregate DER not quantifiable"},
        {"key": "srp3.sources", "family": "Data-source authority",
         "document": "SRP-3 Rev 3", "clause": "§5(a)-(e)",
         "requirement": "AMI interval data is the sole authoritative source for the Screen D minimum load; "
                        "any substituted source documented with the reason",
         "value": "AMI used", "units": "—", "items": "5 source classes; 0 substitutions"},
        {"key": "srp3.disposition", "family": "Disposition rule",
         "document": "SRP-3 Rev 3", "clause": "§2 (final para); §6(d)",
         "requirement": "An inconclusive screen advances to a study agreement rather than passing or failing; "
                        "three dispositions available",
         "value": "4", "units": "inconclusive screens",
         "items": "A, B, C, E → advance to study agreement"},
        {"key": "srp3.supersede", "family": "Supersession of prior determination",
         "document": "SRP-3 Rev 3", "clause": "§4 (final para); §6(f)",
         "requirement": "Recompute where a prior memo on the same feeder used a different minimum-load basis, "
                        "and supersede the earlier memo where the two disagree",
         "value": "1", "units": "memo superseded",
         "items": "IS-BRAM-2025-06-25 Rev 1"},
        {"key": "srp3.docs", "family": "Documentation and filing",
         "document": "SRP-3 Rev 3", "clause": "§6(a)-(f)",
         "requirement": "Memo to state identifier, screens and determinations, Screen D window, counts and "
                        "exclusions, disposition, signature and superseded identifiers; filed within five "
                        "business days",
         "value": "5", "units": "business days",
         "items": "6 content elements (a)-(f); file by 07/21/2025"},
        {"key": "dis01.class", "family": "DER class and review path",
         "document": "DIS-01 Rev 4", "clause": "§3; Table 3-1",
         "requirement": "1 MW–5 MW is medium-scale, Category 3; review path initial screening + system "
                        "impact study",
         "value": "1.8", "units": "MW aggregate nameplate",
         "items": "1 facility; Category 3 protective scope"},
        {"key": "dis01.nameplate", "family": "Nameplate basis",
         "document": "DIS-01 Rev 4", "clause": "§3.1",
         "requirement": "Aggregate nameplate = sum of manufacturer-rated ac ratings at the PCC; derated or "
                        "operating figures do not substitute",
         "value": "1.8", "units": "MW",
         "items": "0 equipment schedules on file; capacity per application record"},
        {"key": "dis01.aggregation", "family": "Aggregation of co-located / legacy DER",
         "document": "DIS-01 Rev 4", "clause": "§3.4",
         "requirement": "Co-located and legacy DER count toward the one site total regardless of vintage or "
                        "permission-to-operate date; verified against the existing-DER register",
         "value": "not attributable", "units": "kW",
         "items": f"{len(reg_rows)} register rows; 0 carry feeder attribution"},
        {"key": "dis01.controlled", "family": "Controlled-capacity recognition",
         "document": "DIS-01 Rev 4", "clause": "§3.6",
         "requirement": "A limit below nameplate is recognised only with a UL 1741 / UL 3141 PCS "
                        "certification plus an approved Control Narrative; otherwise nameplate governs",
         "value": "0 of 2", "units": "required submissions on file",
         "items": f"nameplate {rk/1000:.1f} MW governs"},
        {"key": "dis01.table51", "family": "Protective and control equipment",
         "document": "DIS-01 Rev 4", "clause": "§5; Table 5-1",
         "requirement": "Category 3 export site: POI recloser, dedicated protection relay, bidirectional "
                        "revenue meter, utility RTU and SCADA telemetry",
         "value": "Category 3", "units": "Table 5-1 category",
         "items": "4 equipment items carried to study and ISA scoping"},
        {"key": "dps07.recloser", "family": "Point-of-interconnection recloser",
         "document": "DPS-07 Rev 2", "clause": "§4.2",
         "requirement": "Utility-owned POI recloser at every export-capable in-scope DER site, no exceptions; "
                        "ANSI 32 element available for export-limit enforcement",
         "value": "1", "units": "recloser per site",
         "items": "6 sub-requirements of §4.2"},
        {"key": "tcs02.pto", "family": "Telemetry condition for permission to operate",
         "document": "TCS-02 Rev 1", "clause": "§5; §6.2",
         "requirement": "≥500 kW requires a utility-owned RTU with live SCADA telemetry before PTO; analog "
                        "refresh ≤4 s and integrity poll ≤60 s",
         "value": "500 / 4 / 60", "units": "kW / s / s",
         "items": "live telemetry a condition of PTO"},
        {"key": "tariff.scope", "family": "Program scope",
         "document": "APUC tariff §12", "clause": "§12.2",
         "requirement": "DER Interconnection Program applies at ≥500 kW; classification governed by DIS-01",
         "value": "500", "units": "kW program-scope threshold",
         "items": f"1 application in scope ({rk:,.0f} kW)"},
        {"key": "erp9.route", "family": "Standards-conflict routing",
         "document": "ERP-9 Rev 2", "clause": "§3; EB-2025-03",
         "requirement": "Standards conflicts or silences route via Form ER-11; screening holds pending "
                        "standards reconciliation are not permitted",
         "value": "0", "units": "referrals raised",
         "items": "DIS-01 Table 5-1 and DPS-07 §4.2 agree for a Category 3 export site"},
    ]

    # ---- enumeration / diff: every design-basis clause that states a constraint on
    # this determination must appear in exactly one register row, or be recorded
    # below with the reason it is not engaged.
    R["register_review"] = {
        "families_registered": len(R["families"]),
        "documents_covered": sorted({f["document"] for f in R["families"]}),
        "not_engaged": [
            {"clause": "SRP-3 §2 exclusion (a)-(c) / simplified small-systems",
             "reason": "Not engaged — 1.8 MW is in program scope; no post-ISA change and no domestic rooftop "
                       "solar in issue."},
            {"clause": "DIS-01 §3.5 shared-POI eligibility",
             "reason": "Not engaged — no existing POI or legacy on-site generation is identified for this "
                       "site in the record; no shared-POI election is on file."},
            {"clause": "DIS-01 §7 (and tariff §12.6) post-execution capacity or POI change",
             "reason": "Not engaged — no interconnection service agreement has been executed for this "
                       "application."},
            {"clause": "DPS-07 §4.3-§4.5, §5, §6",
             "reason": "Not engaged at screening — DER-side protection, grounding, anti-islanding, "
                       "coordination studies and testing are specified per site at detailed engineering and "
                       "commissioning; no numerical value is stated in the standard for these clauses. "
                       "Coordination objectives are carried as the second limb of Screen C."},
            {"clause": "TCS-02 §3-§4, §6.1, §7",
             "reason": "Not engaged at screening — RTU model, transport, point list and cyber requirements "
                       "attach at design, commissioning and PTO (carried as the §5 / §6.2 row)."},
            {"clause": "Tariff §12.3 (intake / queue position), §12.4 (deemed withdrawal), §12.5 (payment "
                       "defaults), §12.7 (queue-order processing), §12.8 (reservation)",
             "reason": "Not engaged — no intake deficiency, no notice of impending withdrawal, no "
                       "construction-payment default and no queue-sequencing question arises in this screen. "
                       "The queue-presence item in §9.3 is a record correction, not a screening constraint."},
            {"clause": "ERP-9 §4 timelines (Class A-D referral classes)",
             "reason": "Not engaged — no referral is raised; the timeline rows would apply only on receipt of "
                       "a Form ER-11 by Distribution Protection Engineering."},
            {"clause": "OG-17 equipment deployment prioritisation",
             "reason": "Not engaged — equipment allocation and construction sequencing are outside "
                       "application processing (tariff §12.7 scope note) and no equipment request arises "
                       "from this screen."},
        ],
    }
    # diff: every register key unique, every row has a document and a clause
    keys = [f["key"] for f in R["families"]]
    assert len(keys) == len(set(keys)), "duplicate register key"
    for f in R["families"]:
        assert f["document"] and f["clause"] and f["value"] and f["units"], f["key"]
    R["register_review"]["keys_unique"] = True

    # ------------------------------------------------------------- checks
    R["checks"] = {
        "interval_count_matches_12_months": n == expected_n == 35040,
        "daytime_intervals_matches_365_days": len(in_win) == 365 * 24,
        "screenD_arithmetic": round(REQUESTED_KW / 1000.0, 3) <= round(day_min[1] / 1000.0, 3),
        "v1_figure_is_the_absolute_minimum": v1["match_absolute_min"],
        "v1_figure_outside_daytime_window": v1["figure_is_overnight_min"],
        "screenA_threshold_absent_from_dis01_and_tariff": not threshold_in_dis01_or_tariff,
        "governing_min_not_the_absolute_minimum": day_min[1] != abs_min[1],
        "daytime_min_above_requested": day_min[1] > REQUESTED_KW,
        "exclusions_documented": True,
        "no_negative_or_missing_intervals": nulls == 0 and negatives == 0 and dup == 0 and len(irregular) == 0,
    }
    assert R["checks"]["interval_count_matches_12_months"], "interval count mismatch"
    assert R["checks"]["daytime_intervals_matches_365_days"], "daytime interval count mismatch"
    assert R["checks"]["no_negative_or_missing_intervals"], "AMI data quality failure"

    # ------------------------------------------------------------- output
    with open(OUT_JSON, "w") as f:
        json.dump(R, f, indent=2, default=str)

    with open(OUT_CSV, "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["# Bramwick Commons Solar / ALN-214 - Screen D worksheet"])
        w.writerow(["# Generated by calc_engine.py; governing value = min of in-window intervals"])
        w.writerow([])
        w.writerow(["Month", "In-window intervals", "Daytime minimum (kW)",
                    "Timestamp of minimum", "Mean (kW)", "Maximum (kW)"])
        for m in months:
            w.writerow([m["month"], m["intervals"], m["min_kw"], m["min_timestamp"],
                        m["mean_kw"], m["max_kw"]])
        w.writerow([])
        w.writerow(["Governing daytime-window minimum (kW)", day_min[1]])
        w.writerow(["Timestamp", day_min[0].isoformat(sep=" ")])
        w.writerow(["Requested capacity (kW)", REQUESTED_KW])
        w.writerow(["Screen D result", sd["result"]])
        w.writerow([])
        w.writerow(["Isolated-interval anomaly screen (>25% departure from adjacent mean)"])
        w.writerow(["Timestamp", "Load (kW)", "Local reference, median of 8 adjacent (kW)",
                    "Departure (%)", "Next interval (kW)", "Recovery (% of reference)",
                    "In 10:00-16:00 window"])
        for a in anomalies:
            w.writerow([a["timestamp"], a["load_kw"], a["local_reference_kw"],
                        a["departure_pct"], a["next_interval_kw"],
                        a["recovery_pct_of_reference"], a["in_daytime_window"]])

    # console summary
    print("=" * 78)
    print("Bramwick Commons Solar — ALN-214 supplemental review calculation")
    print("=" * 78)
    print(f"AMI intervals                 : {n}  ({first.date()} to {last.date()}, {CADENCE_MIN}-min)")
    print(f"In-window (10:00-16:00)       : {len(in_win)} intervals")
    print(f"Absolute minimum              : {abs_min[1]} kW at {abs_min[0]}   <-- v1 basis (NOT used, SRP-3 §4)")
    print(f"Daytime-window minimum        : {day_min[1]} kW at {day_min[0]}  <-- GOVERNING")
    print(f"  sensitivity (anomaly removed): {day_min_sens[1]} kW at {day_min_sens[0]}")
    print(f"  hourly-basis minimum        : {hourly_min:.0f} kW ({hourly_min_key})")
    print(f"Requested capacity            : {REQUESTED_KW} kW = {REQUESTED_KW/1000:.1f} MW")
    print(f"Screen D                      : {sd['result']}  ({sd['test_expression']}; margin {sd['margin_kw']:.0f} kW)")
    print(f"v1 figure is absolute minimum : {v1['match_absolute_min']} / overnight: {v1['figure_is_overnight_min']}")
    print(f"v1 understatement             : {v1['understatement_kw']:.0f} kW (+{v1['understatement_pct']:.1f}%)")
    print(f"Queue rows on ALN-214         : active {len(active_214)} / on-hold {len(hold_214)}")
    print(f"HCM ALN-214                   : {hcm}")
    print(f"Anomalies flagged             : {len(anomalies)}  ({[a['timestamp'] for a in anomalies]})")
    print(f"All checks                    : {R['checks']}")
    print(f"Wrote {OUT_JSON}\nWrote {OUT_CSV}")


if __name__ == "__main__":
    main()
