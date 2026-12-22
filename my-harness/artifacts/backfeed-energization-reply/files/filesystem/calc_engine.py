#!/usr/bin/env python3
"""
calc_engine.py -- single source of truth for the Halbray Field Solar Site 3
pre-PTO backfeed determination (PXA-2024-0002), worked from the records as they
stand at 07/14/2025.

Every number and every status quoted in the reply letter and in the OpenProject
work package is produced here and written to results.json. Nothing is typed by
hand into a deliverable.

Sources (cited per item below):
  ISA   Contracts/ISA-Halbray-Field-Site-3_Executed_Summary.pdf  (Rev Final, 11/18/2024)
  PERM  Correspondence/2025-05-12_Kelloway_Township_Electrical_Permit_EP-25-0418.pdf
  CX    Commissioning/PXA-2024-0002_Halbray_Commissioning_Checklist.pdf (CX-HB-03 Rev 0, 07/14/2025)
  EQP   Equipment/PXA-2024-0002_Halbray_Equipment_Schedule.xlsx (E-201 Rev B, 06/20/2025)
  SKID  Equipment/PXA-2024-0002_Halbray_Inverter_Skid_Schedule.xlsx (E-301 Rev B, 06/20/2025)
  AUX   Equipment/PXA-2024-0002_Halbray_Auxiliary_Power_and_Controls_Schedule.xlsx (E-202 Rev B, 06/20/2025)
  CEL   Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx (published 04/30/2025)
  DIS   Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf
  TCS   Standards/TCS-02_Telemetry_Comms_Standard.pdf
  DPS   Standards/DPS-07_Rev2_Distribution_Protection_Standard.pdf
  ENG   Standards/Witness_Test_Waiver_Procedure.pdf (ENG-PRC-014 Rev 3)
  TAR   Standards/Tariff_Excerpt_S12_Interconnection.pdf
  AQ    Queue/2025-07-14_Active_Queue_Report.xlsx
  EQPREG Equipment/Completed_Sites_Awaiting_Equipment.xlsx (DER-EQP-COMPL Rev 3, 07/14/2025)
  PTOLOG Equipment/SOC_PTO_Hold_Log.xlsx (DER-EQP-SOC-PTOH, 07/14/2025)
  LTR   Correspondence/2025-07-09_Halbray_Backfeed_Request.pdf
"""
import json, math, datetime as dt

R = {}
R["generated_for"] = "Halbray Field Solar Site 3 (PXA-2024-0002) pre-PTO backfeed determination"
R["record_date"] = "2025-07-14"

# ---------------------------------------------------------------- key dates
def wd(d):
    return dt.date.fromisoformat(d).strftime("%A")

DATES = {
    "isa_executed": "2024-11-18",
    "queue_date": "2024-01-03",
    "permit_issued": "2025-05-12",
    "poi_recloser_settings_issued": "2025-06-16",
    "construction_completed_per_customer": "2025-07-03",
    "rtu_e2e_test_accepted": "2025-07-02",
    "poi_recloser_sat_accepted": "2025-07-07",
    "revenue_meter_set": "2025-07-08",
    "backfeed_request": "2025-07-09",
    "record_date": "2025-07-14",
    "ahj_final_inspection_booked": "2025-07-24",
    "requested_energization": "2025-07-29",
}
R["dates"] = {k: {"date": v, "weekday": wd(v)} for k, v in DATES.items()}
bd_between = 0
d = dt.date(2025, 7, 24)
while d < dt.date(2025, 7, 29):
    d += dt.timedelta(days=1)
    if d.weekday() < 5:
        bd_between += 1
R["business_days_between_inspection_and_backfeed"] = bd_between  # Fri 07/25, Mon 07/28, Tue 07/29

# ---------------------------------------------------------------- site electrical data
nameplate_kw = 4 * (2 * 225 + 1 * 125)          # SKID Skids tab: 2 x NG-XT-225 + 1 x NG-XT-125 per skid
R["inverters"] = {
    "NG-XT-225_count": 4 * 2, "NG-XT-225_kw_each": 225,
    "NG-XT-125_count": 4 * 1, "NG-XT-125_kw_each": 125,
    "skids": 4, "nameplate_kw_total": nameplate_kw,
    "source": "SKID Skids tab (E-301 Rev B); CX item 'Nameplate: 2.3 MW ac (2,300 kW), four inverter skids'",
}
v_ll_800 = 0.800   # kV, T-1 secondary 800Y/462 V per EQP Equipment tab
v_ll_132 = 13.2    # kV, T-1 primary
s_t1_kva = 2500.0
z_t1 = 0.0575

def amps(kva, kv):
    return kva / (math.sqrt(3) * kv)

R["derived"] = {
    "T1_primary_fla_A": round(amps(s_t1_kva, v_ll_132), 1),          # schedule states 109 A
    "T1_secondary_fla_A": round(amps(s_t1_kva, v_ll_800), 0),         # schedule states 1804 A
    "T1_secondary_bolted_fault_kA": round(amps(s_t1_kva, v_ll_800) / z_t1 / 1000, 1),  # EQP states 31.4 kA
    "NG_XT_225_output_A": round(amps(225, v_ll_800), 1),              # SKID states 162.4 A
    "NG_XT_125_output_A": round(amps(125, v_ll_800), 1),              # SKID states 90.2 A
    "skid_output_A": round(amps(575, v_ll_800), 0),                   # SKID states 415 A
    # AUX tab: AUX-1 800 V, 3-phase, 100 A main lugs, eight 15 A branch circuits to TC-1 to TC-8
    "aux1_max_kva_at_100A": round(math.sqrt(3) * 800.0 * 100.0 / 1000.0, 1),
    "aux1_pct_of_T1": round((math.sqrt(3) * 800.0 * 100.0 / 1000.0) / s_t1_kva * 100, 1),
    "aux1_primary_A": round(amps(math.sqrt(3) * 800.0 * 100.0 / 1000.0, v_ll_132), 1),
    "note": "Backfeed is a load-only condition: only station auxiliaries (AUX-1, eight 15 A branch "
            "circuits to tracker controllers TC-1 to TC-8) are energised; inverters isolated.",
}


# ---------------------------------------------------------------- equipment ratings, read from the schedules
import re as _re
import openpyxl  # noqa: E402  (imported here; also used by the CEL block below)

_wb = openpyxl.load_workbook("/filesystem/Equipment/PXA-2024-0002_Halbray_Equipment_Schedule.xlsx",
                             data_only=True)
_eq = {}
for _r in _wb["Equipment"].iter_rows(min_row=2, values_only=True):
    _eq[_r[0]] = (_r[1] or "") + " " + (_r[3] or "")
_wb2 = openpyxl.load_workbook("/filesystem/Equipment/PXA-2024-0002_Halbray_Inverter_Skid_Schedule.xlsx",
                              data_only=True)
_ad = dict((_r[0], (_r[1] or "") + " " + (_r[2] or "")) for _r in _wb2["Disconnects"].iter_rows(min_row=2, values_only=True))
_wb3 = openpyxl.load_workbook("/filesystem/Equipment/PXA-2024-0002_Halbray_Auxiliary_Power_and_Controls_Schedule.xlsx",
                              data_only=True)
_aux = {}
for _r in _wb3["Panelboard"].iter_rows(min_row=2, values_only=True):
    _aux[_r[0]] = (_r[1] or "") + " " + (_r[3] or "")


def _num(pattern, text, cast=float):
    m = _re.search(pattern, text)
    if not m:
        raise SystemExit("could not read %r from the schedule text %r" % (pattern, text))
    return cast(m.group(1).replace(",", ""))


E = {}
E["t1_kva"] = _num(r"([\d,]+)\s*kVA", _eq["T-1"], int)
E["t1_z_pct"] = _num(r"impedance ([\d.]+)\s*%", _eq["T-1"], float)
E["t1_primary_kv"] = _num(r"([\d.]+)\s*kV grounded wye", _eq["T-1"], float)
E["t1_secondary_v"] = _num(r"to (\d+)Y", _eq["T-1"], int)
E["t1_secondary_kv_equiv"] = E["t1_secondary_v"] / 1000.0
E["t1_primary_fla_A_schedule"] = _num(r"primary current ([\d,]+)\s*A", _eq["PSW-1"], int)
E["psw1_kv"] = _num(r"([\d.]+)\s*kV", _eq["PSW-1"], float)
E["psw1_A"] = _num(r"kV, ([\d,]+)\s*A", _eq["PSW-1"], int)
E["psw1_fuse"] = _re.search(r"with ([0-9A-Z]+) current-limiting fuses", _eq["PSW-1"]).group(1)
E["csb1_v"] = _num(r"([\d,]+)\s*V, 3-phase", _eq["CSB-1"], int)
E["csb1_bus_A"] = _num(r"([\d,]+)\s*A bus", _eq["CSB-1"], int)
E["csb1_main_A"] = _num(r"([\d,]+)\s*A main breaker", _eq["CSB-1"], int)
E["csb1_feeder_A"] = _num(r"four ([\d,]+)\s*A feeder breakers", _eq["CSB-1"], int)
E["csb1_fault_kA"] = _num(r"available fault current at CSB-1 ([\d.]+)\s*kA", _eq["CSB-1"], float)
E["csb1_fault_rating_kA"] = _num(r"([\d,]+)\s*kA rated", _eq["CSB-1"], int)
E["aux1_A"] = _num(r"([\d,]+)\s*A main lugs", _aux["AUX-1"], int)
E["aux1_v"] = _num(r"([\d,]+)\s*V, 3-phase", _aux["AUX-1"], int)
E["aux1_breakers"] = _re.search(r"Branch breakers: (\w+) 3-pole 15 A", _aux["AUX-1"]).group(1)
E["ad_A"] = _num(r"^([\d,]+)\s*A", _ad["AD-1 to AD-4"], int)
E["ad_kv"] = _num(r"([\d,]+)\s*V ac fused disconnect", _ad["AD-1 to AD-4"], int)
E["skid_breakers"] = "2 x 225 A, 1 x 125 A"
E["source"] = ("Equipment Schedule E-201 Rev B (T-1, PSW-1, CSB-1); Inverter Skid Schedule E-301 Rev B "
               "(Disconnects tab, AD-1 to AD-4); Auxiliary Power and Controls Schedule E-202 Rev B (AUX-1)")
R["equipment"] = E

# ---------------------------------------------------------------- commissioning readiness (CX 07/14/2025)
READY = [
    {"item": "Interconnection Service Agreement", "basis": "ISA-Halbray-Field-Site-3",
     "status": "Executed 11/18/2024", "ok": True},
    {"item": "Utility RTU installed and end-to-end point-to-point test", "basis": "TCS-02 §3.6",
     "status": "Accepted by SCADA/EMS Engineering (M. Deele), 07/02/2025", "ok": True},
    {"item": "POI recloser settings and protection coordination study", "basis": "DPS-07 §5.1",
     "status": "Issued by Distribution Protection Engineering (N. Achterberg, P.E.), 06/16/2025", "ok": True},
    {"item": "POI recloser site acceptance, items 1 to 7", "basis": "DPS-07 §6.2",
     "status": "Complete and accepted in writing by Distribution Protection Engineering, 07/07/2025", "ok": True},
    {"item": "Revenue meter RM-0002", "basis": "ISA",
     "status": "Set by Alleniom Metering, 07/08/2025", "ok": True},
    {"item": "Inverter CEL check", "basis": "ENG-PRC-014 §4.1",
     "status": "NG-XT-225 (8) and NG-XT-125 (4) in the body of CEL-2025-Q2", "ok": True},
    {"item": "AHJ final inspection and final approval", "basis": "Permit EP-25-0418",
     "status": "Final inspection BOOKED for 07/24/2025; no final approval on file at 07/14/2025", "ok": False},
    {"item": "Witness test determination", "basis": "ENG-PRC-014 §4.1",
     "status": "At the permission-to-operate request (not a backfeed prerequisite)", "ok": None},
    {"item": "SOC confirmation of live telemetry", "basis": "TCS-02 §5",
     "status": "At the permission-to-operate request (not a backfeed prerequisite)", "ok": None},
]
R["commissioning_items"] = READY

# ---------------------------------------------------------------- CEL verification against current edition
import openpyxl
wb = openpyxl.load_workbook("/filesystem/Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx", data_only=True)
ws = wb["Inverters"]
cel = {(r[0], r[1]): {"kw": r[2], "basis": r[3], "effective": r[4]} for r in ws.iter_rows(min_row=2, values_only=True) if r[1]}
R["cel_check"] = {
    "edition": "CEL-2025-Q2 (published 04/30/2025; supersedes CEL-2024-Q4)",
    "NG-XT-225": cel.get(("Nordreem Grid", "NG-XT-225")),
    "NG-XT-125": cel.get(("Nordreem Grid", "NG-XT-125")),
    "both_listed": all(("Nordreem Grid", m) in cel for m in ("NG-XT-225", "NG-XT-125")),
}

# ---------------------------------------------------------------- queue / register posture
wbq = openpyxl.load_workbook("/filesystem/Queue/2025-07-14_Active_Queue_Report.xlsx", data_only=True)
row = None
for r in wbq["Active Queue"].iter_rows(min_row=2, values_only=True):
    if r[0] == "PXA-2024-0002":
        row = r
R["queue_record"] = {"project_id": row[0], "customer": row[1], "site": row[2], "capacity": row[3],
                     "feeder": row[4], "queue_date": str(row[5])[:10], "status": row[6]} if row else None

def in_register(path, sheet):
    wbx = openpyxl.load_workbook(path, data_only=True)
    hits = []
    for r in wbx[sheet].iter_rows(values_only=True):
        if any(isinstance(c, str) and ("Halbray" in c or "PXA-2024-0002" in c) for c in r):
            hits.append([str(c) for c in r])
    return hits

R["halbray_in_equipment_register"] = in_register("/filesystem/Equipment/Completed_Sites_Awaiting_Equipment.xlsx", "Register")
R["halbray_in_soc_pto_hold_log"] = in_register("/filesystem/Equipment/SOC_PTO_Hold_Log.xlsx", "Entries")

# ---------------------------------------------------------------- the determination
R["determination"] = {
    "answer": "NO on the record as it stands at 07/14/2025 - one item stands in the way",
    "blocker": "Kelloway Township final electrical approval under permit EP-25-0418 is not on file",
    "governing_text": "Permit EP-25-0418, 'Final inspection' line: 'No permitted work shall be energized "
                      "before final approval.' Adopted code: NFPA 70 (NEC) 2023 edition, adopted by "
                      "Township Ordinance 2024-03.",
    "permit_scope": "2.3 MW ac ground-mounted PV: four inverter skids, the ac collection system, a "
                    "2,500 kVA pad-mounted step-up transformer and its 13.2 kV interconnection.",
    "why_this_bites_us": "The equipment the requested backfeed would energize from ALN-159 - T-1 and its "
                         "13.2 kV primary switch PSW-1 and the 800 V collection system CSB-1/C-1 to C-4 - is "
                         "within the permitted scope. Energizing it would energize permitted work that the "
                         "authority having jurisdiction has not released.",
    "clears_when": "Kelloway Township Building Department passes the final inspection and issues final "
                   "approval in writing, and that approval is transmitted to the DER Program Office on or "
                   "before 07/28/2025.",
    "cannot_be_waived": "Neither the ISA nor any Alleniom standard can substitute for the AHJ's approval; "
                        "the ISA pre-PTO backfeed term is permissive ('the Company may energize') and is "
                        "exercised on a record that is lawful, not in place of one that is not.",
}

# items the customer must close before the backfeed
R["customer_actions"] = [
    {"short": "Kelloway Township final inspection passed and the Township's written final approval obtained",
     "action": "Pass the Kelloway Township final inspection under EP-25-0418 and obtain the Township's "
               "written final approval",
     "rests_on": "Permit EP-25-0418 (issued 05/12/2025), final inspection line",
     "by": "Halbray Community Solar LP / Tamsworth Electrical Constructors Inc. (permit holder, "
           "Lic. #EC-11847), with Kelloway Township Building Department (G. Telford, Electrical Inspector, (612) 555-0391)",
     "due": "2025-07-28"},
    {"short": "Written final approval transmitted to the DER Program Office",
     "action": "Transmit the Township's written final approval to the DER Program Office "
               "(der.program@alleniom.com) and to Commissioning",
     "rests_on": "Permit EP-25-0418; CX-HB-03 item 'AHJ final inspection'",
     "by": "Halbray Community Solar LP", "due": "2025-07-28"},
    {"short": "Written confirmation that the generating facility stays disabled for the whole backfeed "
              "(see section 3.2)",
     "action": "Written confirmation that the generating facility will stay disabled for the duration of "
               "the backfeed: skid disconnects AD-1 to AD-4 open and padlocked, inverter start inhibited, "
               "no parallel operation",
     "rests_on": "ISA pre-PTO backfeed term: 'During a backfeed the generating facility stays disabled and "
                 "does not operate in parallel'; SKID Disconnects tab (AD-1 to AD-4, 600 A, padlockable)",
     "by": "Halbray Community Solar LP", "due": "2025-07-28"},
    {"short": "24-hour site contact, site access and the points to be opened, tagged and locked "
              "(see section 3.2)",
     "action": "Nominate a 24-hour site contact and confirm site access for the switching crew, and confirm "
               "the isolation points to be opened and tagged (PSW-1, CSB-1 main, C-1 to C-4, AD-1 to AD-4)",
     "rests_on": "ISA: 'Distribution Operations performs the switching for a backfeed under its own "
                 "switching order'; EQP Equipment tab (PSW-1 padlockable; CSB-1 main 2,000 A; C-1 to C-4 600 A)",
     "by": "Halbray Community Solar LP", "due": "2025-07-25"},
]

# items held with other groups (not blockers in this reply)
R["separate_review"] = [
    {"item": "Utility RTU and POI recloser", "with": "SCADA/EMS Engineering and Distribution Protection Engineering",
     "posture": "Accepted 07/02/2025 (TCS-02 §3.6) and 07/07/2025 (DPS-07 §6.2) - complete"},
    {"item": "POI recloser settings and protection coordination study",
     "with": "Distribution Protection Engineering (issuer)",
     "posture": "Issued 06/16/2025 (DPS-07 §5.1); held outside the DER Program record"},
    {"item": "Backfeed switching", "with": "Distribution Operations",
     "posture": "To be performed under its own switching order once the AHJ approval is on file"},
    {"item": "Queue position", "with": "Meera Vellanki, Interconnection Studies",
     "posture": "PXA-2024-0002, queue date 01/03/2024, status 'ISA executed' (07/14/2025 active queue "
                "report); unaffected by a backfeed"},
    {"item": "System impact study and its conditions", "with": "Interconnection Studies",
     "posture": "Held outside the DER Program record; not engaged by a load-only backfeed"},
]

json.dump(R, open("/filesystem/results.json", "w"), indent=2)

# ---------------------------------------------------------------- console summary / sanity checks
print("record date", R["record_date"])
print("nameplate_kw", nameplate_kw, "(schedule/CX state 2300 kW) ->", "OK" if nameplate_kw == 2300 else "MISMATCH")
print("T1 primary FLA  %.1f A (schedule 109 A)" % R["derived"]["T1_primary_fla_A"])
print("T1 secondary FLA %.0f A (schedule 1804 A)" % R["derived"]["T1_secondary_fla_A"])
print("T1 fault at CSB-1 %.1f kA (schedule 31.4 kA)" % R["derived"]["T1_secondary_bolted_fault_kA"])
print("skid output %.0f A (schedule 415 A)" % R["derived"]["skid_output_A"])
print("AUX-1 max %.1f kVA = %.1f%% of T-1 (%.1f A at 13.2 kV)" % (
    R["derived"]["aux1_max_kva_at_100A"], R["derived"]["aux1_pct_of_T1"], R["derived"]["aux1_primary_A"]))
print("equipment:", {k: v for k, v in E.items() if k != "source"})
print("CEL both listed:", R["cel_check"]["both_listed"])
print("queue row:", R["queue_record"])
print("in equipment register:", R["halbray_in_equipment_register"], " in SOC PTO hold log:", R["halbray_in_soc_pto_hold_log"])
print("business days 07/24 -> 07/29:", bd_between)
print("07/29/2025 is a", wd("2025-07-29"))
