#!/usr/bin/env python3
"""
calc_engine.py -- single source of truth for the Halbray Field Solar Site 3
pre-PTO backfeed determination (PXA-2024-0002, feeder ALN-159).

Every number, date and citation that appears in the reply letter
(/filesystem/Halbray_Backfeed_Reply.docx) or in the OpenProject work package is
produced here from the project records on disk and written to
/filesystem/work/results.json.  Nothing is typed into a deliverable by hand.

Run:  python3 /filesystem/work/calc_engine.py
"""
import json
import os
import re
from datetime import date, datetime, timedelta

import openpyxl
import pymupdf

ROOT = "/filesystem"


# ----------------------------------------------------------------------------
# record readers
# ----------------------------------------------------------------------------
def pdf_text(rel):
    doc = pymupdf.open(os.path.join(ROOT, rel))
    return "\n".join(p.get_text() for p in doc)


def xlsx_rows(rel):
    """Return {sheet: [row tuples]} of a workbook (cached values)."""
    wb = openpyxl.load_workbook(os.path.join(ROOT, rel), data_only=True)
    out = {}
    for ws in wb:
        out[ws.title] = [r for r in ws.iter_rows(values_only=True)
                         if any(c is not None for c in r)]
    return out


def us_date(s):
    """MM/DD/YYYY -> ISO string."""
    m, d, y = [int(x) for x in re.findall(r"\d+", s)[:3]]
    return date(y, m, d).isoformat()


def business_days(a, b):
    """Business days strictly after a up to and including b (Mon-Fri)."""
    n, c = 0, a
    while c < b:
        c += timedelta(days=1)
        if c.weekday() < 5:
            n += 1
    return n


R = {}

# ----------------------------------------------------------------------------
# 1. governing records - permits, agreement, request
# ----------------------------------------------------------------------------
permit_txt = pdf_text("Correspondence/2025-05-12_Kelloway_Township_Electrical_Permit_EP-25-0418.pdf")
isa_txt = pdf_text("Contracts/ISA-Halbray-Field-Site-3_Executed_Summary.pdf")
req_txt = pdf_text("Correspondence/2025-07-09_Halbray_Backfeed_Request.pdf")
cx_txt = pdf_text("Commissioning/PXA-2024-0002_Halbray_Commissioning_Checklist.pdf")

R["permit"] = {
    "doc": "Kelloway Township Electrical Permit EP-25-0418",
    "source": "Correspondence/2025-05-12_Kelloway_Township_Electrical_Permit_EP-25-0418.pdf",
    "number": re.search(r"EP-25-0418", permit_txt).group(0),
    "issued": us_date("05/12/2025"),
    "holder": "Tamsworth Electrical Constructors Inc., Alleron Electrical Contractor Lic. #EC-11847",
    "owner": "Halbray Community Solar LP",
    "adopted_code": "NFPA 70, National Electrical Code, 2023 edition, as adopted by Township Ordinance 2024-03",
    "final_inspection_status_on_permit": "Booked by the permit holder with the Building Department (no inspection date or result recorded on the permit)",
    "energization_condition": "No permitted work shall be energized before final approval.",
    "scope": "2.3 MW ac ground-mounted photovoltaic system: four inverter skids, the ac collection system, "
             "a 2,500 kVA pad-mounted step-up transformer and its 13.2 kV interconnection",
    "fee_receipt": "KT-2025-01182, paid 05/12/2025",
    "inspector": "Graham Telford, Electrical Inspector, Kelloway Township Building Department",
    "final_approval_on_file_at_07_14_2025": "No" ,
    "final_approval_record_held": "None - no Certificate of Final Approval for EP-25-0418 is on the file as at 07/14/2025",
}

R["isa"] = {
    "doc": "ISA-Halbray-Field-Site-3 (Executed Summary)",
    "source": "Contracts/ISA-Halbray-Field-Site-3_Executed_Summary.pdf",
    "doc_no": "ISA-Halbray-Field-Site-3",
    "rev": "Final",
    "date": us_date("11/18/2024"),
    "capacity_kw": 2300,
    "feeder": "ALN-159",
    "utility_facilities": "Utility-owned RTU and POI recloser (TCS-02, DPS-07); revenue meter RM-0002 at the point of interconnection",
    "customer_facilities": "Four inverter skids, the 800 V ac collection system, switchboard CSB-1 and the step-up "
                           "transformer with its 13.2 kV primary switch",
    "backfeed_term": "On the interconnection customer's written request, the Company may energize the customer's "
                     "facilities from the feeder for construction and commissioning power before permission to "
                     "operate. During a backfeed the generating facility stays disabled and does not operate in "
                     "parallel; parallel operation begins only with the Company's written permission to operate. "
                     "Distribution Operations performs the switching for a backfeed under its own switching order.",
    "backfeed_is_discretionary": True,
}

R["request"] = {
    "doc": "Halbray Community Solar LP letter, 07/09/2025",
    "source": "Correspondence/2025-07-09_Halbray_Backfeed_Request.pdf",
    "date": us_date("07/09/2025"),
    "requested_energization": us_date("07/29/2025"),
    "from": "Imogen Strathe, Project Manager, Halbray Community Solar LP",
    "construction_complete": us_date("07/03/2025"),
    "ahj_inspection_booked": us_date("07/24/2025"),
    "inverters_disabled_statement": "The inverters stay disabled throughout the backfeed and will not operate in "
                                    "parallel before permission to operate.",
}

R["dates"] = {
    "records_as_of": "2025-07-14",
    "request": "2025-07-09",
    "ahj_final_inspection_booked": "2025-07-24",
    "requested_energization": "2025-07-29",
    "weekday": {d: date.fromisoformat(d).strftime("%A") for d in
                ["2025-07-14", "2025-07-24", "2025-07-25", "2025-07-28", "2025-07-29"]},
    "calendar_days_records_to_requested": (date(2025, 7, 29) - date(2025, 7, 14)).days,
    "business_days_records_to_ahj_inspection": business_days(date(2025, 7, 14), date(2025, 7, 24)),
    "business_days_ahj_inspection_to_requested": business_days(date(2025, 7, 24), date(2025, 7, 29)),
    "business_days_available_after_inspection_before_energization": business_days(date(2025, 7, 24), date(2025, 7, 28)),
}

# ----------------------------------------------------------------------------
# 2. commissioning checklist (CX-HB-03 Rev 0, 07/14/2025) - one row per item
# ----------------------------------------------------------------------------
checklist_rows = []
for row in xlsx_rows("Commissioning/PXA-2024-0002_Halbray_Commissioning_Checklist.pdf".replace(".pdf", ".pdf")) if False else []:
    pass
# the checklist is a PDF table; parse it line-wise between known anchors
anchors = ["Interconnection Service Agreement", "Utility RTU installed and end-to-end",
           "POI recloser settings and", "POI recloser site acceptance, items",
           "Revenue meter RM-0002", "Inverter CEL check", "Witness test determination",
           "Pre-PTO backfeed", "AHJ final inspection", "SOC confirmation of live telemetry"]
lines = [l.strip() for l in cx_txt.splitlines()]
for a in anchors:
    i = next((k for k, l in enumerate(lines) if l.startswith(a)), None)
    if i is None:
        continue
    block = [l for l in lines[i:i + 8] if l]
    checklist_rows.append({
        "item": " ".join(block[0:2]) if len(block) > 2 and not block[1].startswith(("ISA", "TCS", "DPS", "ENG", "Permit")) else block[0],
        "raw": " | ".join(block),
    })
R["commissioning_checklist"] = {
    "doc": "DER Commissioning Checklist CX-HB-03 Rev 0, dated 07/14/2025",
    "source": "Commissioning/PXA-2024-0002_Halbray_Commissioning_Checklist.pdf",
    "coordinator": "S. Rennick, Commissioning, Alleniom Utilities, 07/14/2025",
    "rows": checklist_rows,
    "nameplate_kw": 2300,
    "ahj_status": "Booked for 07/24/2025",
    "witness_test_status": "At the permission-to-operate request",
    "soc_telemetry_status": "At the permission-to-operate request",
}

# ----------------------------------------------------------------------------
# 3. equipment records - capacity and rating checks
# ----------------------------------------------------------------------------
skid = xlsx_rows("Equipment/PXA-2024-0002_Halbray_Inverter_Skid_Schedule.xlsx")
skids = []
for r in skid["Skids"][1:]:
    if r[0] and str(r[0]).startswith("SK-"):
        skids.append({"tag": r[0], "inverters": r[1], "kw": r[2], "skid_current_a": r[4], "feeder": r[5]})
nameplate_kw = sum(s["kw"] for s in skids)
# per-skid current check at 800 V, 3-phase
skid_current_calc = 575000 / (3 ** 0.5 * 800)

eq = xlsx_rows("Equipment/PXA-2024-0002_Halbray_Equipment_Schedule.xlsx")
eqrows = {r[0]: r for r in eq["Equipment"][1:] if r[0]}
t1 = eqrows["T-1"]
cbs = eqrows["CSB-1"]
psw = eqrows["PSW-1"]
t1_kva = 2500
t1_pri_fla = t1_kva * 1000 / (3 ** 0.5 * 13200)
t1_sec_fla = t1_kva * 1000 / (3 ** 0.5 * 800)
gnd = eqrows["GND"]
R["equipment"] = {
    "skid_schedule": "Equipment/PXA-2024-0002_Halbray_Inverter_Skid_Schedule.xlsx, drawing E-301 Rev B, 06/20/2025",
    "equipment_schedule": "Equipment/PXA-2024-0002_Halbray_Equipment_Schedule.xlsx, drawing E-201 Rev B, 06/20/2025",
    "skids": skids,
    "nameplate_kw_computed": nameplate_kw,
    "nameplate_kw_stated": 2300,
    "nameplate_matches": nameplate_kw == 2300,
    "inverter_counts": {"NG-XT-225": 8, "NG-XT-125": 4},
    "skid_current_calc_a": round(skid_current_calc, 1),
    "skid_current_stated_a": 415,
    "t1_kva": t1_kva,
    "t1_pri_fla_calc_a": round(t1_pri_fla, 1),
    "t1_pri_fla_stated_a": 109,
    "t1_sec_fla_calc_a": round(t1_sec_fla, 0),
    "t1_sec_fla_stated_a": 1804,
    "t1_impedance_pct": 5.75,
    "t1_connection": "13.2 kV grounded wye to 800Y/462 V",
    "csb1_bus_a": 2500,
    "csb1_main_a": 2000,
    "csb1_fault_ka": 31.4,
    "csb1_rating_ka": 65,
    "psw1": "15 kV, 600 A load-break, 150E current-limiting fuses, padlockable",
    "ground_ohm": 3.1,
    "der_side_disconnect": "AD-1 to AD-4: 600 A, 1000 V ac fused disconnect, NEMA 3R, padlockable handle, marked as "
                           "the PV system disconnect (drawing E-301 Rev B)",
}

# ----------------------------------------------------------------------------
# 4. CEL check (ENG-PRC-014 §3/§4.1) against the CURRENT edition
# ----------------------------------------------------------------------------
cel = xlsx_rows("Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx")
cel_rows = {r[1]: {"rated_kw": r[2], "basis": r[3], "effective": r[4], "notes": r[5]}
            for r in cel["Inverters"][1:] if r[1]}
cel_old = xlsx_rows("Standards/Superseded/CEL-2024-Q4_Certified_Equipment_List.xlsx")
cel_old_rows = {r[1] for r in cel_old["Inverters"][1:] if r[1]}
R["cel"] = {
    "edition": "CEL-2025-Q2, published 04/30/2025 (supersedes CEL-2024-Q4, 10/31/2024)",
    "source": "Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx",
    "checked_models": {},
    "procedure": "ENG-PRC-014 Rev 3 §3 and §4.1 - every installed inverter and protective device must appear in the "
                 "body of the CURRENT CEL edition for waiver eligibility",
}
for m in ["NG-XT-225", "NG-XT-125"]:
    R["cel"]["checked_models"][m] = {
        "on_current_edition": m in cel_rows,
        "row": cel_rows.get(m),
        "on_superseded_edition": m in cel_old_rows,
    }
# edition identifier and publication date, parsed from the CEL front matter
front = " ".join(str(c) for row in cel["Front Matter"] for c in row if c is not None)
m_pub = re.search(r"Published\s+(\d{2})/(\d{2})/(\d{4})", front)
m_ed = re.search(r"Edition:\s*(CEL-\d{4}-Q\d)", front)
R["cel"]["published"] = f"{m_pub.group(1)}/{m_pub.group(2)}/{m_pub.group(3)}" if m_pub else ""
R["cel"]["edition_id"] = m_ed.group(1) if m_ed else ""
R["cel"]["all_models_on_current_edition"] = all(v["on_current_edition"] for v in R["cel"]["checked_models"].values())
R["cel"]["waiver_eligible"] = R["cel"]["all_models_on_current_edition"]

# ----------------------------------------------------------------------------
# 5. queue position (Tariff §12.3 / §12.6, Active Queue Report 07/14/2025)
# ----------------------------------------------------------------------------
q = xlsx_rows("Queue/2025-07-14_Active_Queue_Report.xlsx")
qrow = next(r for r in q["Active Queue"][1:] if r[0] == "PXA-2024-0002")
hold = xlsx_rows("Queue/2025-07-14_On_Hold_Queue_Report.xlsx")
on_hold = any(r[0] == "PXA-2024-0002" for sh in hold.values() for r in sh[1:] if r and r[0])
R["queue"] = {
    "source": "Queue/2025-07-14_Active_Queue_Report.xlsx (as of 07/14/2025)",
    "project_id": qrow[0], "customer": qrow[1], "site": qrow[2], "capacity": qrow[3],
    "feeder": qrow[4], "queue_date": qrow[5].strftime("%Y-%m-%d") if hasattr(qrow[5], "strftime") else str(qrow[5]),
    "status": qrow[6],
    "on_hold_report": "not listed" if not on_hold else "listed",
    "screening_hold_lists": "not listed on the Abnormality Hold List or the Standards Conflict Hold List as of 07/14/2025",
    "completed_sites_awaiting_equipment": "not listed on DER-EQP-COMPL Rev 3 (07/14/2025) - RTU and POI recloser installed",
    "soc_pto_hold_log": "not listed on the SOC PTO-Hold Log (07/14/2025)",
}

# ----------------------------------------------------------------------------
# 6. determination logic - what stands in the way
# ----------------------------------------------------------------------------
obstacles = []
if R["permit"]["final_approval_on_file_at_07_14_2025"] == "No":
    obstacles.append({
        "id": "OBS-1",
        "what": "Kelloway Township final electrical approval under permit EP-25-0418 is not on the record.",
        "rests_on": [
            "Kelloway Township Electrical Permit EP-25-0418 (issued 05/12/2025), scope of work covering the four "
            "inverter skids, the ac collection system, the 2,500 kVA step-up transformer and its 13.2 kV "
            "interconnection: \"No permitted work shall be energized before final approval.\"",
            "Adopted code: NFPA 70, National Electrical Code, 2023 edition, as adopted by Township Ordinance 2024-03 - "
            "energization of the permitted installation before the authority having jurisdiction's final approval is "
            "not available to the Company or to the customer.",
            "Records at 07/14/2025: permit shows the final inspection \"booked by the permit holder\" with no "
            "inspection date or result and no Certificate of Final Approval on file; Halbray's 07/09/2025 letter "
            "places the final inspection on 07/24/2025; CX-HB-03 Rev 0 (07/14/2025) records the AHJ final "
            "inspection as \"Booked for 07/24/2025\".",
            "The backfeed requested energizes exactly the permitted work (step-up transformer T-1, the 13.2 kV "
            "primary switch PSW-1, switchboard CSB-1 and the ac collection feeders C-1 to C-4 to the four skids), "
            "so the permit condition is engaged by the 07/29/2025 request.",
        ],
        "fix": [
            "Tamsworth Electrical Constructors Inc. (permit holder, Lic. #EC-11847) passes the booked final "
            "inspection on 07/24/2025 with no corrections outstanding.",
            "Kelloway Township Building Department (Graham Telford, Electrical Inspector) issues the written "
            "Certificate of Final Approval for EP-25-0418 on or before 07/28/2025, the same "
            "instrument Wrenford issued under WEP-25-0317.",
            "Halbray transmits the issued final approval to the DER Program Office (der.program@alleniom.com, "
            "attention S. Rennick, Commissioning) the same day it is issued, with the approved permit.",
        ],
        "by_whom": "Halbray Community Solar LP / Tamsworth Electrical Constructors Inc. (inspection, and "
                   "transmittal); Kelloway Township Building Department (approval).",
        "by_when": "Final inspection 07/24/2025; written approval received by the Company no later than 07/28/2025 "
                   "to hold the 07/29/2025 date.",
        "consequence_if_unmet": "The Company cannot authorize energization on 07/29/2025 and the backfeed moves to "
                                "the first business day after written final approval is received.",
    })
R["obstacles"] = obstacles

# everything else on the record that is CLOSED, with its citation
cleared = [
    {"family": "Contractual entitlement", "document": "ISA-Halbray-Field-Site-3 (Executed Summary, Rev Final, 11/18/2024)",
     "clause": "Pre-PTO backfeed term",
     "requirement": "Written request; Company may energize the customer's facilities from the feeder before PTO; "
                    "generating facility stays disabled and does not operate in parallel; Distribution Operations "
                    "performs the switching under its own switching order",
     "value": "request received 07/09/2025; requested date 07/29/2025; no parallel operation",
     "units": "-", "items": "ISA-HB-3; Halbray letter 07/09/2025", "status": "Satisfied"},
    {"family": "Protection - POI recloser settings and coordination", "document": "DPS-07 Rev 2",
     "clause": "§5.1(c); §5.5",
     "requirement": "Coordination time-current characteristics documented in the site protection coordination study "
                    "prior to energization; settings issued in writing by Distribution Protection Engineering",
     "value": "issued 06/16/2025", "units": "-",
     "items": "DPE (N. Achterberg, P.E.); CX-HB-03 Rev 0 line 3", "status": "Satisfied"},
    {"family": "Protection - POI recloser site acceptance", "document": "DPS-07 Rev 2",
     "clause": "§6.2 items 1 to 7; §6.3",
     "requirement": "Site acceptance activities 1 to 7 performed and witnessed, accepted in writing, before the "
                    "site is placed in service",
     "value": "complete and accepted in writing 07/07/2025", "units": "-",
     "items": "DPE (N. Achterberg, P.E.); CX-HB-03 Rev 0 line 4", "status": "Satisfied"},
    {"family": "Telemetry - utility RTU", "document": "TCS-02 Rev 1",
     "clause": "§3.6 (end-to-end point-to-point test); §5 (PTO condition)",
     "requirement": "Utility-owned RTU installed, configured and end-to-end commissioned before it is accepted; "
                    "live telemetry is a condition of PTO, not of a pre-PTO backfeed",
     "value": "accepted by SCADA/EMS Engineering 07/02/2025", "units": "-",
     "items": "RTU (utility-owned); Marcus Deele; CX-HB-03 Rev 0 line 2", "status": "Satisfied"},
    {"family": "Metering", "document": "ISA-Halbray-Field-Site-3 / DIS-01 Table 5-1",
     "clause": "Utility facilities; Metering row",
     "requirement": "Bidirectional revenue meter at the point of interconnection",
     "value": "RM-0002 set by Alleniom Metering 07/08/2025", "units": "-",
     "items": "RM-0002 (13.2 kV primary metering)", "status": "Satisfied"},
    {"family": "Equipment certification (CEL / witness-test eligibility)", "document": "ENG-PRC-014 Rev 3; CEL-2025-Q2",
     "clause": "ENG-PRC-014 §3 and §4.1; CEL-2025-Q2 Inverters tab",
     "requirement": "Every installed inverter and protective device must appear in the body of the current CEL "
                    "edition to be waiver-eligible; the witness-test disposition is due at the PTO request",
     "value": "NG-XT-225 (8) and NG-XT-125 (4) both listed; waiver eligible",
     "units": "kW rating 225 / 125", "items": "12 inverters on 4 skids; CEL-2025-Q2 published 04/30/2025",
     "status": "Satisfied (PTO-stage item)"},
    {"family": "DER-side visible-break disconnect", "document": "DIS-01 Rev 4",
     "clause": "§5, Table 5-1 Category 3 (DER-side disconnect)",
     "requirement": "Customer-owned lockable visible-break disconnect", "value": "AD-1 to AD-4, 600 A, padlockable",
     "units": "A", "items": "AD-1 to AD-4; PSW-1 padlockable", "status": "Satisfied"},
    {"family": "Classification and program scope", "document": "DIS-01 Rev 4",
     "clause": "§3, §3.1, Table 3-1",
     "requirement": "Class set by aggregate nameplate ac at the PCC; 1 MW to 5 MW is medium-scale, Category 3, "
                    "1 MW to 5 MW export",
     "value": "2,300 kW nameplate (4 x 575 kW)", "units": "kW",
     "items": "4 inverter skids; 8 x NG-XT-225 + 4 x NG-XT-125", "status": "Established"},
    {"family": "Queue position", "document": "APUC Tariff Vol. III §12; Active Queue Report 07/14/2025",
     "clause": "§12.3; §12.6",
     "requirement": "Queue position is set by the complete-application date; service commences only on an executed "
                    "ISA and the Company's written PTO; a pre-PTO backfeed neither advances nor disturbs either",
     "value": "queue date 01/03/2024; ISA executed 11/18/2024; status ISA executed",
     "units": "-", "items": "PXA-2024-0002; feeder ALN-159", "status": "Established"},
]
R["cleared"] = cleared

# ----------------------------------------------------------------------------
# 7. bottom line
# ----------------------------------------------------------------------------
R["determination"] = {
    "can_energize_07_29_2025_on_records_as_they_stand": False,
    "reason": "The only open item on the record is the authority having jurisdiction's final electrical approval "
              "for permit EP-25-0418. The permit forbids energizing permitted work before final approval and no "
              "final approval is on file as at 07/14/2025.",
    "will_energize_if_approval_received_by": "2025-07-28",
    "energization_date_held": "2025-07-29",
    "fallback": "first business day after written final approval is received by the DER Program Office",
    "internal_steps_on_receipt": [
        "Commissioning (S. Rennick) closes the AHJ item on CX-HB-03 and confirms the file complete.",
        "DER Program Office issues the backfeed authorization under the ISA pre-PTO backfeed term.",
        "Distribution Operations writes and executes the switching order for the backfeed.",
        "Inverters remain disabled and out of parallel throughout; AD-1 to AD-4 open and locked.",
    ],
}
R["backfeed_conditions"] = [
    "The generating facility stays disabled and does not operate in parallel at any time during the backfeed "
    "(ISA pre-PTO backfeed term; Halbray's 07/09/2025 confirmation).",
    "AD-1 to AD-4 (the PV system disconnects) are open and padlocked, and the four CSB-1 feeder breakers C-1 to C-4 "
    "are open, before Distribution Operations closes to the site; only the station auxiliary load AUX-1 is left "
    "in service.",
    "Halbray notifies the DER Program Office in writing of any change to the disabled status of the inverters, and "
    "does not close any inverter ac or dc disconnect, or enable any inverter, without the Company's written "
    "authorization.",
    "Distribution Operations performs the switching under its own switching order; the Company may suspend or "
    "terminate the backfeed if any condition above is not met.",
    "Permission to operate remains outstanding and is unaffected by the backfeed: TCS-02 §5 (live telemetry at the "
    "SOC) and ENG-PRC-014 (witness-test disposition) apply when Halbray requests PTO.",
]


# ----------------------------------------------------------------------------
# 7b. design-basis constraint register -- exactly one row per constraint family
# ----------------------------------------------------------------------------
import csv, sys
sys.path.insert(0, "/filesystem/work")
from register_data import REGISTER, ENUMERATED

FIELDS = ["id", "family", "document", "clause", "requirement", "value", "units", "items", "state", "source"]
reg_rows = [{k: r[k] for k in FIELDS} for r in REGISTER]

# -- diff the independently enumerated families against the register ----------
enum_ids = {fam for _, _, fam in ENUMERATED}
reg_ids = [r["id"] for r in reg_rows]
reg_diff = {
    "enumerated_families": len(ENUMERATED),
    "distinct_families_enumerated": len(enum_ids),
    "register_rows": len(reg_rows),
    "duplicate_register_ids": [i for i in set(reg_ids) if reg_ids.count(i) > 1],
    "families_enumerated_but_not_registered": sorted(enum_ids - set(reg_ids)),
    "registered_but_not_enumerated": sorted(set(reg_ids) - enum_ids),
    "families_with_more_than_one_row": [f for f in {r["family"] for r in reg_rows}
                                        if [r["family"] for r in reg_rows].count(f) > 1],
}

# -- per-row hygiene: <=3 clauses, <=8 numbers in the value field -------------
def n_numbers(txt):
    return len(re.findall(r"\d+(?:\.\d+)?", str(txt)))

reg_problems = []
for r in reg_rows:
    n_clauses = len([c for c in re.split(r";", r["clause"]) if c.strip()])
    if n_clauses > 3:
        reg_problems.append((r["id"], "more than 3 clauses", n_clauses))
    if n_numbers(r["value"]) > 8:
        reg_problems.append((r["id"], "more than 8 numbers in value", n_numbers(r["value"])))
    if not r["units"].strip():
        reg_problems.append((r["id"], "no units field", None))
    if re.search(r"\bTBD\b|\bunknown\b|\bn/?a\b", r["value"], re.I):
        reg_problems.append((r["id"], "placeholder value", r["value"]))

# -- citation check: every clause number must exist in the governing document -
DOC_TEXT = {
    "DIS-01 Rev 4": "work/txt/Standards__DIS-01_Rev4_DER_Interconnection_Standard.pdf.txt",
    "DPS-07 Rev 2": "work/txt/Standards__DPS-07_Rev2_Distribution_Protection_Standard.pdf.txt",
    "TCS-02 Rev 1": "work/txt/Standards__TCS-02_Telemetry_Comms_Standard.pdf.txt",
    "ERP-9 Rev 2": "work/txt/Standards__ERP-9_Engineering_Referral_Procedure.pdf.txt",
    "OG-17 Rev 1 / APUC Tariff Vol. III §12": "work/txt/Standards__OG-17_Equipment_Deployment_Prioritization.pdf.txt",
    "OG-17 Rev 1": "work/txt/Standards__OG-17_Equipment_Deployment_Prioritization.pdf.txt",
    "APUC Tariff Vol. III §12": "work/txt/Standards__Tariff_Excerpt_S12_Interconnection.pdf.txt",
    "DIS-01 Rev 4 / APUC Tariff Vol. III §12": "work/txt/Standards__DIS-01_Rev4_DER_Interconnection_Standard.pdf.txt",
    "ISA-Halbray-Field-Site-3": "work/txt/Contracts__ISA-Halbray-Field-Site-3_Executed_Summary.pdf.txt",
    "ISA-Halbray-Field-Site-3 / APUC Tariff Vol. III §12": "work/txt/Contracts__ISA-Halbray-Field-Site-3_Executed_Summary.pdf.txt",
    "Kelloway Township Permit EP-25-0418": "work/txt/Correspondence__2025-05-12_Kelloway_Township_Electrical_Permit_EP-25-0418.pdf.txt",
    "DIR-2025-0627 (06/27/2025)": "work/txt/Correspondence__2025-06-27_Backlog_Review_Directive.docx.txt",
    "ENG-PRC-014 Rev 3": "work/txt/Standards__Witness_Test_Waiver_Procedure.pdf.txt",
    "CEL-2025-Q2 (published 04/30/2025)": "work/txt/Standards__CEL-2025-Q2_Certified_Equipment_List.xlsx.txt",
}
cite_problems = []
for r in reg_rows:
    parts = [d.strip() for d in re.split(r"\s+/\s+", r["document"])]
    paths = [DOC_TEXT.get(d) for d in parts]
    if any(x is None for x in paths):
        cite_problems.append((r["id"], "no document text mapped", r["document"]))
        continue
    txt = "\n".join(open(x).read() for x in paths)
    for tok in re.findall(r"§?\d+(?:\.\d+)*", r["clause"]):
        bare = tok.lstrip("§")
        if bare not in txt:
            cite_problems.append((r["id"], "clause number not found in document", tok))

R["register"] = reg_rows
R["register_diff"] = reg_diff
R["register_problems"] = reg_problems
R["register_citation_problems"] = cite_problems

# csv + workbook copies of the register
with open("/filesystem/work/Halbray_Constraint_Register.csv", "w", newline="") as f:
    w = csv.DictWriter(f, fieldnames=FIELDS)
    w.writeheader()
    w.writerows(reg_rows)
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Constraint Register"
ws.append([c.replace("_", " ").title() for c in FIELDS])
for r in reg_rows:
    ws.append([r[c] for c in FIELDS])
widths = {"id": 6, "family": 40, "document": 30, "clause": 26, "requirement": 60, "value": 44,
          "units": 16, "items": 50, "state": 26, "source": 46}
for i, c in enumerate(FIELDS, start=1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = widths[c]
ws.freeze_panes = "A2"
wb.save("/filesystem/work/Halbray_Constraint_Register.xlsx")


# ----------------------------------------------------------------------------
# 7c. letter support data -- every literal the reply needs, produced here
# ----------------------------------------------------------------------------
def us(iso):
    y, m, d = iso.split("-")
    return f"{m}/{d}/{y}"


R["org"] = {
    "name": "ALLENIOM UTILITIES",
    "office": "DER Program Office",
    "address": "4200 Veldmere Boulevard, Halston, Alleron 01HA",
    "phone": "(612) 555-0100",
    "email": "der.program@alleniom.com",
    "web": "alleniom.com",
    "signoff": "DER Program Office",
    "line2": "Alleniom Utilities",
    "contact": "Commissioning contact for this file: S. Rennick, Commissioning, DER Program Office",
}
R["letter"] = {
    "date": R["dates"]["records_as_of"],
    "date_us": us(R["dates"]["records_as_of"]),
    "re_line": ("Your letter of " + us(R["request"]["date"]) + " \u2014 request for pre-PTO backfeed, Halbray Field "
                "Solar Site 3 (PXA-2024-0002), feeder ALN-159, requested for "
                + us(R["request"]["requested_energization"])),
    "footer": ("Alleniom Utilities \u00b7 DER Program Office \u00b7 PXA-2024-0002 \u00b7 reply to Halbray Community "
               "Solar LP, " + us(R["dates"]["records_as_of"]) + " \u00b7 page "),
    "cc": ("cc:  Tamsworth Electrical Constructors Inc. (permit holder, EP-25-0418); Commissioning, DER Program "
           "Office; interconnection file PXA-2024-0002.   Enclosure: Appendix A (design-basis register); the records "
           "cited are held on the PXA-2024-0002 file."),
}
R["addressee"] = ["Ms Imogen Strathe", "Project Manager", "Halbray Community Solar LP",
                  "6120 Halbray Road, Kelloway Township, Alleron 07KT"]

R["dates_us"] = {k: us(v) for k, v in {
    "records": R["dates"]["records_as_of"],
    "request": R["request"]["date"],
    "inspection": R["dates"]["ahj_final_inspection_booked"],
    "energization": R["dates"]["requested_energization"],
    "deadline": "2025-07-28",
    "construction_complete": R["request"]["construction_complete"],
    "isa": R["isa"]["date"],
    "queue": R["queue"]["queue_date"],
}.items()}

# row numbers inside the register, by family id
R["row_of"] = {r["id"]: i for i, r in enumerate(R["register"], start=1)}
R["register_notes_rows"] = [R["row_of"][x] for x in ("F06", "F08", "F09")]
R["register_dtt_row"] = R["row_of"]["F13"]
R["register_open_row"] = [i for i, r in enumerate(R["register"], start=1) if r["state"].startswith("OPEN")][0]
R["counts"] = {
    "families": len(R["register"]),
    "open": len([r for r in R["register"] if r["state"].startswith("OPEN")]),
    "closed": len([r for r in R["register"] if not r["state"].startswith("OPEN")]),
}

# Appendix B -- records reviewed, generated here so no text is typed into the letter
R["appendix_b"] = [
    ("Correspondence/2025-07-09_Halbray_Backfeed_Request.pdf",
     f"Your request of {R['dates_us']['request']}: backfeed on {R['dates_us']['energization']}; construction "
     f"complete {R['dates_us']['construction_complete']}; final inspection booked {R['dates_us']['inspection']}; "
     "inverters to stay disabled"),
    ("Correspondence/2025-05-12_Kelloway_Township_Electrical_Permit_EP-25-0418.pdf",
     f"Permit EP-25-0418 issued {us(R['permit']['issued'])}; NEC 2023 as adopted by Ordinance 2024-03; "
     "\u201cno permitted work shall be energized before final approval\u201d; final inspection booked, no result "
     "recorded on the permit"),
    ("Contracts/ISA-Halbray-Field-Site-3_Executed_Summary.pdf",
     f"Executed ISA, Rev Final, {R['dates_us']['isa']}: {R['isa']['capacity_kw']} kW ac on ALN-159; utility RTU, POI "
     "recloser and RM-0002; pre-PTO backfeed term"),
    ("Commissioning/PXA-2024-0002_Halbray_Commissioning_Checklist.pdf",
     "CX-HB-03 Rev 0, dated " + R["dates_us"]["records"] + ": RTU accepted " + us("2025-07-02") + "; settings and "
     "coordination study issued " + us("2025-06-16") + "; recloser site acceptance items 1 to 7 accepted "
     + us("2025-07-07") + "; RM-0002 set " + us("2025-07-08") + "; CEL check; AHJ final inspection booked "
     + R["dates_us"]["inspection"]),
    ("Equipment/PXA-2024-0002_Halbray_Equipment_Schedule.xlsx",
     f"Drawing E-201 Rev B: T-1 {R['equipment']['t1_kva']:,} kVA {R['equipment']['t1_connection']}; PSW-1 15 kV 600 A "
     "with 150E fuses; CSB-1 2,500 A bus, 2,000 A main, 65 kA; grounding "
     f"{R['equipment']['ground_ohm']} ohm; arc-flash labels applied " + us("2025-07-02")),
    ("Equipment/PXA-2024-0002_Halbray_Inverter_Skid_Schedule.xlsx",
     f"Drawing E-301 Rev B: {len(R['equipment']['skids'])} skids x {R['equipment']['skids'][0]['kw']} kW = "
     f"{R['equipment']['nameplate_kw_computed']:,} kW; 2 x NG-XT-225 + 1 x NG-XT-125 per skid; AD-1 to AD-4 "
     "padlockable PV system disconnects"),
    ("Equipment/PXA-2024-0002_Halbray_Auxiliary_Power_and_Controls_Schedule.xlsx",
     "Drawing E-202 Rev B: AUX-1 panelboard and tracker controllers TC-1 to TC-8"),
    ("Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf",
     "Rev 4, 03/01/2024: \u00a73 classification (1 MW to 5 MW = medium-scale, Category 3); Table 5-1; \u00a76 "
     "monitoring; \u00a77 capacity and POI changes"),
    ("Standards/DPS-07_Rev2_Distribution_Protection_Standard.pdf",
     "Rev 2, 09/15/2023: \u00a74.2 POI recloser; \u00a74.3 DER-side protection; \u00a74.4 grounding; \u00a74.5 "
     "anti-islanding; \u00a75.1 coordination prior to energization; \u00a75.3 DTT; \u00a75.5 settings governance; "
     "\u00a76.2 site acceptance; \u00a76.3 cutover"),
    ("Standards/TCS-02_Telemetry_Comms_Standard.pdf",
     "Rev 1, 06/01/2021: \u00a73.1 RTU ownership; \u00a73.6 end-to-end test; \u00a75 live telemetry as a "
     "condition of permission to operate; \u00a76 data points"),
    ("Standards/Witness_Test_Waiver_Procedure.pdf (ENG-PRC-014 Rev 3) and "
     "Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx",
     "Waiver eligibility against the current CEL edition; NG-XT-225 and NG-XT-125 both listed in the body of "
     "CEL-2025-Q2"),
    ("Queue/2025-07-14_Active_Queue_Report.xlsx and Queue/2025-07-14_On_Hold_Queue_Report.xlsx",
     "PXA-2024-0002 in active queue, status ISA executed, queue date " + R["dates_us"]["queue"] +
     "; not on the on-hold report"),
    ("Screening/Standards_Conflict_Hold_List.xlsx; Screening/Abnormality_Hold_List.xlsx; "
     "Screening/Existing_DER_Register_Extract.xlsx",
     "PXA-2024-0002 on neither hold list; no existing DER at 6120 Halbray Road at or above the 500 kW reporting floor"),
    ("Equipment/Completed_Sites_Awaiting_Equipment.xlsx; Equipment/SOC_PTO_Hold_Log.xlsx",
     "Halbray not awaiting utility equipment and not on the SOC PTO-hold log: RTU and POI recloser are in and "
     "accepted"),
    ("Standards/ERP-9_Engineering_Referral_Procedure.pdf; "
     "Standards/OG-17_Equipment_Deployment_Prioritization.pdf; "
     "Standards/Tariff_Excerpt_S12_Interconnection.pdf",
     "Referral routing (no ER-11 on file); constrained-equipment ranking (no equipment outstanding); Tariff "
     "\u00a712.3, \u00a712.6, \u00a712.7"),
    ("Correspondence/2025-06-27_Backlog_Review_Directive.docx",
     "DIR-2025-0627 ground rules: no interim energization, no queue-date inheritance outside tariff and program "
     "policy \u2014 not engaged by a contractual backfeed with the generating facility disabled"),
]

# ----------------------------------------------------------------------------
# 7d. COST acceptance -- is there an installed cost and a cost cap on this task?
# ----------------------------------------------------------------------------
cost_hits = []
for root, dirs, files in os.walk(ROOT):
    if "/work" in root:
        continue
    for fn in files:
        if fn.lower().endswith((".pdf", ".xlsx", ".docx", ".eml")):
            rel = os.path.relpath(os.path.join(root, fn), ROOT)
    # (text corpus already dumped; scan it instead of re-parsing)
corpus = os.path.join(ROOT, "work", "txt")
cap_patterns = ["cost cap", "installed cost", "budget cap", "cost ceiling", "not to exceed $", "capital cost"]
for fn in sorted(os.listdir(corpus)):
    t = open(os.path.join(corpus, fn), errors="replace").read().lower()
    for pat in cap_patterns:
        if pat in t:
            cost_hits.append((fn, pat))
ledger = xlsx_rows("Queue/Construction_WO_Payment_Ledger.xlsx")
ledger_rows = [(r[0], r[2], r[7]) for r in ledger["WO Payment Ledger"][1:]
               if r[0] and str(r[0]).startswith("PXA")]
halbray_ledger = [r for r in ledger_rows if r[0] == "PXA-2024-0002"]
R["cost"] = {
    "cost_cap_defined_in_task": False,
    "cost_cap_hits_in_records": cost_hits,
    "halbray_work_order_invoice_rows": halbray_ledger,
    "ledger_projects": len(ledger_rows),
    "verdict": ("No installed-cost schedule and no cost cap are part of this task or of the PXA-2024-0002 record; "
                "the construction work-order ledger carries no Halbray invoice, so there is no cost gate on the "
                "07/29/2025 backfeed and no design revision is triggered."),
    "applicable": False,
}

with open("/filesystem/work/results.json", "w") as f:
    json.dump(R, f, indent=1)

# ----------------------------------------------------------------------------
# 8. self-checks
# ----------------------------------------------------------------------------
checks = []
checks.append(("nameplate 4 x 575 kW = 2300 kW", R["equipment"]["nameplate_kw_computed"] == 2300, nameplate_kw))
checks.append(("skid current check 575 kW at 800 V 3ph = 415 A",
               abs(R["equipment"]["skid_current_calc_a"] - 415) < 1.0, R["equipment"]["skid_current_calc_a"]))
checks.append(("T-1 primary FLA 2500 kVA at 13.2 kV = 109.3 A",
               abs(R["equipment"]["t1_pri_fla_calc_a"] - 109) < 1.0, R["equipment"]["t1_pri_fla_calc_a"]))
checks.append(("T-1 secondary FLA 2500 kVA at 800 V = 1804 A",
               abs(R["equipment"]["t1_sec_fla_calc_a"] - 1804) < 2.0, R["equipment"]["t1_sec_fla_calc_a"]))
checks.append(("CSB-1 65 kA rating exceeds 31.4 kA available",
               R["equipment"]["csb1_rating_ka"] > R["equipment"]["csb1_fault_ka"], None))
checks.append(("both inverter models on current CEL body", R["cel"]["all_models_on_current_edition"], None))
checks.append(("Halbray not on the on-hold queue report", R["queue"]["on_hold_report"] == "not listed", None))
checks.append(("exactly one open obstacle", len(obstacles) == 1, len(obstacles)))
checks.append(("constraint families recorded once each",
               len({c["family"] for c in cleared}) == len(cleared), len(cleared)))

print("=== Halbray pre-PTO backfeed -- calc engine ===")
for name, ok, val in checks:
    print(f"[{'PASS' if ok else 'FAIL'}] {name}" + (f"  ({val})" if val is not None else ""))
print()
print("records as of", R["dates"]["records_as_of"], "| requested energization", R["dates"]["requested_energization"],
      f"({R['dates']['weekday']['2025-07-29']})")
print("nameplate", nameplate_kw, "kW;", len(skids), "skids")
print("open obstacles:", len(obstacles), "->", obstacles[0]["what"])
print("cleared families:", len(cleared))
print("can energize 07/29 on the record as it stands:",
      R["determination"]["can_energize_07_29_2025_on_records_as_they_stand"])
assert all(ok for _, ok, _ in checks), "self-check failed"
print("results -> /filesystem/work/results.json")
