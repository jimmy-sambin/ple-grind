#!/usr/bin/env python3
"""
Corwyn Office Complex PV (PXA-2023-0629) - Permission to Operate record & constraint register.

Single source of truth for the PTO determination memo. Every fact below is taken from a
document on the interconnection record as it stands at 07/14/2025 and is cited to the
document and clause / field it comes from. Nothing is typed into the memo by hand:
Corwyn_PTO_memo.py reads results/corwyn_pto_results.json written by this script.

Units table
-----------
kW      kilowatt (ac unless stated)         1 kW  = 1 kW
s       second                              -
h       hour                                 1 h   = 60 min
pu      per unit on a stated base            -
kV      kilovolt                             -
A       ampere                               -
$       US dollar                            -
m       metre                                -

Clause register (governing document -> clauses applied)
--------------------------------------------------------
Tariff  §12.2 (program scope/class), §12.3 (queue position), §12.4 (deemed withdrawal),
        §12.5 (construction-payment default), §12.6 (ISA / service commences only on ISA + PTO),
        §12.7 (queue-order processing)
DIS-01  §3/Table 3-1 (class), §3.1 (aggregate nameplate), §3.4 (aggregation), §3.6
        (controlled capacity), §5/Table 5-1 Cat 2 (protective equipment), §6 (monitoring),
        §7 (post-execution capacity/POI change)
DPS-07  §4.2 (POI recloser), §4.3 (DER-side protection review), §4.5 (anti-islanding),
        §5.1/§5.5 (coordination/settings governance), §6.2/§6.3 (site acceptance, cutover)
TCS-02  §3.1/§3.2 (utility-owned RTU), §3.4 (station service ride-through), §3.6
        (end-to-end commissioning), §5 (telemetry condition), §6 (points/refresh)
ENG-PRC-014 §3/§4.1 (waiver eligibility vs current CEL), §4.2 (witness test), §4.3 (record)
CEL-2025-Q2 Inverters tab row 18 (VX-140C), Front Matter (UL 1741-SB basis)
ERP-9   §3 (Form ER-11 routing), §4 (timelines)
SRP-3   §3/§4/§6 (supplemental review screens and memo)
OG-17   §1 (scope: excludes equipment already installed)
POL-QM-05 §2, §2.4, §3 (withdrawal paths, queue date)
ISA-Corwyn-Office-Complex Art 2, 5, 6.2, 6.3, 7, 8.2, 10, 13

Run:  python3 Corwyn_PTO_register.py   ->  results/corwyn_pto_results.json
"""

import json
import os
from datetime import date

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "results", "corwyn_pto_results.json")

RECORD_DATE = "2025-07-14"
RECORD_DATE_DISPLAY = "07/14/2025"
PTO_DATE_DISPLAY = "08/04/2025"
PTO_DATE = "2025-08-04"

PROJECT = {
    "application": "PXA-2023-0629",
    "customer": "Corwyn Realty Partners",
    "site": "Corwyn Office Complex PV",
    "address": "2400 Corwyn Parkway, Wrenford, Alleron 04WR",
    "feeder": "ALN-072",
    "capacity_kw": 700,
    "inverters": "5 x Vexlar VX-140C, 140 kW ac each",
    "isa": "ISA-Corwyn-Office-Complex",
    "isa_executed": "2024-09-12",
    "queue_date": "2023-07-11",
    "construction_complete": "2025-06-27",
    "requested_pto": PTO_DATE,
    "ahj_permit": "WEP-25-0317",
    "ahj_final": "2025-07-02",
    "meter": "RM-0629",
}

# ---------------------------------------------------------------------------
# Constraint families. ONE row per family; each row carries the governing
# document, at most 3 clauses, the requirement, the value/state of record,
# the units and the record item(s) relied on.
# ---------------------------------------------------------------------------
FAMILIES = [
    ("F01", "Program scope and DER class",
     "APUC Tariff Vol. III §12.2; DIS-01 Rev 4 §3 / Table 3-1",
     "§12.2(a); §3; Table 3-1",
     "Facility at/above 500 kW in DER Program scope, classified 500 kW-1 MW; Category 2 review path and protective-equipment column",
     "700 kW ac → commercial small-scale, Category 2",
     "kW", "ISA Art 2.4; 2025-07-14 Active Queue Report; Equipment Schedule E-101 Rev C"),
    ("F02", "Aggregate nameplate at the point of common coupling",
     "DIS-01 Rev 4 §3.1, §3.4",
     "§3.1; §3.4",
     "Aggregate = sum of manufacturer-rated ac output of all generating equipment at the PCC; co-located/legacy DER counts",
     "700 (5 x 140); no legacy or co-located DER at the premises",
     "kW", "Witness Test Record WT-0629-01 p.1; ISA Exhibit B.1; Existing-DER Register Extract 07/14/2025 (no Wrenford premise)"),
    ("F03", "Controlled-capacity recognition below nameplate",
     "DIS-01 Rev 4 §3.6",
     "§3.6",
     "A limit below nameplate is recognised only with a UL 1741/UL 3141 PCS certification plus an approved Control Narrative",
     "None sought or on file: nameplate governs",
     "kW", "ISA Art 2.4; no PCS certification or Control Narrative in the application file"),
    ("F04", "Executed Interconnection Service Agreement",
     "APUC Tariff §12.6; ISA-Corwyn-Office-Complex",
     "§12.6; ISA Art 3.1",
     "Interconnection service commences only on an executed ISA and the Company's written PTO",
     "Executed 2024-09-12 (Company) / 2024-09-10 (customer)",
     "date", "ISA execution page, Art 14; ISA Executed Summary (Rev Final 09/12/2024)"),
    ("F05", "Post-execution capacity and POI change control",
     "DIS-01 Rev 4 §7; APUC Tariff §12.6; ISA Art 2.6, 12.2",
     "§7; §12.6; ISA Art 2.6",
     "Capacity and POI are principal parameters; any post-execution change requires withdrawal and reapplication",
     "Unchanged: 700 kW ac at the ALN-072 POI",
     "kW / kV", "Equipment Schedule E-101 Rev C (06/24/2025); Statement/Combiner Schedule E-301 Rev C; ISA Art 2"),
    ("F06", "PTO precondition - Company facilities commissioned and accepted",
     "ISA Art 6.2; DPS-07 Rev 2 §6.2, §6.3; TCS-02 §3.6",
     "ISA 6.2 (limb 1); DPS-07 §6.2; TCS-02 §3.6",
     "Company POI recloser and RTU installed, tested and accepted in writing before parallel operation",
     "POI recloser SAT items 1-7 accepted 2025-07-08; RTU end-to-end point-to-point test accepted 2025-07-08",
     "date / items", "Commissioning Checklist CX-CW-01 Rev 2 items 2 and 6"),
    ("F07", "PTO precondition - live telemetry at the System Operations Center",
     "TCS-02 Rev 1 §5; DIS-01 Rev 4 §6; ISA Art 6.2, 7.2",
     "§5(a)-(c); DIS-01 §6; ISA 6.2 (limb 2)",
     "Utility-owned RTU installed, commissioned, on an approved transport and presenting valid points at the SCADA operator display at the moment PTO issues",
     "Telemetry live; RTU points valid at SCADA 2025-07-08; site not on the SOC PTO-Hold Log; SOC confirmation to be repeated at issuance",
     "date", "CX-CW-01 items 3 and 13; SOC PTO-Hold Log DER-EQP-SOC-PTOH (07/14/2025); DER-EQP-COMPL Rev 3"),
    ("F08", "Telemetry data points and refresh",
     "TCS-02 Rev 1 §6.1, §6.2",
     "§6.1; §6.2",
     "Analog/status points per site and per inverter block; analog refresh <= 4 s, integrity poll <= 60 s",
     "Per-inverter ac power and status via COM-RTU multi-drop bus; SCADA points verified valid 2025-07-08",
     "s / items", "Monitoring and Communications Schedule E-401 Rev C (Links 'COM-RTU', Points tab)"),
    ("F09", "RTU station service and outage ride-through (customer-provided)",
     "TCS-02 Rev 1 §3.1, §3.4; ISA Art 5.2, 7.2",
     "§3.4; ISA 5.2",
     "Customer provides enclosure, station AC service and communications entrance; UPS sized for >= 4 h outage ride-through",
     "1.5 kVA online UPS on PP-1 circuit 1 gives 5.5 h at RTU load (requirement 4 h)",
     "h", "Equipment Schedule E-101 Rev C, PP-1; AHJ underground inspection 06/03/2025 (WEP-25-0317)"),
    ("F10", "Witness-test determination against the current CEL",
     "ENG-PRC-014 Rev 3 §3, §4.1; CEL-2025-Q2",
     "§3 (corollaries 2, 5); §4.1; CEL Inverters tab row 18",
     "Waiver only if every inverter AND every protective device is on the CURRENT CEL edition; otherwise an on-site witness test before PTO",
     "Witness test required: VX-140C listed (row 18) but SWBD-PV 1,200 A main and five 225 A breakers are not on CEL-2025-Q2",
     "items", "CX-CW-01 items 8, 9 and 10; CEL-2025-Q2 Inverters tab row 18"),
    ("F11", "Witness test executed and dispositioned",
     "ENG-PRC-014 Rev 3 §4.2, §4.3",
     "§4.2; §4.3",
     "On-site witness test per IEEE 1547.1 with trip tests, anti-islanding and ride-through; signed test record is a prerequisite to PTO",
     "Held 2025-07-08 under switching order DO-2025-0677; all points pass; signed M. Halbrook, P.E.",
     "date", "Witness Test Record WT-0629-01 Rev 0 (07/08/2025), Sheets 1-6 and Disposition"),
    ("F12", "Certified equipment and certificate of conformance",
     "DIS-01 Rev 4 §5/Table 5-1; CEL-2025-Q2; ENG-PRC-014 §4.3",
     "Table 5-1 Cat 2; ENG-PRC-014 §4.3",
     "Inverters listed on the current CEL with a certificate of conformance supporting the listing",
     "VX-140C, UL 1741-SB effective 2024-09-16; CoC VX-CC-25-0522 (UL 1741-SB; IEEE 1547-2018 Cat III / Cat B normal)",
     "items / dates", "CEL-2025-Q2 row 18; Vexlar Certificate of Conformance VX-CC-25-0522 (05/22/2025)"),
    ("F13", "Interconnection protective functions and settings",
     "DIS-01 Rev 4 Table 5-1 Cat 2; ISA Exhibit B.1; DPS-07 §4.3",
     "Table 5-1 Cat 2; ISA B.1; DPS-07 §4.3",
     "IEEE 1547-2018 clause 4 functions by certified inverter at Category III default settings, pf 1.00, unless the Company directs otherwise",
     "Cat III defaults and pf 1.00 verified value by value on INV-C1 to INV-C5",
     "pu / Hz / s", "WT-0629-01 Sheets 1-5 items 1 and 10; CoC VX-CC-25-0522 setting table"),
    ("F14", "POI recloser provided (utility-owned)",
     "DPS-07 Rev 2 §4.2; DIS-01 Rev 4 Table 5-1; ISA Art 5.1",
     "DPS-07 §4.2; Table 5-1; ISA 5.1",
     "Export-capable in-scope site equipped with a utility-owned POI recloser; DER-side protection does not substitute",
     "Installed on the Company pole at the north-lot POI; settings and coordination study issued 2025-06-18",
     "date", "ISA Art 1.4, 5.1, Exhibit A; CX-CW-01 items 4 and 6"),
    ("F15", "Protection settings governance and coordination",
     "DPS-07 Rev 2 §5.1, §5.5",
     "§5.1(c); §5.5",
     "Coordination time-current characteristics documented in the site protection coordination study before energisation; settings issued in writing by Distribution Protection Engineering",
     "Settings and coordination study issued in writing 2025-06-18 (N. Achterberg, P.E.)",
     "date", "CX-CW-01 item 4 (matter under separate review by Distribution Protection Engineering)"),
    ("F16", "Anti-islanding and cease-to-energise time",
     "DPS-07 Rev 2 §4.5; ISA Art 8.2; IEEE 1547.1",
     "DPS-07 §4.5; ISA 8.2",
     "Facility ceases to energise on loss of the utility source within 2.0 s; anti-islanding verified at the facility",
     "Measured 0.39-0.46 s against the 2.0 s limit; enter service 301-304 s against the 300 s minimum",
     "s", "WT-0629-01 Sheet 6 (Facility) items 1 and 2"),
    ("F17", "Revenue metering at the POI",
     "DIS-01 Rev 4 Table 5-1 (metering); ISA Art 7.1; TCS-02 §6.1",
     "Table 5-1; ISA 7.1",
     "Bidirectional revenue-quality metering at the POI, owned, installed, tested and sealed by the Company",
     "RM-0629, 13.2 kV primary metering, set and tested; delivered and received registers verified 2025-07-08",
     "date", "CX-CW-01 item 7; Equipment Schedule E-101 Rev C (RM-0629)"),
    ("F18", "DER-side disconnect - lockable visible break",
     "DIS-01 Rev 4 Table 5-1; DPS-07 Rev 2 §4.2(5); ISA Art 8.5",
     "Table 5-1; DPS-07 §4.2(5)",
     "Customer-owned lockable visible-break disconnect; operable and padlockable for Company clearances",
     "AD-C1 to AD-C5 opened, visible break confirmed and padlocked 2025-07-08",
     "items", "WT-0629-01 Sheets 1-5 item 11; Equipment Schedule E-101 Rev C (AD-C1 to AD-C5)"),
    ("F19", "Authority having jurisdiction - final approval",
     "ISA Art 6.2; City of Wrenford permit WEP-25-0317",
     "ISA 6.2 (limb 4); WEP-25-0317",
     "Final approval of the customer's facilities by the AHJ before PTO; no energisation before final approval",
     "Certificate of Final Approval 2025-07-02, final inspection approved with no corrections",
     "date", "Wrenford Certificate of Final Approval WEP-25-0317 (07/02/2025); Wrenford Electrical Permit WEP-25-0317 (05/27/2025)"),
    ("F20", "Construction completion and energisation-readiness",
     "ISA Art 6; DER-EQP-COMPL (Completed Sites Awaiting Utility Equipment)",
     "ISA 6.2; DER-EQP-COMPL scope note",
     "Customer-side construction certified complete before the Company's energisation steps",
     "Construction complete 2025-06-27; site not on the completed-sites-awaiting-equipment roster",
     "date", "2025-07-10 Corwyn PTO Request; DER-EQP-COMPL Rev 3 (07/14/2025)"),
    ("F21", "Construction-payment default",
     "APUC Tariff §12.5; ISA Art 10",
     "§12.5; ISA 10.1-10.2",
     "Where a construction work order or interconnection invoice is payable and unpaid, the project is held on a 30 business-day payment deadline (not withdrawn)",
     "No invoice and no open balance for PXA-2023-0629 (open balance 0 / not carried)",
     "USD", "Construction WO Payment Ledger (07/14/2025), Finance - Work-Order & Payments"),
    ("F22", "Queue position, notices and deemed withdrawal",
     "APUC Tariff §12.3, §12.4; POL-QM-05 Rev 3 §2, §3",
     "§12.3; §12.4; POL-QM-05 §3.4",
     "Queue position set on completeness; deemed withdrawal only after a Notice of Impending Withdrawal with 30 business days to cure",
     "Queue date 2023-07-11; no NOIW served; application active, status 'commissioning'",
     "date", "2025-07-14 Active Queue Report; Withdrawal Notice Log ICQ-WNL-STANDING Rev 2025.28"),
    ("F23", "On-hold population (hold reasons of record)",
     "DER Program on-hold export; Abnormality Hold List; Standards Conflict Hold List SCR-HL-004",
     "Hold registers as of 07/14/2025",
     "An application on hold or flagged cannot be reported ready for PTO until the hold is cleared",
     "Not on the 140-row on-hold export; not on the Abnormality Hold List; not on SCR-HL-004 Rev 12",
     "items", "2025-07-14 On-Hold Queue Report; Abnormality_Hold_List (07/14/2025); SCR-HL-004 Rev 12"),
    ("F24", "Standards-conflict routing",
     "ERP-9 Rev 2 §3, §4; Bulletin EB-2025-03",
     "§3; §4; EB-2025-03",
     "Standards conflicts or silences are routed on Form ER-11 to a per-site determination; screening holds pending reconciliation are not permitted",
     "No open referral at this site; DIS-01 Table 5-1 (Cat 2, recloser not required) and DPS-07 §4.2 (recloser required) are both satisfied as built",
     "items", "ERP-9 Rev 2 precedent register (ER-11-2025-004/009/014); ISA Art 5.1"),
    ("F25", "Supplemental review and study path for Category 2",
     "SRP-3 Rev 3 §3, §6; DIS-01 Rev 4 Table 3-1; DPS-07 §5.3",
     "SRP-3 §6; DIS-01 Table 3-1",
     "500 kW-1 MW sites take initial screening plus supplemental review; no system impact study is on the Category 2 path",
     "No open supplemental-review or study item; no SIS record for PXA-2023-0629",
     "items", "SIS Backlog Status DPG-SIS-BL-2025-07 (no row for PXA-2023-0629)"),
    ("F26", "Equipment deployment prioritisation",
     "OG-17 Rev 1 §1, §5",
     "§1; §5",
     "Sequencing of constrained utility RTUs/reclosers across completed sites awaiting energisation; excludes equipment already installed",
     "Not engaged: the site's RTU and POI recloser are installed and accepted",
     "items", "OG-17 §1 (devices out of scope); CX-CW-01 items 2 and 6"),
    ("F28", "Records and commissioning file",
     "ENG-PRC-014 §4.3; DIS-01 Rev 4 §8",
     "§4.3; DIS-01 §8",
     "Single commissioning record per facility (checklist with CEL edition and row reference, signed test or waiver disposition, CoC) is a prerequisite to PTO issuance",
     "Complete: CX-CW-01 Rev 2, WT-0629-01 Rev 0, VX-CC-25-0522",
     "items", "Commissioning file PXA-2023-0629 retained by Commissioning, DER Program Office"),
    ("F27", "Interconnection transformer grounding",
     "DPS-07 Rev 2 §4.4; DIS-01 Rev 4 §5",
     "§4.4; ISA Exhibition B.2",
     "Interconnection transformer grounding configuration determined per site to be compatible with the grounding of the connected circuit",
     "T-1 13.2 kV grounded wye / 480Y-277 V; neutral bonded at SWBD-PV; 3/0 AWG to the 2 AWG ground ring; 4.2 ohm measured 06/2025",
     "ohm", "Equipment Schedule E-101 Rev C (T-1, GND); Wrenford inspection 06/09/2025 (equipment pads and ground ring approved)"),
]


# ---------------------------------------------------------------------------
# Reported quantities. Every number the memorandum reports is generated here
# and re-checked against the governing document by verify_acceptance.py.
# ---------------------------------------------------------------------------
QUANTITIES = [
    ("Program-scope threshold (>= 500 kW)", "500", "kW", "Tariff §12.2; DIS-01 Rev 4 §3"),
    ("Facility nameplate at the POI", PTO_CAP := "700", "kW ac", "ISA Art 2.4; DIS-01 §3.1"),
    ("Inverter rated output, each", "140", "kW ac", "CEL-2025-Q2 Inverters row 18; CoC VX-CC-25-0522"),
    ("Inverters installed (= quantity in aggregate)", "5", "units", "WT-0629-01 p.1; ISA Exhibit B.1"),
    ("SWBD-PV main breaker rating", "1,200", "A", "Equipment Schedule E-101 Rev C"),
    ("SWBD-PV inverter breaker rating", "225", "A", "Equipment Schedule E-101 Rev C"),
    ("Anti-islanding clearing time, measured", "0.39-0.46", "s", "WT-0629-01 Sheet 6 item 1"),
    ("Cease-to-energise limit", "2.0", "s", "ISA Art 8.2; DPS-07 §4.5"),
    ("Enter-service delay, measured", "301-304", "s", "WT-0629-01 Sheet 6 item 2"),
    ("Enter-service minimum", "300", "s", "CoC VX-CC-25-0522 (IEEE 1547-2018 Cat III)"),
    ("RTU station-service ride-through, stated", "5.5", "h", "Equipment Schedule E-101 Rev C (PP-1)"),
    ("RTU ride-through required", "4", "h", "TCS-02 §3.4"),
    ("Sites on the SOC PTO-hold log", "7", "sites", "DER-EQP-SOC-PTOH as of 07/14/2025 (Corwyn not among them)"),
    ("Applications on the on-hold export", "140", "applications", "2025-07-14 On-Hold Queue Report (Corwyn not among them)"),
    ("Revenue metering voltage at the POI", "13.2", "kV", "ISA Art 1.4, Exhibit A (RM-0629)"),
]

CLEARED = [
    ("Certified Equipment List edition change",
     "CEL-2025-Q2 is the current edition; the next edition (CEL-2025-Q3) is planned for 07/31/2025.",
     "ENG-PRC-014 §3; CEL-2025-Q2 Front Matter",
     "No effect on this site. The waiver question does not arise - an on-site witness test was required and "
     "has been passed - and the VX-140C certification of record (UL 1741-SB, 09/16/2024) stands on its own. "
     "The Office located the model in the body of the current edition (row 18) and did not rely on any "
     "superseded edition."),
    ("POI recloser: DIS-01 Table 5-1 against DPS-07 §4.2",
     "DIS-01 Table 5-1 shows no POI recloser required for Category 2 export sites; DPS-07 §4.2 requires one "
     "for every export-capable in-scope site.",
     "DIS-01 §5 Table 5-1; DPS-07 §4.2; ERP-9 §3",
     "No open standards-conflict hold attaches to this site (it is not on SCR-HL-004 Rev 12), and the site "
     "complies with both documents as built: the utility-owned POI recloser is installed under ISA Article "
     "5.1 and was accepted 07/08/2025. No per-site determination is outstanding in order to close out "
     "issuance."),
    ("Construction work-order payment",
     "No invoice and no open balance for PXA-2023-0629 in the construction work-order ledger as of 07/14/2025.",
     "Tariff §12.5; ISA Art 10",
     "The §12.5 default procedure is not engaged, so there is no payment-deadline hold on the application."),
    ("Queue notices, holds and status",
     "Queue date 07/11/2023; active status 'commissioning'; no notice of impending withdrawal; not among the "
     "140 on-hold rows; not on the abnormality hold list or the standards-conflict hold list.",
     "Tariff §12.3, §12.4; POL-QM-05 §2-§3",
     "No closure, hold or deemed-withdrawal mechanism is in train against the application. (The site's queue "
     "position itself is administered by Interconnection Studies and is not decided here - §3.)"),
    ("Aggregation and existing DER",
     "No pre-existing or co-located generation is registered at 2400 Corwyn Parkway, Wrenford.",
     "DIS-01 §3.4; TCS-02 §2(c)",
     "The aggregate is the facility's own 700 kW ac; no aggregate reclassification and no separate TCS-02 "
     "retrofit obligation is triggered."),
    ("Controlled capacity below nameplate",
     "No Power Control System certification and no Control Narrative are on file at this site.",
     "DIS-01 §3.6; CEL-2025-Q2 Front Matter",
     "Nameplate (700 kW ac) governs classification and study; the site is correctly placed in Category 2 and "
     "no controlled limit is relied on for this determination."),
    ("Supplemental review and study path",
     "Category 2 sites take initial screening plus supplemental review; no system impact study record exists "
     "for PXA-2023-0629.",
     "DIS-01 Table 3-1; SRP-3 §2, §6",
     "No open screening or study item is recorded against the application. The system impact study area of "
     "the record is not relied on here (§3)."),
    ("Station service and telemetry ride-through",
     "The RTU enclosure is served from PP-1 circuit 1 through a 1.5 kVA online UPS; the schedule states 5.5 "
     "hours at the RTU load against the 4-hour requirement.",
     "TCS-02 §3.1, §3.4; ISA Art 5.2, 7.2",
     "The customer-provided ride-through is adequate even after the data sheet's 20 percent end-of-battery-"
     "life derate, so the telemetry condition is not at risk from station service."),
    ("Constrained equipment allocation",
     "The site's RTU and POI recloser are installed and accepted; the site does not appear on the "
     "completed-sites awaiting-equipment roster.",
     "OG-17 §1, §5",
     "OG-17 sequencing applies to devices not yet installed and does not reach equipment already installed at "
     "the site, so no allocation decision stands between this site and PTO."),
]

# Requirement-by-requirement check of ISA Art 6.2 and the procedure prerequisites
CHECKS = [
    dict(ref="ISA 6.2 (1)", requirement="Company's facilities commissioned and accepted",
         evidence="POI recloser SAT items 1-7 accepted in writing 07/08/2025; RTU end-to-end test accepted 07/08/2025",
         src="CX-CW-01 Rev 2 items 2 and 6", state="MET"),
    dict(ref="ISA 6.2 (2)", requirement="Telemetry live at the System Operations Center",
         evidence="RTU points valid at SCADA 07/08/2025; not on SOC PTO-Hold Log; confirmation repeated at issuance",
         src="CX-CW-01 item 3 and 13; SOC PTO-Hold Log 07/14/2025; TCS-02 §5", state="MET (re-confirm at issuance)"),
    dict(ref="ISA 6.2 (3)", requirement="Witness test complete",
         evidence="WT-0629-01 Rev 0, held 07/08/2025, all points pass, witness engineer signed",
         src="WT-0629-01; ENG-PRC-014 §4.2-4.3", state="MET"),
    dict(ref="ISA 6.2 (4)", requirement="AHJ final approval of the customer's facilities",
         evidence="Certificate of Final Approval WEP-25-0317 dated 07/02/2025, no corrections",
         src="Wrenford Dept. of Inspections", state="MET"),
    dict(ref="ENG-PRC-014 4.3", requirement="Signed witness-test or waiver disposition in the commissioning record",
         evidence="Signed witness-test disposition (witness test correctly required: SWBD-PV breakers not on CEL)",
         src="WT-0629-01 Disposition; CX-CW-01 item 10", state="MET"),
    dict(ref="TCS-02 5", requirement="No PTO without live telemetry (no interim provision)",
         evidence="Site is not among the seven PTO-holds; SOC confirms live at the moment of issuance",
         src="DER-EQP-SOC-PTOH; TCS-02 §5", state="MET (re-confirm at issuance)"),
    dict(ref="Tariff 12.5", requirement="No construction-payment default outstanding",
         evidence="No invoice / zero open balance for PXA-2023-0629",
         src="Construction WO Payment Ledger 07/14/2025", state="MET"),
    dict(ref="Tariff 12.4 / POL-QM-05", requirement="No notice of impending withdrawal or deemed withdrawal",
         evidence="No NOIW of record for PXA-2023-0629; application active",
         src="ICQ-WNL-STANDING Rev 2025.28; Active Queue 07/14/2025", state="MET"),
    dict(ref="DIS-01 7 / Tariff 12.6", requirement="No post-execution capacity or POI change",
         evidence="700 kW ac and ALN-072 POI as executed; equipment schedule consistent",
         src="ISA Art 2; E-101 Rev C", state="MET"),
]

EXCLUDED = [
    ("Installation, configuration and commissioning tests of the Company's RTU and POI recloser at the site",
     "SCADA/EMS Engineering (M. Deele) and Distribution Protection Engineering",
     "Under separate review; the record shows acceptance 07/08/2025 (CX-CW-01 items 2, 3, 6). Not re-opened here."),
    ("POI recloser settings and the protection coordination study behind them",
     "Distribution Protection Engineering (N. Achterberg, P.E.)",
     "Issued and held outside these records; settings issued in writing 06/18/2025 (DPS-07 §5.5)."),
    ("The site's queue position",
     "Meera Vellanki, Manager, Interconnection Studies (weekly queue reports)",
     "Queue administration is not determined here; the queue record used is the 07/14/2025 export and the notice log."),
    ("The system impact study and its conditions",
     "Ivo Grantham, Manager, DER Planning Group",
     "Held outside these records; no SIS is on the Category 2 path (DIS-01 Table 3-1; SRP-3 §2)."),
]

# Actions before/at PTO. owner / due / feasibility
ACTIONS = [
    dict(no="1", action="Re-confirm live telemetry (RTU installed, commissioned, valid points at the SCADA operator display) at the moment PTO issues",
         owner="Lena Kovalchuk, SOC Shift Supervisor (or SOC supervisor on shift)",
         basis="TCS-02 §5; ISA Art 6.2 limb 2",
         due="At issuance on 08/04/2025", feasible="Yes - a shift-turnover confirmation"),
    dict(no="2", action="Issue the written Permission to Operate for 08/04/2025 and record it against the interconnection file; notify the customer in writing",
         owner="DER Program Office (DER Program Office - Contracts / reviewing engineer, P.E.)",
         basis="Tariff §12.6; ISA Art 6.2, Art 13",
         due="On or before 08/04/2025", feasible="Yes - no dependent action outstanding"),
    dict(no="3", action="Observe the first parallel operation with the POI recloser under SCADA supervision",
         owner="System Operations Center",
         basis="ISA Art 6.3; DPS-07 §6.3",
         due="On first parallel operation after PTO", feasible="Yes - post-issuance step"),
    dict(no="4", action="Nothing outstanding on the customer's side: no deficiency notice, no notice of impending withdrawal, no invoice payable, no customer-side permit condition",
         owner="Corwyn Realty Partners - no action required",
         basis="Tariff §12.3-§12.5; WEP-25-0317 Certificate of Final Approval",
         due="n/a", feasible="n/a"),
]

COUNTERFACTUALS = [
    ("Loss of telemetry at the moment of issuance, or a valid point falling to bad quality",
     "TCS-02 §5(c); SOC standing note (DER-EQP-SOC-PTOH)", "SOC declines to confirm; PTO withheld until telemetry is live"),
    ("A Notice of Impending Withdrawal/Cancellation served before 08/04/2025",
     "Tariff §12.4; POL-QM-05 §3", "PTO withheld pending the 30 business-day cure window"),
    ("A construction work-order invoice becoming payable and unpaid",
     "Tariff §12.5; ISA Art 10.2", "Project on hold (not withdrawn) for 30 business days"),
    ("A capacity or POI change at the site",
     "DIS-01 §7; Tariff §12.6", "Withdrawal and reapplication; new queue date; no PTO at 700 kW"),
    ("A new standards conflict referred at this site",
     "ERP-9 §3-§4; EB-2025-03", "Referral on Form ER-11 to Distribution Protection Engineering; determination due per class"),
]

RECORD = [
    ("PXA-2023-0629 Corwyn PTO Request", "Corwyn Realty Partners to Commissioning, DER Program Office", "07/10/2025"),
    ("ISA-Corwyn-Office-Complex (Executed Agreement, Rev Final)", "DER Program Office - Contracts", "09/12/2024"),
    ("ISA-Corwyn-Office-Complex Executed Summary", "DER Program Office - Contracts", "09/12/2024"),
    ("DER Commissioning Checklist CX-CW-01 Rev 2", "Commissioning, DER Program Office", "07/14/2025"),
    ("DER Witness Test Record WT-0629-01 Rev 0", "Commissioning, DER Program Office (M. Halbrook, P.E.)", "07/08/2025"),
    ("Vexlar Certificate of Conformance VX-CC-25-0522", "Vexlar Energy Quality Assurance", "05/22/2025"),
    ("Electrical Permit WEP-25-0317 and Certificate of Final Approval", "City of Wrenford, Dept. of Inspections", "05/27/2025 / 07/02/2025"),
    ("Equipment Schedule E-101 Rev C", "Brantley Electric Company (K. Osei)", "06/24/2025"),
    ("Canopy String and Combiner Schedule E-301 Rev C", "Brantley Electric Company", "06/24/2025"),
    ("Monitoring and Communications Schedule E-401 Rev C", "Brantley Electric Company", "06/24/2025"),
    ("2025-07-14 Active Queue Report / On-Hold Queue Report", "DER Program Office (ICQ export)", "07/14/2025"),
    ("SOC PTO-Hold Log DER-EQP-SOC-PTOH", "System Operations Center (L. Kovalchuk)", "07/14/2025"),
    ("Completed Sites Awaiting Utility Equipment DER-EQP-COMPL Rev 3", "DER Program Office", "07/14/2025"),
    ("Withdrawal Notice Log ICQ-WNL-STANDING Rev 2025.28", "Interconnection Studies (M. Vellanki)", "07/14/2025"),
    ("Construction Work-Order Payment Ledger", "Finance - Work-Order & Payments (S. Petrakis)", "07/14/2025"),
    ("Abnormality Hold List; Standards Conflict Hold List SCR-HL-004 Rev 12", "Interconnection Studies", "07/14/2025"),
    ("SIS Backlog Status DPG-SIS-BL-2025-07", "DER Planning Group (I. Grantham)", "07/14/2025"),
    ("CEL-2025-Q2 Certified Equipment List", "Standards Engineering (E. Solberg)", "04/30/2025"),
    ("APUC Tariff Vol. III §12; DIS-01 Rev 4; DPS-07 Rev 2; TCS-02 Rev 1", "Standards Engineering / Regulatory Affairs", "current"),
    ("ENG-PRC-014 Rev 3; ERP-9 Rev 2 (EB-2025-03); SRP-3 Rev 3; OG-17 Rev 1; POL-QM-05 Rev 3", "Standards Engineering / DER Program Office", "current"),
]

DELIVERABLE = {
    "determination": "PERMISSION TO OPERATE MAY ISSUE ON 08/04/2025",
    "short_answer": (
        "Nothing on the interconnection record, as it stands at 07/14/2025, stands in the way of "
        "Permission to Operate for Corwyn Office Complex PV (PXA-2023-0629) on 08/04/2025. All four "
        "conditions of ISA Article 6.2 are satisfied and evidenced in the commissioning file, the "
        "witness-test and certified-equipment prerequisites of ENG-PRC-014 are met on the current CEL "
        "edition, no hold, notice, payment default or standards referral attaches to the application, "
        "and no action is outstanding on Corwyn Realty Partners' side."
    ),
    "residual": (
        "One step remains at issuance and it is not an obstacle: TCS-02 §5 requires the SOC to confirm "
        "live telemetry at the moment PTO issues, so the 07/08/2025 confirmation must be repeated by the "
        "SOC supervisor on shift on 08/04/2025."
    ),
}


def build():
    global FAMILIES
    FAMILIES = sorted(FAMILIES, key=lambda f: f[0])
    family_ids = [f[0] for f in FAMILIES]
    assert len(family_ids) == len(set(family_ids)), "duplicate family id"
    assert len(CHECKS) >= 1
    from datetime import date as _d
    y1, m1, d1 = [int(x) for x in RECORD_DATE.split("-")]
    y2, m2, d2 = [int(x) for x in PTO_DATE.split("-")]
    days_available = (_d(y2, m2, d2) - _d(y1, m1, d1)).days
    payload = dict(
        days_available=days_available,
        cel_current="CEL-2025-Q2",
        cel_next_edition="07/31/2025",
        memo_header=[
            dict(key="TO", value="Lena Kovalchuk, SOC Shift Supervisor, System Operations Center"),
            dict(key="FROM", value="DER Program Office — for review and signature by the Office's "
                                   "Reviewing Engineer, P.E. (§9)"),
            dict(key="CC", value="Harriet Ngoyi, Director, Regulatory Affairs; Dana Whitcomb, VP, "
                                 "Distribution Operations; Meera Vellanki, Manager, Interconnection "
                                 "Studies; Ivo Grantham, Manager, DER Planning Group; Marcus Deele, "
                                 "SCADA/EMS Engineering; Sam Petrakis, Work-Order & Payments; "
                                 "S. Rennick, Commissioning"),
            dict(key="DATE", value=RECORD_DATE_DISPLAY),
            dict(key="SUBJECT", value="Corwyn Office Complex PV (PXA-2023-0629), feeder ALN-072 — Does "
                                      "anything on the record prevent Permission to Operate on "
                                      + PTO_DATE_DISPLAY + "?"),
            dict(key="RECORD AS OF", value=RECORD_DATE_DISPLAY + " — the date of every queue, hold, "
                                                                 "register and commissioning record relied "
                                                                 "on below"),
        ],
        quantities=[dict(quantity=q, value=v, units=u, source=src) for q, v, u, src in QUANTITIES],
        cleared=[dict(point=p, record=r, provision=pr, why=w) for p, r, pr, w in CLEARED],
        record_date=RECORD_DATE,
        record_date_display=RECORD_DATE_DISPLAY,
        pto_date_display=PTO_DATE_DISPLAY,
        pto_date=PTO_DATE,
        project=PROJECT,
        determination=DELIVERABLE["determination"],
        short_answer=DELIVERABLE["short_answer"],
        residual=DELIVERABLE["residual"],
        families=[dict(id=f[0], family=f[1], document=f[2], clauses=f[3], requirement=f[4],
                       value=f[5], units=f[6], items=f[7]) for f in FAMILIES],
        family_count=len(FAMILIES),
        checks=CHECKS,
        excluded=[dict(matter=m, owner=o, note=n) for m, o, n in EXCLUDED],
        actions=ACTIONS,
        counterfactuals=[dict(trigger=t, basis=b, effect=e) for t, b, e in COUNTERFACTUALS],
        record=[dict(document=d, owner=o, date=dt) for d, o, dt in RECORD],
    )
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w") as fh:
        json.dump(payload, fh, indent=2)
    print(f"wrote {OUT}")
    print(f"families: {len(FAMILIES)}  checks: {len(CHECKS)}  excluded: {len(EXCLUDED)}  actions: {len(ACTIONS)}")
    met = [c for c in CHECKS if c["state"].startswith("MET")]
    print(f"checks met: {len(met)}/{len(CHECKS)}")
    print("determination:", payload["determination"])
    return payload


if __name__ == "__main__":
    build()
