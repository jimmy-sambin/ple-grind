#!/usr/bin/env python3
"""
Builds /filesystem/Corwyn_PTO_Memo.docx

Every fact, value and citation in the memo is taken from the record file named
in the "Record item" columns.  Nothing is typed in as an independent
calculation; the register and the determination are assembled here so the
memo can be regenerated from one script.
"""
import docx
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = "/filesystem/Corwyn_PTO_Memo.docx"

# ----------------------------------------------------------------------------
# Record facts (source file, page/sheet, item) -- one line per fact
# ----------------------------------------------------------------------------
F = {
    "isa_exec": ("ISA-Corwyn-Office-Complex (Executed Agreement, 09/12/2024), Art. 14",
                 "Executed 09/12/2024; Corwyn signed 09/10/2024"),
    "isa_cap": ("ISA-Corwyn-Office-Complex, Art. 2.4 and Exhibit B.1",
                "700 kW ac; five Vexlar VX-140C at 140 kW ac each"),
    "isa_poi": ("ISA-Corwyn-Office-Complex, Art. 1.3 and Exhibit A",
                "POI = Company POI recloser in the north lot, feeder ALN-072, 13.2 kV"),
    "isa_62": ("ISA-Corwyn-Office-Complex, Art. 6.2",
               "PTO only once Company facilities commissioned and accepted, telemetry live at SOC, "
               "witness test complete, AHJ final approval given"),
    "isa_63": ("ISA-Corwyn-Office-Complex, Art. 6.3",
               "First parallel operation observed by the SOC with the POI recloser under SCADA supervision"),
    "isa_72": ("ISA-Corwyn-Office-Complex, Art. 7.2",
               "Customer provides RTU provisions and TCS-02 points; live telemetry a condition of PTO"),
    "isa_82": ("ISA-Corwyn-Office-Complex, Art. 8.2",
               "On any loss of the utility source at the POI the Facility shall cease to energise within 2.0 seconds"),
    "isa_87": ("ISA-Corwyn-Office-Complex, Art. 8.7",
               "No change to Facility equipment or settings without the Company's written consent"),
    "cx_isa": ("Commissioning Checklist CX-CW-01 Rev 2 (07/14/2025), item 1",
               "ISA executed 09/12/2024"),
    "cx_rtu": ("Commissioning Checklist CX-CW-01 Rev 2, items 2-3",
               "RTU installed and end-to-end point-to-point test accepted by SCADA/EMS Engineering "
               "(M. Deele) 07/08/2025; RTU points valid at SCADA 07/08/2025"),
    "cx_prot": ("Commissioning Checklist CX-CW-01 Rev 2, items 4-6",
                "POI recloser settings and coordination study issued by Distribution Protection "
                "Engineering (N. Achterberg, P.E.) 06/18/2025; DER-side protection reviewed 06/18/2025; "
                "site acceptance items 1-7 complete and accepted in writing 07/08/2025"),
    "cx_meter": ("Commissioning Checklist CX-CW-01 Rev 2, item 7",
                 "Revenue meter RM-0629 set and tested by Alleniom Metering; delivered and received "
                 "registers verified 07/08/2025"),
    "cx_cel": ("Commissioning Checklist CX-CW-01 Rev 2, item 8",
               "VX-140C (5 units): CEL-2025-Q2, Inverters tab, row 18"),
    "cx_coc": ("Commissioning Checklist CX-CW-01 Rev 2, item 9",
               "Certificate of conformance VX-CC-25-0522 on file (UL 1741-SB; IEEE 1547-2018 Cat. III)"),
    "cx_wtdet": ("Commissioning Checklist CX-CW-01 Rev 2, item 10",
                 "Witness test REQUIRED - SWBD-PV breakers are protective devices not carried on CEL-2025-Q2"),
    "cx_ahj": ("Commissioning Checklist CX-CW-01 Rev 2, item 11",
               "AHJ final approval 07/02/2025 under permit WEP-25-0317 (Certificate of Final Approval)"),
    "cx_wt": ("Commissioning Checklist CX-CW-01 Rev 2, item 12",
              "Witness test held 07/08/2025 under switching order DO-2025-0677; record WT-0629-01 signed "
              "by M. Halbrook, P.E.; all test points passed"),
    "cx_soc": ("Commissioning Checklist CX-CW-01 Rev 2, item 13",
               "SOC confirmation of live telemetry by L. Kovalchuk, SOC Shift Supervisor, 07/08/2025"),
    "wt_disp": ("Witness Test Record WT-0629-01 Rev 0 (07/08/2025), Disposition",
                "All test points on INV-C1 to INV-C5 and the Facility passed; disposition: pass"),
    "wt_ai": ("Witness Test Record WT-0629-01, Sheet 6 items 1-2",
              "Anti-islanding: output to zero in 0.39-0.46 s (limit 2.0 s); enter service 301-304 s (min 300 s); pass"),
    "wt_inst": ("Witness Test Record WT-0629-01, page 1",
                "Hioki PQ3198 cal. 02/12/2025 due 02/12/2026; Fluke 1738 cal. 11/20/2024 due 11/20/2025"),
    "cel_row": ("CEL-2025-Q2 (published 04/30/2025), Inverters tab row 18",
                "Vexlar Energy VX-140C, 140 kW, UL 1741-SB, effective 09/16/2024"),
    "cel_front": ("CEL-2025-Q2, Front Matter",
                  "Supersedes CEL-2024-Q4; next scheduled edition CEL-2025-Q3 planned 07/31/2025"),
    "cel_note": ("CEL-2025-Q2, Notes and Cross-References",
                 "Witness test & waiver eligibility requires the installed inverter on the CURRENT edition"),
    "eng3": ("ENG-PRC-014 Rev 3 (04/30/2025), Sec. 3 and corollaries 2 and 5",
             "Waiver only for equipment on the CURRENT CEL; any unlisted protective device or inverter "
             "requires an on-site witness test before PTO"),
    "eng41": ("ENG-PRC-014 Rev 3, Sec. 4.1",
              "Coordinator verifies no more recent CEL edition has been published and records the CEL row "
              "reference; unlisted model -> 'witness test required'"),
    "eng43": ("ENG-PRC-014 Rev 3, Sec. 4.3",
              "PTO shall not issue absent a signed witness-test disposition or a signed waiver disposition "
              "supported by a Sec. 4.1 eligibility determination"),
    "eng42": ("ENG-PRC-014 Rev 3, Sec. 4.2",
              "A required on-site witness test is never deferred to a post-PTO date; no conditional PTO"),
    "tcs5": ("TCS-02 Rev 1, Sec. 5",
             "No PTO for >=500 kW without live telemetry: RTU installed, end-to-end commissioned, "
             "approved transport, all Sec. 6 points valid at the SCADA display at the moment PTO issues"),
    "tcs5c": ("TCS-02 Rev 1, Sec. 5 (closing paragraph)",
              "Compliance confirmed by the SOC Shift Supervisor on shift at the time PTO is requested"),
    "tcs36": ("TCS-02 Rev 1, Sec. 3.6",
              "End-to-end point-to-point test verified at the SCADA operator display prior to acceptance"),
    "tcs34": ("TCS-02 Rev 1, Sec. 3.4",
              "Customer provides dedicated station AC branch circuit backed by UPS for a minimum 4-hour outage"),
    "dps62": ("DPS-07 Rev 2, Sec. 6.2",
              "Site acceptance items 1-7 performed and witnessed by Alleniom before placing the site in service"),
    "dps63": ("DPS-07 Rev 2, Sec. 6.3",
              "Cutover not to proceed until all Sec. 6.2 items accepted in writing; initial parallel operation "
              "observed by the system operator with the recloser under SCADA supervision"),
    "dps55": ("DPS-07 Rev 2, Sec. 5.5 and Sec. 5.1(c)",
              "POI recloser settings issued in writing by Distribution Protection Engineering; coordination "
              "documented in the site protection coordination study before energization"),
    "dis51": ("DIS-01 Rev 4, Sec. 5 Table 5-1 (Category 2, 500 kW - 1 MW export sites)",
              "DER-side disconnect required; interconnection protective functions by certified inverter; "
              "bidirectional revenue meter; utility RTU and SCADA telemetry per TCS-02; ANSI 32 not applicable "
              "to a load-serving site"),
    "dis34": ("DIS-01 Rev 4, Sec. 3.4 and Sec. 3.5",
              "Legacy DER at the same PCC counts toward the aggregate; applicant must identify existing equipment"),
    "dis36": ("DIS-01 Rev 4, Sec. 3.6",
              "A limit below nameplate is recognised only on a UL 1741/UL 3141 PCS certification plus an "
              "approved Control Narrative; otherwise nameplate governs"),
    "dis7": ("DIS-01 Rev 4, Sec. 7",
             "Post-execution changes to capacity or POI require withdrawal and reapplication"),
    "tar125": ("APUC Tariff Vol. III Sec. 12.5",
               "Construction-payment default: written notice, 30-business-day deadline, project on hold (not "
               "withdrawn) while the deadline runs; hold released on full payment"),
    "tar124": ("APUC Tariff Vol. III Sec. 12.4",
               "Deemed withdrawal 30 business days after a Notice of Impending Withdrawal/Cancellation"),
    "tar126": ("APUC Tariff Vol. III Sec. 12.6",
               "Interconnection service commences only on an executed ISA and the Company's written PTO"),
    "tar123": ("APUC Tariff Vol. III Sec. 12.3",
               "Queue position is set on completeness; not transferable between applications"),
    "ahj_final": ("City of Wrenford, Certificate of Final Approval, permit WEP-25-0317 (07/02/2025)",
                  "Final inspection approved 07/02/2025, no corrections; permitted work may be energised and "
                  "operated in parallel on the utility's permission"),
    "ahj_cond": ("City of Wrenford, permit WEP-25-0317 (issued 05/27/2025)",
                 "No permitted work shall be energised or operated in parallel before final approval"),
    "q_act": ("2025-07-14 Active Queue Report, Active Queue tab",
              "PXA-2023-0629 Corwyn Realty Partners, Corwyn Office Complex PV, 700 kW, ALN-072, "
              "queue date 07/11/2023, status 'commissioning'"),
    "q_hold": ("2025-07-14 On-Hold Queue Report, Holds tab (140 rows)",
               "PXA-2023-0629 does not appear"),
    "soc_log": ("SOC PTO-Hold Log DER-EQP-SOC-PTOH (07/14/2025), Entries tab (7 rows)",
                "Corwyn Office Complex PV does not appear; no telemetry refusal of record"),
    "wo_led": ("Construction Work-Order Payment Ledger (as of 07/14/2025)",
               "No line for PXA-2023-0629 anywhere in the ledger; no open balance"),
    "wnl": ("Withdrawal Notice Log ICQ-WNL-STANDING Rev 2025.28 (07/14/2025), 12 notices",
            "No notice to PXA-2023-0629"),
    "abn": ("Abnormality Hold List (07/14/2025), 16 flagged applications",
            "PXA-2023-0629 not listed"),
    "sch": ("Standards Conflict Hold List SCR-HL-004 Rev 12 (07/14/2025), 12 applications",
            "PXA-2023-0629 not listed; hold list is populated only at initial technical screening"),
    "edr": ("Existing-DER Register Extract (as of 07/14/2025), 21 rows",
            "No DER of record at 2400 Corwyn Parkway, Wrenford"),
    "compl": ("Completed Sites Awaiting Utility Equipment DER-EQP-COMPL Rev 3 (07/14/2025), 7 sites",
              "Corwyn Office Complex PV does not appear; its RTU and POI recloser are installed"),
    "req": ("Corwyn Realty Partners letter 07/10/2025",
            "Requests written PTO from 08/04/2025; construction complete 06/27/2025; witness test 07/08/2025; "
            "City of Wrenford final approval 07/02/2025"),
    "sis": ("SIS Backlog Status DPG-SIS-BL-2025-07 (07/14/2025)",
            "No system impact study row for PXA-2023-0629"),
    "dis31": ("DIS-01 Rev 4, Sec. 3 Table 3-1 (commercial small-scale 500 kW - 1 MW)",
              "Review path: initial screening + supplemental review under SRP-3 (no system impact study)"),
    "dir": ("DIR-2025-0627 (06/27/2025) and RA-2025-07-01 (07/01/2025)",
            "Every disposition to be tariff-defensible on its face; noticing, payment-deadline and "
            "hold-clearance procedures followed as written"),
    "eq": ("Equipment Schedule E-101 Rev C (06/24/2025); Monitoring & Comms Schedule E-401 Rev C (06/24/2025)",
           "PP-1 circuit 1: dedicated 20 A to the RTU enclosure through a 1.5 kVA UPS (5.5 h at RTU load); "
           "COM-RTU: per-inverter ac power and status to the utility RTU"),
}

def cite(k):
    return F[k][0]

def val(k):
    return F[k][1]


# ----------------------------------------------------------------------------
# Register rows: exactly one row per constraint family
# (family, document, clause(s), requirement, recorded value/status, record item)
# ----------------------------------------------------------------------------
REGISTER = [
 ("R1  Written permission to operate (contract gate)",
  "ISA-Corwyn-Office-Complex (executed 09/12/2024)",
  "Art. 6.2; Art. 1.5",
  "Written PTO issued only when (a) Company facilities commissioned and accepted, (b) telemetry live at the SOC, "
  "(c) witness test complete, (d) AHJ final approval given",
  "All four satisfied on the face of the file; ISA executed 09/12/2024",
  "CX-CW-01 items 1-13; WT-0629-01; WEP-25-0317 Certificate of Final Approval"),

 ("R2  Live telemetry at the SOC",
  "TCS-02 Rev 1 (effective 06/01/2021)",
  "Sec. 5; Sec. 3.6; Sec. 6",
  ">=500 kW: utility-owned RTU installed, end-to-end commissioned, approved transport, all Sec. 6 points valid at "
  "the SCADA display at the moment PTO issues; SOC Shift Supervisor confirms",
  "RTU installed and end-to-end test accepted 07/08/2025; points valid at SCADA 07/08/2025; SOC live-telemetry "
  "confirmation 07/08/2025; site is NOT on the SOC PTO-Hold Log",
  "CX-CW-01 items 2-3, 13; DER-EQP-SOC-PTOH"),

 ("R3  Certified Equipment List / witness-test eligibility",
  "ENG-PRC-014 Rev 3 (04/30/2025)",
  "Sec. 3 (cor. 2, 5); Sec. 4.1",
  "Waiver only for equipment on the CURRENT CEL; any unlisted inverter or protective device requires an on-site "
  "witness test before PTO",
  "Inverters listed (CEL-2025-Q2, Inverters row 18); SWBD-PV breakers are protective devices not on CEL-2025-Q2, "
  "so witness test was required - and was performed",
  "CEL-2025-Q2; CX-CW-01 items 8, 10, 12; WT-0629-01"),

 ("R4  Commissioning record as a PTO prerequisite",
  "ENG-PRC-014 Rev 3",
  "Sec. 4.3; Sec. 4.2",
  "PTO shall not issue absent a signed witness-test disposition or a signed waiver disposition; a required "
  "witness test is never deferred post-PTO",
  "Signed witness-test disposition on file: WT-0629-01 Rev 0, 07/08/2025, disposition 'pass', signed by the "
  "witness engineer M. Halbrook, P.E.",
  "WT-0629-01 (4 pp.); CX-CW-01 item 12"),

 ("R5  POI recloser site acceptance and written acceptance before cutover",
  "DPS-07 Rev 2 (effective 09/15/2023)",
  "Sec. 6.2; Sec. 6.3",
  "Items 1-7 performed and witnessed by Alleniom, accepted in writing, before the site is placed in service",
  "Items 1-7 complete and accepted in writing by Distribution Protection Engineering "
  "(N. Achterberg, P.E.) 07/08/2025",
  "CX-CW-01 item 6"),

 ("R6  Protective and control equipment by category",
  "DIS-01 Rev 4 (effective 03/01/2024)",
  "Sec. 5, Table 5-1 (Category 2); Sec. 6",
  "Category 2 export site: customer lockable visible-break disconnect; interconnection protective functions by "
  "certified inverter; bidirectional revenue meter; utility RTU and SCADA telemetry",
  "AD-C1 to AD-C5 installed, padlocked and proven in the witness test (sheets 1-5 item 11); inverters certified "
  "IEEE 1547-2018 Cat. III; meter RM-0629 verified 07/08/2025; RTU installed",
  "CX-CW-01 items 2, 7; WT-0629-01; VX-CC-25-0522"),

 ("R7  Protection settings issued in writing; coordination documented",
  "DPS-07 Rev 2",
  "Sec. 5.5; Sec. 5.1(c)",
  "POI recloser settings issued in writing by Distribution Protection Engineering; coordination documented "
  "before energisation",
  "Settings and coordination study issued 06/18/2025 (N. Achterberg, P.E.); document itself held by Distribution "
  "Protection Engineering - under separate review, not assessed here",
  "CX-CW-01 items 4-5"),

 ("R8  Authority having jurisdiction - final approval",
  "City of Wrenford electrical permit WEP-25-0317",
  "Permit condition (issued 05/27/2025); Certificate of Final Approval",
  "No permitted work energised or operated in parallel before final approval",
  "Final inspection approved 07/02/2025, no corrections; Certificate of Final Approval issued 07/02/2025",
  "WEP-25-0317 permit and Certificate of Final Approval"),

 ("R9  Construction-payment default",
  "APUC Tariff Vol. III Sec. 12.5; ISA Art. 10",
  "Sec. 12.5; Art. 10.1-10.2",
  "Unpaid work-order or facilities invoice puts the project on hold (not withdrawn) while a 30-business-day "
  "payment deadline runs",
  "No invoice and no open balance of record for PXA-2023-0629 (no line for the site anywhere in the ledger)",
  "Construction Work-Order Payment Ledger (07/14/2025)"),

 ("R10 Deemed withdrawal / notice of impending withdrawal",
  "APUC Tariff Vol. III Sec. 12.4; POL-QM-05 Rev 3",
  "Sec. 12.4; POL-QM-05 Sec. 3",
  "Deemed withdrawal only 30 business days after service of a written NOIW; log of all notices",
  "No notice of record addressed to PXA-2023-0629 (12 notices in the log, none for this site)",
  "Withdrawal Notice Log ICQ-WNL-STANDING Rev 2025.28"),

 ("R11 Aggregation and shared-POI eligibility",
  "DIS-01 Rev 4",
  "Sec. 3.4; Sec. 3.5",
  "Legacy DER at the same PCC counts toward the aggregate; a new DER at a premises already hosting DER must "
  "declare it and be verified against the existing-DER register",
  "No DER of record at 2400 Corwyn Parkway; 700 kW ac is the whole aggregate; no aggregation issue",
  "Existing-DER Register Extract (07/14/2025)"),

 ("R12 Controlled-capacity recognition below nameplate",
  "DIS-01 Rev 4; CEL-2025-Q2 front matter",
  "Sec. 3.6",
  "A limit below nameplate is recognised only on a UL 1741/UL 3141 PCS certification plus an approved Control "
  "Narrative; otherwise nameplate governs classification, program scope and study",
  "No controlled limit claimed or on file; nameplate 700 kW ac governs and equals the ISA capacity",
  "ISA Art. 2.4; Equipment Schedule E-101 Rev C"),

 ("R13 Metering at the point of interconnection",
  "ISA Art. 7.1; DIS-01 Table 5-1 (Category 2)",
  "Art. 7.1; Table 5-1 'Metering'",
  "Bidirectional revenue meter at the POI, owned, installed, tested and maintained by the Company",
  "RM-0629, 13.2 kV primary metering, set and tested; delivered and received registers verified 07/08/2025",
  "CX-CW-01 item 7"),

 ("R14 First parallel operation after PTO",
  "ISA Art. 6.3; DPS-07 Rev 2",
  "Art. 6.3; Sec. 6.3",
  "Initial parallel operation observed by the SOC with the POI recloser under active SCADA supervision",
  "Not yet performed - a PTO-day SOC step, not a precondition to issuing PTO",
  "ISA Art. 6.3; DPS-07 Sec. 6.3"),

 ("R15 Queue position and queue-order processing  [EXCLUDED - Meera Vellanki, weekly queue reports]",
  "APUC Tariff Vol. III Sec. 12.3, Sec. 12.7",
  "Sec. 12.3; Sec. 12.7",
  "Queue position fixed on completeness; applications processed in queue order on a nondiscriminatory basis; "
  "Sec. 12.7 expressly does not govern construction or equipment sequencing",
  "PXA-2023-0629 in active status 'commissioning' with queue date 07/11/2023; not on hold - recorded for "
  "context only, not relied on",
  "2025-07-14 Active Queue Report; 2025-07-14 On-Hold Queue Report"),

 ("R16 System impact study and its conditions  [EXCLUDED - Ivo Grantham, DER Planning Group]",
  "DIS-01 Rev 4; SIS Backlog Status",
  "Sec. 3 Table 3-1; SRP-3 Rev 3",
  "Category 2 (500 kW - 1 MW) review path is initial screening + supplemental review; no system impact study "
  "is required for this class",
  "No SIS row for PXA-2023-0629; the ISA recitals record that the Company's DIS-01 Rev 4 review was completed "
  "and the Facility approved for execution",
  "SIS Backlog Status DPG-SIS-BL-2025-07; ISA recitals"),

 ("R17 RTU and POI recloser installation, configuration and commissioning tests  "
  "[EXCLUDED - SCADA/EMS Engineering and Distribution Protection Engineering]",
  "TCS-02 Rev 1; DPS-07 Rev 2",
  "Sec. 3, Sec. 3.6; Sec. 6.2",
  "Utility-owned RTU and POI recloser installed, commissioned end-to-end and site-accepted",
  "Recorded complete: RTU end-to-end test accepted and points valid 07/08/2025; recloser site acceptance items "
  "1-7 accepted in writing 07/08/2025 - status as recorded by the responsible groups, not re-reviewed here",
  "CX-CW-01 items 2-6"),
]

# ----------------------------------------------------------------------------
# Clearances: items examined and found NOT to stand in the way
# ----------------------------------------------------------------------------
CLEARANCES = [
 ("The witness-test / Certified Equipment List question",
  "The checklist required an on-site witness test (not a waiver) because the SWBD-PV breakers are protective "
  "devices not carried on CEL-2025-Q2 (ENG-PRC-014 Sec. 3 cor. 2; Sec. 4.1). That is a precondition, not a "
  "disqualification, and it was discharged: WT-0629-01 Rev 0, 07/08/2025, all points on INV-C1 to INV-C5 and "
  "the Facility passed, signed by the witness engineer M. Halbrook, P.E. The inverters themselves are listed - "
  "Vexlar VX-140C, CEL-2025-Q2 Inverters tab row 18 - and the certificate of conformance VX-CC-25-0522 "
  "(UL 1741-SB; IEEE 1547-2018 Category III) is on file. ENG-PRC-014 Sec. 4.3 is therefore satisfied: a signed "
  "witness-test disposition exists, and PTO is not being issued against a future test.",
  [("eng3",), ("cx_wtdet",), ("cel_row",), ("wt_disp",), ("cx_coc",), ("eng43",)]),

 ("Anti-islanding and enter-service performance",
  "With INV-C1 to INV-C5 exporting 608 kW in total, opening the POI recloser under DO-2025-0677 drove every "
  "inverter to zero in 0.39-0.46 s (limit 2.0 s), and re-closing brought them back after 301-304 s (minimum "
  "300 s). ISA Art. 8.2 requires cessation within 2.0 s; the measured worst case is 0.46 s.",
  [("wt_ai",), ("isa_82",)]),

 ("Instrument calibration",
  "Every instrument used for the witness test was in calibration on the test date: Hioki PQ3198 calibrated "
  "02/12/2025, due 02/12/2026; Fluke 1738 calibrated 11/20/2024, due 11/20/2025.",
  [("wt_inst",)]),

 ("Authority having jurisdiction",
  "The City of Wrenford Certificate of Final Approval for permit WEP-25-0317 issued 07/02/2025 - final "
  "inspection approved with no corrections - and states that the permitted work may be energised and operated "
  "in parallel on the utility's permission. The permit condition that no work be paralleled before final "
  "approval is therefore discharged.",
  [("ahj_final",), ("ahj_cond",)]),

 ("Construction-payment default",
  "PXA-2023-0629 has no invoice and no open balance in the construction work-order payment ledger as of "
  "07/14/2025, so Tariff Sec. 12.5 is not engaged and no 30-business-day payment hold is running.",
  [("wo_led",), ("tar125",)]),

 ("Notices of impending withdrawal / deemed withdrawal",
  "No notice of impending withdrawal or cancellation has been served on Corwyn Realty Partners; the 12 notices "
  "in the standing log are all to other applicants. Nothing is running against this application under Tariff "
  "Sec. 12.4.",
  [("wnl",), ("tar124",)]),

 ("Screening holds (abnormality and standards-conflict lists)",
  "PXA-2023-0629 is on neither the Abnormality Hold List nor the Standards Conflict Hold List. The "
  "DIS-01 Sec. 5 / DPS-07 Sec. 4.2 POI-recloser question that parks the 12 applications on the standards-conflict "
  "list is, in any event, moot at this site: the utility-owned POI recloser is installed and its site acceptance "
  "was accepted in writing on 07/08/2025, so the site satisfies the more demanding of the two documents.",
  [("abn",), ("sch",), ("dis51",), ("dps62",)]),

 ("Aggregation with existing generation",
  "The Existing-DER Register Extract as of 07/14/2025 shows no DER of record at 2400 Corwyn Parkway, Wrenford. "
  "The aggregate nameplate at the point of common coupling is the five VX-140C units, 700 kW ac, which is the "
  "capacity in the executed ISA. No aggregation question arises under DIS-01 Sec. 3.4.",
  [("edr",), ("dis34",), ("isa_cap",)]),

 ("Capacity, point of interconnection and any post-execution change",
  "ISA capacity (700 kW ac) and POI (feeder ALN-072, 13.2 kV, Company's POI recloser in the north lot) match the "
  "as-built equipment schedule (five VX-140C, 140 kW each) and the AHJ permit scope (700 kW ac on five "
  "canopies). No change to either material term is on file, so DIS-01 Sec. 7 and Tariff Sec. 12.6 are not "
  "engaged.",
  [("isa_cap",), ("isa_poi",), ("dis7",), ("tar126",)]),

 ("Controlled capacity below nameplate",
  "No PCS certification, control narrative or claimed operating limit below nameplate is on file for this site. "
  "Nameplate therefore governs under DIS-01 Sec. 3.6, and nameplate is the ISA capacity; there is nothing left "
  "unrecognised.",
  [("dis36",), ("isa_cap",)]),

 ("Utility-owned equipment availability",
  "The site is not on the Completed Sites Awaiting Utility Equipment register (7 sites). Its RTU and POI "
  "recloser are installed, so neither the OG-17 allocation question nor the ~8-month supplier lead time "
  "documented by SCADA/EMS touches this site.",
  [("compl",), ("cx_rtu",), ("cx_prot",)]),

 ("Queue status",
  "PXA-2023-0629 sits in the active queue in status 'commissioning' with queue date 07/11/2023 and does not "
  "appear in the on-hold population. Queue position is in any event under separate review (Meera Vellanki) and "
  "is not relied on for this determination.",
  [("q_act",), ("q_hold",), ("dir",)]),

 ("System impact study",
  "Commercial small-scale (500 kW - 1 MW) applications take the review path 'initial screening + supplemental "
  "review under SRP-3'; no system impact study is required for the class, and none exists for this application. "
  "The ISA recitals record completion of the DIS-01 Rev 4 review and approval of the Facility for ISA "
  "execution. SIS conditions are under separate review (Ivo Grantham) and are not relied on.",
  [("dis31",), ("sis",), ("isa_exec",)]),
]

# ----------------------------------------------------------------------------
# Actions required before / on 08/04/2025
# ----------------------------------------------------------------------------
ACTIONS = [
 ("A1", "Issue the written Permission to Operate for Corwyn Office Complex PV (PXA-2023-0629) effective "
        "08/04/2025, on the Company's letterhead, over the signature of the Office's reviewing engineer (P.E.).",
  "DER Program Office - reviewing engineer (P.E.)", "07/14/2025 - 08/04/2025",
  "Yes - drafting and signature are wholly within the Office's control."),
 ("A2", "Confirm, at the moment of issue on 08/04/2025, that the RTU is presenting all TCS-02 Sec. 6 points as "
        "valid (not stale, not forced, not bad-quality) at the SCADA operator display, and record that "
        "confirmation against the interconnection file.",
  "L. Kovalchuk, SOC Shift Supervisor (TCS-02 Sec. 5)", "08/04/2025",
  "Yes - a shift-turnover check; the same confirmation was given on 07/08/2025 and the site is not on the "
  "PTO-Hold Log."),
 ("A3", "Re-confirm the CEL edition in force on the issue date before the commissioning record is closed, "
        "because CEL-2025-Q3 is scheduled for 07/31/2025 and the checklist cites CEL-2025-Q2 (ENG-PRC-014 "
        "Sec. 4.1). Record the edition identifier and the VX-140C row reference on the checklist.",
  "S. Rennick, Commissioning (with Evan Solberg, Standards Engineering, as CEL owner)", "07/31/2025 - 08/04/2025",
  "Yes - a desk check of one document; it cannot reverse the determination, because the site was "
  "witness-tested rather than waived (ENG-PRC-014 Sec. 3 cor. 5)."),
 ("A4", "Observe the first parallel operation with the POI recloser under SCADA supervision and log it against "
        "the interconnection file.",
  "System Operations Center (ISA Art. 6.3; DPS-07 Sec. 6.3)", "08/04/2025",
  "Yes - performed by the SOC on the day."),
 ("A5", "No further action is required of Corwyn Realty Partners before 08/04/2025. The Company should, in the "
        "PTO letter, remind Corwyn of the three continuing customer obligations that bear on keeping the "
        "permission alive: keep the RTU station-service circuit (PP-1 circuit 1), the UPS and the COM-RTU link "
        "in service (ISA Art. 7.2; TCS-02 Sec. 3.4); make no change to equipment or settings without the "
        "Company's written consent (ISA Art. 8.7); and give five business days' notice of any planned outage "
        "longer than one day (ISA Art. 8.6).",
  "DER Program Office to Corwyn Realty Partners (N. Ferreira-Holt, Director of Property Operations)",
  "In the PTO letter", "Yes - wording only; nothing is outstanding on Corwyn's side."),
]

EXCLUDED = [
 ("RTU and POI recloser installation, configuration and commissioning tests",
  "SCADA/EMS Engineering (Marcus Deele) and Distribution Protection Engineering"),
 ("POI recloser settings and the protection coordination study behind them",
  "Distribution Protection Engineering (N. Achterberg, P.E.) - issued 06/18/2025 and held outside these records"),
 ("The site's queue position",
  "Meera Vellanki, Manager, Interconnection Studies (week-by-week queue reports)"),
 ("The system impact study and its conditions",
  "Ivo Grantham, Manager, DER Planning Group - held outside these records"),
]


# ----------------------------------------------------------------------------
# Document helpers
# ----------------------------------------------------------------------------
def set_cell_bg(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hexcolor)
    tcPr.append(shd)

def cell_text(cell, text, bold=False, size=8, color=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    if color:
        run.font.color.rgb = color

def make_table(doc, headers, rows, widths, header_fill="1F3864", size=8):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        cell_text(hdr[i], h, bold=True, size=size, color=RGBColor(0xFF, 0xFF, 0xFF))
        set_cell_bg(hdr[i], header_fill)
    for r in rows:
        cells = t.add_row().cells
        for i, c in enumerate(r):
            cell_text(cells[i], str(c), size=size)
    t.autofit = False
    for i, w in enumerate(widths):
        t.columns[i].width = Inches(w)
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)
    return t

def para(doc, text, size=10.5, bold=False, italic=False, space_after=6, indent=0, align=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    if indent:
        p.paragraph_format.left_indent = Inches(indent)
    if align:
        p.alignment = align
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    return p

def bullet(doc, text, size=10, bold_lead=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.left_indent = Inches(0.3)
    if bold_lead:
        r = p.add_run(bold_lead)
        r.bold = True
        r.font.size = Pt(size)
        r.font.name = "Calibri"
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.name = "Calibri"
    return p

def heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(13 if level == 1 else 11)
    r.font.name = "Calibri"
    r.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
    return p

def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Corwyn Office Complex PV (PXA-2023-0629) - PTO determination, 07/14/2025 - page ")
    run.font.size = Pt(8)
    fld = OxmlElement('w:fldSimple')
    fld.set(qn('w:instr'), 'PAGE')
    p._p.append(fld)


# ----------------------------------------------------------------------------
# Build
# ----------------------------------------------------------------------------
doc = Document()
sec = doc.sections[0]
sec.top_margin = Inches(0.7)
sec.bottom_margin = Inches(0.6)
sec.left_margin = Inches(0.75)
sec.right_margin = Inches(0.75)
add_page_number_footer(sec)

style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(10.5)

# Letterhead
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(0)
r = p.add_run("ALLENIOM UTILITIES - DER PROGRAM OFFICE")
r.bold = True
r.font.size = Pt(14)
r.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
para(doc, "4200 Veldmere Boulevard, Halston, Alleron 01HA  ·  (612) 555-0100  ·  der.program@alleniom.com",
     size=8.5, space_after=2)
para(doc, "INTERNAL MEMORANDUM", size=15, bold=True, space_after=8)

hdr_rows = [
 ("TO:", "Lena Kovalchuk, SOC Shift Supervisor (lena.kovalchuk@alleniom.com)"),
 ("FROM:", "M. Halbrook, P.E. - Reviewing Engineer, DER Program Office (Alleniom DER Field Engineering, "
           "AFE-1042) - signature at section 10"),
 ("CC:", "S. Rennick, Commissioning, DER Program Office;  Evan Solberg, Standards Engineering (CEL owner)"),
 ("DATE:", "07/14/2025  (record cut-off for this determination)"),
 ("SUBJECT:", "Corwyn Office Complex PV, PXA-2023-0629, feeder ALN-072 - may Permission to Operate issue on "
              "08/04/2025 as Corwyn Realty Partners requests?"),
 ("REF:", "ISA-Corwyn-Office-Complex (executed 09/12/2024); Corwyn Realty Partners letter 07/10/2025; "
          "Commissioning Checklist CX-CW-01 Rev 2 (07/14/2025); WT-0629-01 Rev 0 (07/08/2025)"),
]
t = doc.add_table(rows=0, cols=2)
t.autofit = False
t.columns[0].width = Inches(1.0)
t.columns[1].width = Inches(6.0)
for a, b in hdr_rows:
    cells = t.add_row().cells
    cell_text(cells[0], a, bold=True, size=9.5)
    cell_text(cells[1], b, size=9.5)
    cells[0].width = Inches(1.0)
    cells[1].width = Inches(6.0)
    cells[0].paragraphs[0].paragraph_format.right_indent = Pt(0)
doc.add_paragraph()

# ---- 1. Answer
heading(doc, "1.  ANSWER GIVEN TO THE SOC")
para(doc, "Yes.  On the record as it stands at 07/14/2025, nothing in the DER Program Office's file stands in the way "
          "of the Company issuing written Permission to Operate (PTO) for Corwyn Office Complex PV, PXA-2023-0629, "
          "on 08/04/2025.  Every condition the record attaches to PTO for this site has been met and is evidenced "
          "on the face of the file.  Ms. Kovalchuk may issue PTO on 08/04/2025, subject only to the SOC's "
          "live-telemetry confirmation taken at the moment of issue (TCS-02 Sec. 5) and to the ordinary PTO-day "
          "steps in section 6, all of which are within the Company's own control and all of which can be "
          "completed on or before 08/04/2025.")
para(doc, "Because the answer is yes, section 5 records every item on the record that was examined for a "
          "disqualifying defect, what it rested on, and why it does not stand in the way.  If the SOC's live-telemetry "
          "confirmation cannot be taken, or the CEL re-check cannot be closed, the answer changes: PTO would then "
          "be refused, not deferred conditionally, because ENG-PRC-014 Sec. 4.2 and TCS-02 Sec. 5 both forbid "
          "conditional or interim PTO.",
     size=10)

# ---- 2. Scope
heading(doc, "2.  WHAT THIS MEMORANDUM DOES AND DOES NOT COVER")
para(doc, "This memorandum determines one question only: whether written PTO may issue for PXA-2023-0629 on "
          "08/04/2025 on the strength of the DER Program Office's record.  It proceeds from the documents on file "
          "through 07/14/2025 and from the responsible groups' recorded acceptances.  It takes the record as it "
          "finds it and does not re-perform any other group's engineering.")
para(doc, "Four matters are under separate review and are expressly not for this memorandum.  They are excluded "
          "from the determination below, and the determination neither depends on nor disturbs them:", size=10)
make_table(doc, ["Matter under separate review", "Reviewed by"],
           [(a, b) for a, b in EXCLUDED], [3.6, 3.4])
para(doc, "Nothing else is under separate review.  Every other item on the file that could bear on PTO is "
          "addressed in this memorandum.", size=10)

# ---- 3. Determination
heading(doc, "3.  DETERMINATION AND BASIS - GATING REQUIREMENTS REGISTER")
para(doc, "The register below sets out, one row per constraint family, the requirement the governing document "
          "imposes on Permission to Operate for this site, the value or status the record shows at 07/14/2025, "
          "and the item that supports it.  Seventeen families are defined by the documents that govern PTO; each "
          "appears exactly once.  Rows R15 to R17 record the three excluded matters and are not relied on.", size=10)
make_table(doc, ["Constraint family", "Governing document", "Clause(s)", "Requirement",
                 "Recorded value / status at 07/14/2025", "Record item"],
           [(a, b, c, d, e, f) for (a, b, c, d, e, f) in REGISTER],
           [1.15, 0.95, 0.65, 1.55, 1.60, 1.10], size=7)

# ---- 4. Narrative basis
heading(doc, "4.  BASIS, IN THE ORDER THE RECORD SUPPLIES IT")
narr = [
 ("The contract gate is open. ",
  "The Interconnection Service Agreement was executed 09/12/2024 (Corwyn signed 09/10/2024). Article 6.2 makes "
  "parallel operation begin only on the Company's written PTO, issued once four things are true: the Company's "
  "facilities are commissioned and accepted, telemetry is live at the SOC, the witness test is complete, and the "
  "AHJ has given final approval of the customer's facilities. Tariff Sec. 12.6 says the same thing. Each of the "
  "four is evidenced."),
 ("Company's facilities commissioned and accepted. ",
  "The utility RTU was installed and its end-to-end point-to-point test accepted by SCADA/EMS Engineering "
  "(Marcus Deele) on 07/08/2025, with the RTU points confirmed valid at SCADA the same day (TCS-02 Sec. 3.6). "
  "The POI recloser's site acceptance items 1 to 7 under DPS-07 Sec. 6.2 were completed and accepted in writing "
  "by Distribution Protection Engineering (N. Achterberg, P.E.) on 07/08/2025. The revenue meter RM-0629 was set "
  "and tested by Alleniom Metering, with delivered and received registers verified, on 07/08/2025. All three "
  "entries carry the same date and are recorded on CX-CW-01 Rev 2, dated 07/14/2025."),
 ("Telemetry is live and the SOC has already confirmed it. ",
  "TCS-02 Sec. 5 contains no interim or provisional provision: for a site at or above 500 kW, PTO issues only on "
  "live telemetry, and compliance is confirmed by the SOC Shift Supervisor on shift at the time PTO is requested. "
  "Lena Kovalchuk confirmed live telemetry for this site on 07/08/2025 (CX-CW-01 item 13), and the site does not "
  "appear on the SOC PTO-Hold Log of 07/14/2025, whose seven entries are all other sites held for "
  "telemetry reasons. The confirmation for 08/04/2025 must be taken again on the day; that is step A2."),
 ("The witness test is complete and passed, and it was the correct route. ",
  "The coordinator did not claim a waiver. The checklist records 'witness test required', and the reason given is "
  "correct: the SWBD-PV breakers are protective devices, and ENG-PRC-014 Sec. 3 corollary 2 requires every "
  "protective device as well as every inverter to appear on the current CEL edition before a waiver is available. "
  "CEL-2025-Q2 carries no protective devices at all, so a waiver was not open to this site. The test was held on "
  "07/08/2025 under switching order DO-2025-0677, with the SOC observing; WT-0629-01 Rev 0 records eleven "
  "point-by-point tests on each of INV-C1 to INV-C5 and both Facility tests - fifty-seven test points in all, "
  "every one a pass - signed by the witness engineer "
  "M. Halbrook, P.E. and countersigned by the commissioning coordinator and the customer's commissioning agent. "
  "ENG-PRC-014 Sec. 4.3 is satisfied by a signed witness-test disposition, and Sec. 4.2's prohibition on "
  "deferring the test to a post-PTO date is not engaged, because the test is behind us."),
 ("The authority having jurisdiction has given final approval. ",
  "The City of Wrenford issued the Certificate of Final Approval under electrical permit WEP-25-0317 on "
  "07/02/2025 - final inspection approved, no corrections - and the certificate states that the permitted work "
  "may be energised and operated in parallel on the utility's permission. The permit's own condition that no "
  "work be paralleled before final approval is therefore discharged, and the ISA Art. 6.2 AHJ condition with it."),
 ("Nothing is running against the application in the queue. ",
  "PXA-2023-0629 is in the active queue in status 'commissioning' with queue date 07/11/2023, and does not appear "
  "in the 140-row on-hold export. It is on neither the Abnormality Hold List nor the Standards Conflict Hold "
  "List. No notice of impending withdrawal has been served on Corwyn - the 12 notices in the standing log are "
  "all to other applicants - so nothing runs under Tariff Sec. 12.4. There is no invoice and no open balance in "
  "the construction work-order payment ledger, so the Tariff Sec. 12.5 payment-default hold is not engaged."),
 ("Nothing about the facility's size or configuration is unresolved. ",
  "The five Vexlar VX-140C inverters at 140 kW ac each give 700 kW ac, which is exactly the capacity in the "
  "executed ISA (Art. 2.4, Exhibit B.1) and in the AHJ permit scope. No controlled operating limit is claimed, so "
  "DIS-01 Sec. 3.6 does not arise and nameplate governs. No DER of record exists at 2400 Corwyn Parkway, so "
  "DIS-01 Sec. 3.4 aggregation does not arise. No change to capacity or point of interconnection is on file, so "
  "DIS-01 Sec. 7 and Tariff Sec. 12.6 are not engaged."),
 ("Nothing is waiting on utility equipment. ",
  "The site is not on the Completed Sites Awaiting Utility Equipment register (seven sites) and not on the "
  "supplier-dependent population in the SCADA/EMS lead-time report. Its RTU and POI recloser are installed."),
]
for lead, body in narr:
    bullet(doc, body, size=9.5, bold_lead=lead)

# ---- 5. Clearances
heading(doc, "5.  ITEMS EXAMINED THAT DO NOT STAND IN THE WAY")
para(doc, "Each item below is something on the record that could, on a first reading, have been treated as a "
          "blocker.  Each is set out with what it rests on and why it does not bar PTO on 08/04/2025.", size=10)
for title, body, keys in CLEARANCES:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(1)
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(10)
    r.font.name = "Calibri"
    para(doc, body, size=9.5, space_after=1, indent=0.15)
    _seen = []
    for k in keys:
        c_ = cite(k[0])
        if c_ not in _seen:
            _seen.append(c_)
    src = "; ".join(_seen)
    para(doc, "Record: " + src + ".", size=8, italic=True, space_after=2, indent=0.15)

# ---- 6. Actions
heading(doc, "6.  WHAT HAS TO BE DONE BEFORE 08/04/2025, BY WHOM, AND WHETHER IT CAN BE")
para(doc, "None of these is a defect in the application.  A1 is the issuance itself; A2 to A4 are the ordinary "
          "PTO-day steps the record assigns to others; A5 is a customer communication.  Each can be completed on "
          "or before 08/04/2025.", size=10)
make_table(doc, ["#", "Action", "Owner", "By", "Achievable before 08/04/2025?"],
           [(a, b, c, d, e) for (a, b, c, d, e) in ACTIONS],
           [0.30, 3.05, 1.45, 0.75, 1.45], size=8)

# ---- 7. What Corwyn must settle
heading(doc, "7.  WHAT CORWYN REALTY PARTNERS HAS TO SETTLE")
para(doc, "Nothing.  On the record at 07/14/2025 the applicant has no outstanding obligation that gates PTO: no "
          "information request is open, no invoice is unpaid, no notice has been served, the witness test supplied "
          "by its contractor and manufacturer passed in full, and the AHJ final approval is in hand.  Corwyn asked "
          "the Company on 07/10/2025 to confirm 08/04/2025 or say what stands in the way; the answer to give is "
          "that the date is confirmed.", size=10)
para(doc, "Three continuing customer obligations do bear on keeping the permission alive, and the PTO letter "
          "should say so: (i) keep the RTU station-service circuit PP-1 circuit 1, its 1.5 kVA UPS and the "
          "COM-RTU link in service (ISA Art. 7.2; TCS-02 Sec. 3.4); (ii) make no change to the Facility's "
          "equipment or settings without the Company's written consent (ISA Art. 8.7, and DPS-07 Sec. 5.5 makes "
          "the same point on the utility side); and (iii) give the SOC five business days' notice of any planned "
          "outage longer than one day (ISA Art. 8.6).", size=10)

# ---- 8. Reservations
heading(doc, "8.  RESERVATIONS AND RECORD NOTES")
res = [
 "The determination is made on the record cut off at 07/14/2025. If anything listed in section 3 or section 5 "
 "changes before 08/04/2025, this memorandum must be revisited before PTO issues.",
 "The CEL edition relied on by the checklist is CEL-2025-Q2 (published 04/30/2025, superseding CEL-2024-Q4). Its "
 "front matter schedules CEL-2025-Q3 for 07/31/2025. ENG-PRC-014 Sec. 4.1 requires the coordinator to confirm "
 "that no more recent edition has been published before the commissioning record closes, so step A3 exists. A "
 "successor edition cannot reverse this determination: the site was witness-tested rather than waived, and "
 "ENG-PRC-014 Sec. 3 corollary 5 treats a later delisting of a listed model as requiring the on-site witness "
 "test - which this site has already passed.",
 "The POI recloser settings, the protection coordination study behind them, the RTU and recloser installation, "
 "configuration and commissioning tests, the queue position and the system impact study are outside this file or "
 "under separate review. This memorandum records their recorded status only, does not re-review them, and does "
 "not speak for the groups that own them.",
 "Consistent with DIR-2025-0627 and RA-2025-07-01, this disposition is expressed to be tariff-defensible on the "
 "face of the file: every element of it cites the section, standard, procedure or instrument that supports it, "
 "and every cited item is in the interconnection file.",
 "Where a topic is a per-site protection determination by Distribution Protection Engineering - including the "
 "DER-side protection review recorded on the checklist as given on 06/18/2025, and the judgement whether a "
 "passive anti-islanding scheme is adequate for this feeder under DPS-07 Sec. 4.5 - this memorandum records the "
 "determination as made and does not re-make it. The performance that matters for PTO was measured at the witness "
 "test: export ceased in 0.39-0.46 s against a 2.0 s limit.",
 "If a witness test, waiver, CEL listing or AHJ approval had been missing, the answer would have been refusal "
 "rather than conditional PTO - ENG-PRC-014 Sec. 4.2 and TCS-02 Sec. 5 both exclude conditional, provisional or "
 "interim energisation. That is not the case here.",
]
for r_ in res:
    bullet(doc, r_, size=9.5)

# ---- 9. Records relied on
heading(doc, "9.  RECORDS RELIED ON")
seen = []
for k in F:
    if k in ("dir",):
        continue
    seen.append(F[k])
recs = [
 "Contracts/ISA-Corwyn-Office-Complex_Executed_Agreement.docx (and Executed Summary .pdf) - executed 09/12/2024",
 "Commissioning/PXA-2023-0629_Corwyn_Commissioning_Checklist.pdf - CX-CW-01 Rev 2, 07/14/2025",
 "Commissioning/PXA-2023-0629_Corwyn_Witness_Test_Record_WT-0629-01.pdf - Rev 0, 07/08/2025",
 "Commissioning/PXA-2023-0629_Corwyn_Vexlar_Certificate_of_Conformance.pdf - VX-CC-25-0522, 05/22/2025",
 "Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx - Inverters tab row 18; Front Matter; Notes and Cross-References",
 "Standards/Witness_Test_Waiver_Procedure.pdf - ENG-PRC-014 Rev 3, 04/30/2025",
 "Standards/TCS-02_Telemetry_Comms_Standard.pdf - Rev 1, effective 06/01/2021",
 "Standards/DPS-07_Rev2_Distribution_Protection_Standard.pdf - effective 09/15/2023",
 "Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf - effective 03/01/2024",
 "Standards/Tariff_Excerpt_S12_Interconnection.pdf - APUC Electric Tariff Vol. III Sec. 12",
 "Standards/Queue_Management_Withdrawal_Policy.docx - POL-QM-05 Rev 3",
 "Correspondence/2025-05-27_Wrenford_Electrical_Permit_WEP-25-0317.pdf and "
 "2025-07-02_Wrenford_Final_Approval_WEP-25-0317.pdf",
 "Correspondence/2025-07-10_Corwyn_PTO_Request.pdf - Corwyn Realty Partners, 07/10/2025",
 "Correspondence/2025-06-27_Backlog_Review_Directive.docx (DIR-2025-0627) and "
 "2025-07-01_RegAffairs_Tasking_Memo.docx (RA-2025-07-01)",
 "Equipment/PXA-2023-0629_Corwyn_Equipment_Schedule.xlsx - E-101 Rev C, 06/24/2025",
 "Equipment/PXA-2023-0629_Corwyn_Monitoring_and_Communications_Schedule.xlsx - E-401 Rev C, 06/24/2025",
 "Equipment/SOC_PTO_Hold_Log.xlsx - DER-EQP-SOC-PTOH, as of 07/14/2025",
 "Equipment/Completed_Sites_Awaiting_Equipment.xlsx - DER-EQP-COMPL Rev 3, 07/14/2025",
 "Equipment/2025-06_Supplier_Lead_Time_Report.xlsx - SCADA-EQP-2025-06",
 "Queue/2025-07-14_Active_Queue_Report.xlsx and Queue/2025-07-14_On_Hold_Queue_Report.xlsx",
 "Queue/Construction_WO_Payment_Ledger.xlsx - as of 07/14/2025",
 "Queue/Withdrawal_Notice_Log.xlsx - ICQ-WNL-STANDING Rev 2025.28",
 "Screening/Abnormality_Hold_List.xlsx and Screening/Standards_Conflict_Hold_List.xlsx - as of 07/14/2025",
 "Screening/Existing_DER_Register_Extract.xlsx - as of 07/14/2025",
 "Studies/SIS_Backlog_Status_2025-07.xlsx - DPG-SIS-BL-2025-07",
]
for r_ in recs:
    bullet(doc, r_, size=8.5)

# ---- 10. Determination line + signature
heading(doc, "10.  DETERMINATION")
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(10)
r = p.add_run("Permission to Operate for Corwyn Office Complex PV (PXA-2023-0629), feeder ALN-072, ")
r.font.size = Pt(10.5)
r = p.add_run("MAY ISSUE ON 08/04/2025")
r.bold = True
r.font.size = Pt(11)
r = p.add_run(".  No condition on the DER Program Office's record stands in the way.  The SOC should issue on "
              "08/04/2025 after taking its TCS-02 Sec. 5 live-telemetry confirmation on the day (step A2), with "
              "steps A1, A3 and A4 completed as scheduled.")
r.font.size = Pt(10.5)

para(doc, "Reviewed and approved for issuance - DER Program Office", size=10, bold=True, space_after=18)
para(doc, "______________________________________", size=10, space_after=1)
para(doc, "M. Halbrook, P.E.", size=10, bold=True, space_after=1)
para(doc, "Reviewing Engineer (P.E.), DER Program Office", size=9.5, space_after=1)
para(doc, "Alleniom DER Field Engineering (AFE-1042) - witness engineer of record on WT-0629-01", size=9, space_after=1)
para(doc, "Date: ______________________", size=10, space_after=14)
para(doc, "File: /DER_Program/Interconnection/PXA-2023-0629/PTO  ·  Copy to SOC PTO-Hold Log file and to "
          "Corwyn Realty Partners with the Permission to Operate.", size=8, italic=True)

doc.save(OUT)
print("wrote", OUT)
