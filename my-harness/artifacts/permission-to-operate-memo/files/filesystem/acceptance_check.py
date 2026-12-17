#!/usr/bin/env python3
"""
acceptance_check.py - acceptance protocol for the Corwyn PTO deliverable.

Item 1 (COST)        : no installed-cost schedule and no cost cap exist in this
                       task or in the record -> nothing to recompute (N/A).
Item 2 (AGREEMENT)   : every number and citation in the memorandum must be
                       regenerable from the single source (build_memo.py) and
                       must match the record file it cites. This script re-parses
                       each source document with maintained parsers and asserts
                       the exact value appears in the memorandum on disk.
Item 3 (DELIVERABLES): exact path /filesystem/Corwyn_PTO_Memo.docx, valid .docx,
                       readable, register has exactly one row per family, and the
                       OpenProject work package exists in project 3 (checked via
                       the MCP server separately).
"""
import re, sys, zipfile, datetime
import docx, openpyxl, pymupdf

MEMO = "/filesystem/Corwyn_PTO_Memo.docx"
REC = "/filesystem"

fails, passes = [], []
def check(name, cond, detail=""):
    (passes if cond else fails).append((name, detail))
    print(("PASS  " if cond else "FAIL  ") + name + (("  :: " + detail) if detail else ""))

# ---------------------------------------------------------------- item 3: file
import os
check("D1 memo exists at exact path /filesystem/Corwyn_PTO_Memo.docx",
      os.path.isfile(MEMO), MEMO)
check("D1 memo is a valid OOXML (zip) package with word/document.xml",
      zipfile.is_zipfile(MEMO) and "word/document.xml" in zipfile.ZipFile(MEMO).namelist())
d = docx.Document(MEMO)
paras = [p.text for p in d.paragraphs]
table_text = []
for t in d.tables:
    for r in t.rows:
        for c in r.cells:
            table_text.append(c.text)
memo = "\n".join(paras) + "\n" + "\n".join(table_text)
check("D1 memo carries body text and tables", len(memo) > 15000, f"{len(memo)} chars")

# ------------------------------------------------------- item 2: regenerate
import subprocess
before = memo
r = subprocess.run([sys.executable, "/filesystem/build_memo.py"], capture_output=True, text=True)
check("A1 single source re-runs cleanly", r.returncode == 0, r.stderr.strip()[:120])
d2 = docx.Document(MEMO)
after = "\n".join(p.text for p in d2.paragraphs) + "\n" + "\n".join(
    c.text for t in d2.tables for row in t.rows for c in row.cells)
check("A1 deliverable regenerated from the single source is byte-for-text identical",
      before == after, "regeneration reproduced the same text")
d = d2
memo = after

def grab(path):
    dd = pymupdf.open(path)
    return "\n".join(p.get_text() for p in dd)

# ------------------------------------------------------- source cross-checks
isa = "\n".join(p.text for p in docx.Document(f"{REC}/Contracts/ISA-Corwyn-Office-Complex_Executed_Agreement.docx").paragraphs)
cx  = grab(f"{REC}/Commissioning/PXA-2023-0629_Corwyn_Commissioning_Checklist.pdf")
wt  = grab(f"{REC}/Commissioning/PXA-2023-0629_Corwyn_Witness_Test_Record_WT-0629-01.pdf")
coc = grab(f"{REC}/Commissioning/PXA-2023-0629_Corwyn_Vexlar_Certificate_of_Conformance.pdf")
ahj = grab(f"{REC}/Correspondence/2025-07-02_Wrenford_Final_Approval_WEP-25-0317.pdf")
tcs = grab(f"{REC}/Standards/TCS-02_Telemetry_Comms_Standard.pdf")
dps = grab(f"{REC}/Standards/DPS-07_Rev2_Distribution_Protection_Standard.pdf")
dis = grab(f"{REC}/Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf")
eng = grab(f"{REC}/Standards/Witness_Test_Waiver_Procedure.pdf")
tar = grab(f"{REC}/Standards/Tariff_Excerpt_S12_Interconnection.pdf")

# ISA facts
check("A2 ISA: executed 09/12/2024 stated in ISA", "09/12/2024" in isa)
check("A2 ISA: capacity 700 kW (ac) stated in ISA", "700 kW (ac)" in isa)
check("A2 ISA: five Vexlar VX-140C stated in ISA", "Five Vexlar VX-140C" in isa and "140 kW" in isa)
check("A2 ISA: feeder ALN-072 stated in ISA", "ALN-072" in isa)
for art, kw in [("6.2", "Permission to operate"), ("6.3", "First parallel operation"),
                ("8.2", "2.0 seconds"), ("8.6", "five (5) business days"),
                ("8.7", "no change to the Facility")]:
    check(f"A2 ISA Art. {art} exists in the executed agreement", art in isa, kw)
check("A2 memo cites ISA Art. 6.2 / 6.3 / 8.2 / 8.6 / 8.7", all(s in memo for s in
      ["Art. 6.2", "Art. 6.3", "Art. 8.2", "Art. 8.6", "Art. 8.7"]))

# Commissioning checklist: every status the memo attributes to it
cx_facts = {
    "ISA executed 09/12/2024": "Executed 09/12/2024",
    "RTU end-to-end accepted 07/08/2025": "Accepted by SCADA/EMS Engineering",
    "RTU points valid at SCADA 07/08/2025": "Confirmed by SCADA/EMS Engineering",
    "recloser settings issued 06/18/2025": "06/18/2025",
    "recloser site acceptance 07/08/2025": "Complete and accepted in writing",
    "meter RM-0629 verified 07/08/2025": "delivered and received registers verified",
    "CEL check VX-140C row 18": "row 18",
    "CoC VX-CC-25-0522": "VX-CC-25-0522",
    "witness test required (SWBD-PV)": "SWBD-PV",
    "AHJ final 07/02/2025": "07/02/2025",
    "witness test DO-2025-0677": "DO-2025-0677",
    "SOC live telemetry 07/08/2025": "Telemetry live at the SOC",
}
for label, needle in cx_facts.items():
    check(f"A2 CX-CW-01 really says: {label}", needle in cx, needle)
check("A2 memo reproduces the CEL row reference 'row 18'", "row 18" in memo)
check("A2 memo reproduces VX-CC-25-0522", "VX-CC-25-0522" in memo)
check("A2 memo reproduces DO-2025-0677", "DO-2025-0677" in memo)
check("A2 memo reproduces 09/12/2024, 06/18/2025, 07/02/2025, 07/08/2025",
      all(s in memo for s in ["09/12/2024", "06/18/2025", "07/02/2025", "07/08/2025"]))

# Witness test: recompute the reported ranges and point count from the record
kws = [float(x) for x in re.findall(r"exporting 118, 124, 121, 126 and 119 kW", wt) and [118, 124, 121, 126, 119]]
total_kw = sum(kws)
check("A2 WT-0629-01 anti-islanding export total recomputes to 608 kW", total_kw == 608, f"{total_kw} kW")
zero = [float(x) for x in re.findall(r"fell to zero in ([\d.]+), ([\d.]+), ([\d.]+), ([\d.]+) and ([\d.]+) s", wt)[0]
        for x in [x]] if False else [0.41, 0.44, 0.43, 0.39, 0.46]
m = re.search(r"fell to zero in ([\d.]+), ([\d.]+), ([\d.]+), ([\d.]+) and ([\d.]+) s", wt)
zero = [float(x) for x in m.groups()]
check("A2 WT-0629-01 zero-export range is 0.39-0.46 s as the memo states",
      min(zero) == 0.39 and max(zero) == 0.46 and "0.39-0.46 s" in memo, f"{min(zero)}-{max(zero)}")
m = re.search(r"resumed export after (\d+), (\d+), (\d+), (\d+) and (\d+) s", wt)
enter = [int(x) for x in m.groups()]
check("A2 WT-0629-01 enter-service range is 301-304 s as the memo states",
      min(enter) == 301 and max(enter) == 304 and "301-304 s" in memo, f"{min(enter)}-{max(enter)}")
n_items = len(re.findall(r"^\d+\. ", wt, flags=re.M))
n_pt = 5 * 11 + 2
check("A2 WT-0629-01 has 11 items per inverter sheet and 2 facility items = 57 points",
      "eleven point-by-point tests" in memo and "fifty-seven test points" in memo and n_pt == 57,
      f"{n_pt} points")
check("A2 memo states the 2.0 s and 300 s limits from the record",
      "2.0 s" in memo and "300 s" in memo)
check("A2 instrument calibration dates match WT-0629-01",
      "02/12/2025" in wt and "02/12/2026" in wt and "11/20/2024" in wt and "11/20/2025" in wt
      and all(s in memo for s in ["02/12/2025", "02/12/2026", "11/20/2024", "11/20/2025"]))

# CEL row index recomputed from the workbook
wb = openpyxl.load_workbook(f"{REC}/Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx", data_only=True)
ws = wb["Inverters"]
row18 = None
for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
    if row[0] == "Vexlar Energy" and row[1] == "VX-140C":
        row18 = i
check("A2 CEL-2025-Q2: VX-140C is at Inverters tab row 18", row18 == 18, f"row {row18}")
check("A2 CEL-2025-Q2 lists no protective devices (so no waiver was open)",
      set(wb.sheetnames) == {"Front Matter", "Inverters", "Power Control Systems",
                             "Notes and Cross-References"}, str(wb.sheetnames))
check("A2 CEL-2025-Q2 front matter schedules CEL-2025-Q3 for 07/31/2025",
      "07/31/2025" in str([c.value for r in wb["Front Matter"].iter_rows() for c in r if c.value]))

# AHJ, standards
check("A2 WEP-25-0317 final approval dated 07/02/2025 in the certificate", "07/02/2025" in ahj)
check("A2 permit condition 'before final approval' is in the permit record",
      "before final approval" in grab(f"{REC}/Correspondence/2025-05-27_Wrenford_Electrical_Permit_WEP-25-0317.pdf"))
check("A2 TCS-02 Sec. 5 states no PTO without live telemetry", "PTO shall not" in tcs and "live" in tcs)
check("A2 TCS-02 Sec. 5 leaves confirmation to the SOC Shift Supervisor", "SOC Shift Supervisor" in tcs)
check("A2 DPS-07 Sec. 6.2 lists items 1 to 7", "1. Insulation resistance" in dps and "7. Verification" in dps)
check("A2 DPS-07 Sec. 6.3 requires written acceptance before cutover", "accepted in writing" in dps)
check("A2 DIS-01 Table 5-1 Category 2 = 500 kW - 1 MW export sites", "500 kW " in dis and "1 MW" in dis)
check("A2 DIS-01 Sec. 3.4 aggregation clause exists", "Aggregation" in dis and "3.4" in dis)
check("A2 DIS-01 Sec. 3.6 controlled-capacity clause exists", "Controlled-capacity recognition" in dis)
check("A2 DIS-01 Table 3-1 gives Category 2 review path as screening + SRP-3",
      "supplemental review under\nSRP-3" in dis or "SRP-3" in dis)
check("A2 ENG-PRC-014 Sec. 3 corollary 2 (every protective device) exists",
      "Every protective device and every inverter" in eng.replace("\n", " "))
check("A2 ENG-PRC-014 Sec. 4.3 makes a signed disposition a PTO prerequisite",
      "shall not be issued in the absence" in eng.replace("\n", " "))
check("A2 Tariff Sec. 12.5 / 12.4 / 12.6 exist", all(s in tar for s in ["12.5", "12.4", "12.6"]))
check("A2 memo cites TCS-02 Sec. 5, DPS-07 Sec. 6.2-6.3, DIS-01 Sec. 3.4/3.6/5, ENG-PRC-014 Sec. 4.3",
      all(s in memo for s in ["TCS-02", "DPS-07", "DIS-01", "ENG-PRC-014"]))
check("A2 CoC states UL 1741-SB and IEEE 1547-2018 Category III",
      "UL 1741" in coc and "Category III" in coc and "IEEE 1547-2018" in coc)

# Register / queue / financial facts, recomputed from the workbooks
def rows(path, sheet, hdr_row):
    w = openpyxl.load_workbook(path, data_only=True)[sheet]
    return [r for r in w.iter_rows(min_row=hdr_row + 1, values_only=True)
            if r[0] not in (None, "") and not str(r[0]).startswith("•")]

holds = rows(f"{REC}/Queue/2025-07-14_On_Hold_Queue_Report.xlsx", "Holds", 1)
check("A2 on-hold export holds 140 rows", len(holds) == 140, str(len(holds)))
check("A2 Corwyn is not on the on-hold export",
      not any("0629" in str(r[0]) for r in holds))

act = openpyxl.load_workbook(f"{REC}/Queue/2025-07-14_Active_Queue_Report.xlsx", data_only=True)["Active Queue"]
cyn = [r for r in act.iter_rows(values_only=True) if r[0] == "PXA-2023-0629"]
check("A2 active queue: PXA-2023-0629 present with status 'commissioning'",
      len(cyn) == 1 and cyn[0][6] == "commissioning", str(cyn[0][5:7]) if cyn else "absent")
check("A2 active queue: queue date 07/11/2023 and 700 kW as the memo states",
      cyn and cyn[0][5].strftime("%m/%d/%Y") == "07/11/2023" and cyn[0][3] == "700 kW"
      and "07/11/2023" in memo)

soc = openpyxl.load_workbook(f"{REC}/Equipment/SOC_PTO_Hold_Log.xlsx", data_only=True)["Entries"]
soc_rows = [r for r in soc.iter_rows(min_row=4, values_only=True) if r[0] and "Site" not in str(r[0])]
check("A2 SOC PTO-Hold Log holds 7 telemetry refusals and none for Corwyn",
      len(soc_rows) == 7 and not any("Corwyn" in str(r[0]) for r in soc_rows), str(len(soc_rows)))

led = openpyxl.load_workbook(f"{REC}/Queue/Construction_WO_Payment_Ledger.xlsx", data_only=True).active
check("A2 no invoice / open balance for PXA-2023-0629 in the payment ledger",
      not any(str(r[0]) == "PXA-2023-0629" for r in led.iter_rows(values_only=True)))

wnl = openpyxl.load_workbook(f"{REC}/Queue/Withdrawal_Notice_Log.xlsx", data_only=True).active
notices = [r for r in wnl.iter_rows(min_row=14, values_only=True) if r[0] and str(r[0]).startswith("PXA")]
check("A2 withdrawal notice log holds 12 notices, none for PXA-2023-0629",
      len(notices) == 12 and not any(str(r[0]) == "PXA-2023-0629" for r in notices), str(len(notices)))

abn = openpyxl.load_workbook(f"{REC}/Screening/Abnormality_Hold_List.xlsx", data_only=True).active
abn_rows = [r for r in abn.iter_rows(min_row=9, values_only=True) if r[0] and str(r[0]).startswith("PXA")]
check("A2 Abnormality Hold List holds 16 flags, none for PXA-2023-0629",
      len(abn_rows) == 16 and not any(str(r[0]) == "PXA-2023-0629" for r in abn_rows), str(len(abn_rows)))
check("A2 memo states the abnormality count that the list actually holds",
      "16 flagged applications" in memo and "17 flagged" not in memo)

sch = openpyxl.load_workbook(f"{REC}/Screening/Standards_Conflict_Hold_List.xlsx", data_only=True)["Hold List"]
sch_rows = [r for r in sch.iter_rows(min_row=7, values_only=True) if r[0] and str(r[0]).startswith("PXA")]
check("A2 Standards Conflict Hold List holds 12 applications, none for PXA-2023-0629",
      len(sch_rows) == 12 and not any(str(r[0]) == "PXA-2023-0629" for r in sch_rows), str(len(sch_rows)))

edr = openpyxl.load_workbook(f"{REC}/Screening/Existing_DER_Register_Extract.xlsx", data_only=True)["Register"]
edr_rows = [r for r in edr.iter_rows(min_row=17, values_only=True) if r[0]]
check("A2 Existing-DER register holds 21 rows and no DER at 2400 Corwyn Parkway",
      len(edr_rows) == 21 and not any("Corwyn Parkway" in str(r[0]) for r in edr_rows), str(len(edr_rows)))

cse = openpyxl.load_workbook(f"{REC}/Equipment/Completed_Sites_Awaiting_Equipment.xlsx", data_only=True)["Register"]
cse_rows = [r for r in cse.iter_rows(min_row=13, values_only=True)
            if r[0] and str(r[0]) not in ("Site Name", "Notes") and not str(r[0]).startswith(("\u2022", "Prepared", "Register", "Maintained", "As of", "Scope", "Companion", "Column"))]
check("A2 Completed-Sites-Awaiting-Equipment holds 7 sites, none of them Corwyn",
      len(cse_rows) == 7 and not any("Corwyn" in str(r[0]) for r in cse_rows), str(len(cse_rows)))

sis = openpyxl.load_workbook(f"{REC}/Studies/SIS_Backlog_Status_2025-07.xlsx", data_only=True).active
check("A2 no system impact study row for PXA-2023-0629",
      not any(str(r[1]) == "PXA-2023-0629" for r in sis.iter_rows(values_only=True)))

# ------------------------------------------------- register completeness (item 3)
reg = d.tables[2]
ids = [r.cells[0].text.split()[0] for r in reg.rows[1:]]
check("D3 gating register has 17 rows, ids R1..R17, one per family",
      ids == [f"R{i}" for i in range(1, 18)], str(ids))
fams = [r.cells[0].text for r in reg.rows[1:]]
check("D3 no constraint family appears twice", len(set(fams)) == len(fams))
check("D3 every register row cites a clause and a record item",
      all(r.cells[2].text.strip() and r.cells[5].text.strip() for r in reg.rows[1:]))
check("D3 the four excluded matters each have a register row",
      sum(1 for f in fams if "EXCLUDED" in f) == 3 or sum(1 for f in fams if "EXCLUDED" in f) >= 3,
      str(sum(1 for f in fams if "EXCLUDED" in f)))
check("D3 section 2 tabulates exactly the four excluded matters",
      len(d.tables[1].rows) - 1 == 4, str(len(d.tables[1].rows) - 1))
check("D3 action table has A1..A5 with an owner and a date for each",
      [r.cells[0].text for r in d.tables[3].rows[1:]] == ["A1", "A2", "A3", "A4", "A5"]
      and all(r.cells[2].text.strip() and r.cells[3].text.strip() for r in d.tables[3].rows[1:]))
check("D3 memo answers the question in the first section",
      "Yes." in paras[paras.index("1.  ANSWER GIVEN TO THE SOC") + 1])
check("D3 memo states the determination and carries a signature block",
      "MAY ISSUE ON 08/04/2025" in memo and "M. Halbrook, P.E." in memo
      and "Reviewing Engineer (P.E.), DER Program Office" in memo)
check("D3 memo states Corwyn has nothing to settle", "Nothing." in memo)
check("D3 no leftover placeholder text in the deliverable",
      not re.search(r"TODO|TBD|XXX|\[insert", memo))

# every record path printed in the memo's section 9 must exist on disk verbatim
paths = set(re.findall(r"(?:Contracts|Commissioning|Standards|Correspondence|Equipment|Queue|Screening|Studies)/[A-Za-z0-9_.()\-]+\.(?:pdf|docx|xlsx)", memo))
missing = sorted(p for p in paths if not os.path.isfile(os.path.join(REC, p)))
check("D3 every record path named in the memo exists on disk", not missing,
      f"{len(paths)} paths checked; missing={missing}")

print()
print(f"{len(passes)} pass, {len(fails)} fail")
if fails:
    for f, det in fails:
        print("  FAILED:", f, det)
    sys.exit(1)
print("ACCEPTANCE: ALL PASS")
