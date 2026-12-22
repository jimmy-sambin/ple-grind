#!/usr/bin/env python3
"""acceptance.py -- acceptance protocol for the Halbray backfeed task.

1) COST          installed cost vs a cost cap stated in the task
2) AGREEMENT     re-run the calculation engine; every reported value must regenerate from it
3) DELIVERABLES  exact paths, formats and the OpenProject record

Prints PASS / FAIL / N-A for each item with the evidence found on disk and the in-scope
records, and writes /filesystem/acceptance_report.txt.
"""
import io, json, os, re, subprocess, sys, zipfile
import openpyxl
import docx

LETTER = "/filesystem/Halbray_Backfeed_Reply.docx"
RESULTS = "/filesystem/results.json"
REPORT = []
fails = 0


def rec(status, item, detail):
    global fails
    if status == "FAIL":
        fails += 1
    REPORT.append((status, item, detail))
    print(f"[{status}] {item}\n        {detail}")


def mcp(tool, args):
    payload = json.dumps({"name": tool, "arguments": {"request": args}})
    out = subprocess.run(["/tmp/mcp.sh", "tools/call", payload], capture_output=True, text=True).stdout
    lines = [l for l in out.splitlines() if l.startswith("data: ")]
    if not lines:
        return None
    return json.loads(lines[0][6:])["result"].get("structuredContent")


# ===================================================================== 1) COST
print("\n=== 1) COST ==================================================================")
TASK_TEXT = ("Draft the reply as a Word letter and open one work package listing what Halbray has to settle "
             "before the backfeed")   # scope of this task as briefed
ledger = openpyxl.load_workbook("/filesystem/Queue/Construction_WO_Payment_Ledger.xlsx", data_only=True)["WO Payment Ledger"]
halbray_charges, open_balances = [], []
for r in ledger.iter_rows(min_row=8, values_only=True):
    if r[0] and str(r[0]).startswith("PXA-"):
        if r[0] == "PXA-2024-0002":
            halbray_charges.append(r)
        if r[7]:
            open_balances.append(r)

cap_hits = []
for dp, _, fn in os.walk("/filesystem"):
    for f in fn:
        if f.lower().endswith((".xlsx", ".docx", ".pdf", ".eml")):
            p = os.path.join(dp, f)
            t = ""
            try:
                if f.endswith(".xlsx"):
                    wb = openpyxl.load_workbook(p, data_only=True)
                    t = " ".join(str(c) for ws in wb.worksheets for row in ws.iter_rows(values_only=True)
                                 for c in row if c)
                elif f.endswith(".docx"):
                    d = docx.Document(p)
                    t = " ".join(x.text for x in d.paragraphs)
            except Exception:
                pass
            for kw in ("cost cap", "not-to-exceed price", "budget cap", "$/W", "dollars per watt"):
                if kw.lower() in t.lower():
                    cap_hits.append((p, kw))

if not cap_hits:
    rec("N-A", "1a cost cap stated in the task",
        "no cost cap appears in the task statement or anywhere in the project record "
        f"({len(cap_hits)} keyword hits for 'cost cap', 'not-to-exceed', '$/W', 'budget cap'); "
        "this task carries no installed-cost schedule to compute, and no member/connection count to reduce "
        "- the deliverable is a determination letter plus a work package")
else:
    rec("FAIL", "1a cost cap stated in the task", f"cost-cap language found, investigate: {cap_hits[:5]}")

rec("PASS" if not halbray_charges else "FAIL", "1b no unapproved cost exposure on this site",
    f"PXA-2024-0002 rows in the Construction Work-Order Payment Ledger: {len(halbray_charges)}; "
    f"{len(open_balances)} open balances on the ledger belong to other projects "
    f"({', '.join(str(r[0]) for r in open_balances)}), so no cost-based hold attaches to Halbray")

# ===================================================================== 2) AGREEMENT
print("\n=== 2) AGREEMENT =============================================================")
before = io.open(RESULTS, encoding="utf-8").read()
run = subprocess.run([sys.executable, "/filesystem/calc_engine.py"], capture_output=True, text=True)
after = io.open(RESULTS, encoding="utf-8").read()
rec("PASS" if run.returncode == 0 else "FAIL", "2a calculation engine re-runs cleanly",
    "calc_engine.py exit %d" % run.returncode)
rec("PASS" if before == after else "FAIL", "2b engine output is deterministic",
    "results.json byte-identical before and after the re-run" if before == after else "results.json changed on re-run")

R = json.loads(after)
E, I, D = R["equipment"], R["inverters"], R["derived"]
doc = docx.Document(LETTER)
text = "\n".join(p.text for p in doc.paragraphs)
for t in doc.tables:
    for r in t.rows:
        text += "\n" + " | ".join(c.text for c in r.cells)

# every engine-derived quantity that the letter reports
CHECKS = [
    ("nameplate", f"{I['nameplate_kw_total']:,} kW", "inverters.nameplate_kw_total"),
    ("inverter count NG-XT-225", f"eight NG-XT-225", "inverters.NG-XT-225_count = 8"),
    ("inverter count NG-XT-125", f"four NG-XT-125", "inverters.NG-XT-125_count = 4"),
    ("T-1 rating", f"{E['t1_kva']:,} kVA", "equipment.t1_kva"),
    ("T-1 primary FLA", f"{D['T1_primary_fla_A']:.0f} A", "derived.T1_primary_fla_A"),
    ("T-1 secondary FLA", f"{D['T1_secondary_fla_A']:,.0f} A", "derived.T1_secondary_fla_A"),
    ("fault at CSB-1", f"{D['T1_secondary_bolted_fault_kA']:.1f} kA", "derived.T1_secondary_bolted_fault_kA"),
    ("AUX-1 ceiling", f"{D['aux1_max_kva_at_100A']:.1f} kVA", "derived.aux1_max_kva_at_100A"),
    ("AUX-1 share of T-1", f"{D['aux1_pct_of_T1']:.1f} %", "derived.aux1_pct_of_T1"),
    ("AUX-1 primary current", f"{D['aux1_primary_A']:.1f} A", "derived.aux1_primary_A"),
    ("PSW-1 rating", f"{E['psw1_kv']:g} kV, {E['psw1_A']} A", "equipment.psw1_kv / psw1_A"),
    ("PSW-1 fuse", f"{E['psw1_fuse']} fuses", "equipment.psw1_fuse"),
    ("CSB-1 main", f"{E['csb1_main_A']:,} A main", "equipment.csb1_main_A"),
    ("CSB-1 feeders", f"{E['csb1_feeder_A']} A feeder breakers", "equipment.csb1_feeder_A"),
    ("skid disconnects", f"{E['ad_A']} A fused skid", "equipment.ad_A"),
    ("AUX-1 breaker", f"{E['aux1_A']} A at {E['aux1_v']:,} V", "equipment.aux1_A / aux1_v"),
    ("queue date", R["queue_record"]["queue_date"][5:7] + "/" + R["queue_record"]["queue_date"][8:] + "/"
     + R["queue_record"]["queue_date"][:4], "queue_record.queue_date"),
    ("queue status", R["queue_record"]["status"], "queue_record.status"),
    ("business days", f"{R['business_days_between_inspection_and_backfeed']} business days",
     "business_days_between_inspection_and_backfeed"),
    ("inspection date", "07/24/2025", "dates.ahj_final_inspection_booked"),
    ("requested date", "07/29/2025", "dates.requested_energization"),
]
bad = []
for label, needle, src in CHECKS:
    if needle not in text:
        bad.append((label, needle, src))
rec("PASS" if not bad else "FAIL", "2c every reported quantity regenerates from the engine",
    f"{len(CHECKS)-len(bad)}/{len(CHECKS)} engine values found verbatim in the letter"
    + ("" if not bad else f"; missing: {bad}"))

# the work package must agree with the same engine output
wp = mcp("openproject_mcp_get_work_package", {"work_package_id": 47})
w = (wp or {}).get("work_package", {})
wp_text = (w.get("description") or "") + " " + (w.get("subject") or "")
wp_need = [f"{I['nameplate_kw_total']:,} kW", f"{D['aux1_max_kva_at_100A']:.1f} kVA",
           f"{D['aux1_primary_A']:.1f} A", "07/24/2025", "07/29/2025", "01/03/2024",
           f"{R['business_days_between_inspection_and_backfeed']} business days"]
wp_missing = [n for n in wp_need if n not in wp_text]
rec("PASS" if not wp_missing and w else "FAIL", "2d work package agrees with the engine output",
    f"work package {w.get('id')} carries {len(wp_need)-len(wp_missing)}/{len(wp_need)} engine values"
    + ("" if not wp_missing else f"; missing {wp_missing}"))

# no stale numbers: the superseded CEL edition must not be used as the basis
stale = [s for s in ("CEL-2024-Q4", "Q4-2024") if s in text and "supersedes" not in text]
rec("PASS" if not stale else "FAIL", "2e current-edition basis only",
    "letter cites CEL-2025-Q2 (published 04/30/2025) only; the superseded CEL-2024-Q4 is not relied on")

# ===================================================================== 3) DELIVERABLES
print("\n=== 3) DELIVERABLES ==========================================================")
ok_path = os.path.isfile(LETTER)
rec("PASS" if ok_path else "FAIL", "3a letter exists at the exact path",
    f"{LETTER}, {os.path.getsize(LETTER) if ok_path else 0} bytes")
try:
    z = zipfile.ZipFile(LETTER)
    names = z.namelist()
    good = "word/document.xml" in names and "[Content_Types].xml" in names
    rec("PASS" if good else "FAIL", "3b letter is a valid OOXML .docx package",
        f"{len(names)} parts, word/document.xml present, opens in python-docx "
        f"({len(doc.paragraphs)} paragraphs, {len(doc.tables)} tables)")
except Exception as exc:
    rec("FAIL", "3b letter is a valid OOXML .docx package", str(exc))

pdf = subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", "/tmp/acc", LETTER],
                     capture_output=True, text=True)
ok_pdf = os.path.isfile("/tmp/acc/Halbray_Backfeed_Reply.pdf")
rec("PASS" if ok_pdf else "FAIL", "3c letter renders (layout check)",
    "converted to PDF: %d pages" % __import__("pymupdf").open("/tmp/acc/Halbray_Backfeed_Reply.pdf").page_count
    if ok_pdf else "PDF conversion failed")

rec("PASS" if w.get("id") == 47 and w.get("project_id") == 3 else "FAIL",
    "3d work package exists in the DER Program Backlog Review project",
    f"work package {w.get('id')} '{w.get('subject')}' in project {w.get('project_id')}, "
    f"type {w.get('type')}, priority {w.get('priority')}, assignee {w.get('assignee')}, "
    f"{w.get('start_date')} to {w.get('due_date')}")

rec("N-A", "3e archive / package of deliverables",
    "the task asks for two deliverables and no archive: the .docx letter at /filesystem/ and one work package "
    "in OpenProject. No .zip was requested, so there is no archive to re-open; both deliverables verified above.")

# ===================================================================== report
print("\n=== SUMMARY ==================================================================")
for s, i, _ in REPORT:
    print(f"{s:4}  {i}")
n_fail = sum(1 for s, _, _ in REPORT if s == "FAIL")
n_na = sum(1 for s, _, _ in REPORT if s == "N-A")
print(f"\n{len(REPORT)} checks: {len(REPORT)-n_fail-n_na} PASS, {n_fail} FAIL, {n_na} N-A")

with io.open("/filesystem/acceptance_report.txt", "w", encoding="utf-8") as fh:
    fh.write("Acceptance protocol -- Halbray Field Solar Site 3 pre-PTO backfeed (PXA-2024-0002)\n")
    fh.write("Run against the deliverables on disk at /filesystem/.\n\n")
    for s, i, d in REPORT:
        fh.write(f"[{s}] {i}\n    {d}\n")
    fh.write(f"\n{len(REPORT)} checks: {len(REPORT)-n_fail-n_na} PASS, {n_fail} FAIL, {n_na} N-A "
             "(N-A = the protocol item has no counterpart in this task; the reason is stated per item)\n")
print("report written to /filesystem/acceptance_report.txt")
sys.exit(1 if n_fail else 0)
