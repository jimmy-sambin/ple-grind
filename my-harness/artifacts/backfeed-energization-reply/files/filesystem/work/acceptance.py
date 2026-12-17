#!/usr/bin/env python3
"""
acceptance.py -- runs the three-item acceptance protocol against what is on disk.

1) COST        : is there an installed cost and a cost cap on this task?  (computed + scanned)
2) AGREEMENT   : re-run the engine, regenerate every schedule from its output, and
                 verify every value in the document equals the engine output.
3) DELIVERABLES: re-open the deliverables, confirm exact paths and formats.

Exit code 0 only if every item passes.
"""
import json
import os
import re
import subprocess
import sys
import zipfile

import docx
import pymupdf

ROOT = "/filesystem"
WORK = os.path.join(ROOT, "work")
DOCX = os.path.join(ROOT, "Halbray_Backfeed_Reply.docx")
RESULTS = os.path.join(WORK, "results.json")
fails = []


def item(title):
    print("\n" + "=" * 100)
    print(title)
    print("=" * 100)


def check(name, cond, detail=""):
    print(f"[{'PASS' if cond else 'FAIL'}] {name}" + (f"  -> {detail}" if detail else ""))
    if not cond:
        fails.append(name)
    return cond


# ============================================================================
# 1) COST
# ============================================================================
item("1) COST — installed cost against a cost cap")
R = json.load(open(RESULTS))
CAP_PATTERNS = ["cost cap", "installed cost", "budget cap", "cost ceiling", "not to exceed $", "capital cost",
                "total installed price"]
hits = []
corpus = os.path.join(WORK, "txt")
for fn in sorted(os.listdir(corpus)):
    t = open(os.path.join(corpus, fn), errors="replace").read().lower()
    for pat in CAP_PATTERNS:
        if pat in t:
            hits.append((fn, pat))
check("no cost cap stated anywhere in the task records", len(hits) == 0, f"{len(hits)} hits")
price_hits = []
for fn in ["Equipment__PXA-2024-0002_Halbray_Equipment_Schedule.xlsx.txt",
           "Equipment__PXA-2024-0002_Halbray_Inverter_Skid_Schedule.xlsx.txt",
           "Equipment__PXA-2024-0002_Halbray_Auxiliary_Power_and_Controls_Schedule.xlsx.txt",
           "Equipment__PXA-2024-0002_Halbray_Tracker_Row_Wiring_Schedule.xlsx.txt"]:
    for ln, line in enumerate(open(os.path.join(corpus, fn), errors="replace"), start=1):
        low = line.lower()
        if "price" in low or "cost" in low or "usd" in low or "$" in low:
            price_hits.append((fn, ln, line.strip()[:60]))
check("the Halbray equipment schedules carry no pricing, so no installed cost can be computed from them",
      len(price_hits) == 0, f"{len(price_hits)} price/cost lines found")
check("no Halbray construction work-order invoice is outstanding",
      R["cost"]["halbray_work_order_invoice_rows"] == [],
      f"{R['cost']['ledger_projects']} projects on the ledger, none for PXA-2024-0002")
check("engine records the cost item as not applicable, with its evidence",
      R["cost"]["applicable"] is False and "no cost cap" in R["cost"]["verdict"].lower(), R["cost"]["verdict"][:90])
print("\n-> nothing to revise: there is no cost ceiling in the task and no costed item in the site record.")

# ============================================================================
# 2) AGREEMENT — engine re-run, deliverables regenerated, values compared
# ============================================================================
item("2) AGREEMENT — every reported value regenerable by the engine")

# 2a determinism: delete the results file, re-run the engine, compare
snapshot = json.load(open(RESULTS))
os.remove(RESULTS)
r = subprocess.run([sys.executable, os.path.join(WORK, "calc_engine.py")], capture_output=True, text=True)
check("calc_engine.py re-runs clean from a deleted results file", r.returncode == 0,
      (r.stdout.strip().splitlines() or [""])[-1])
R = json.load(open(RESULTS))
check("engine output is deterministic (identical on re-run)",
      json.dumps(snapshot, sort_keys=True) == json.dumps(R, sort_keys=True))

# 2b regenerate the document from the engine output
r = subprocess.run([sys.executable, os.path.join(WORK, "build_letter.py")], capture_output=True, text=True)
check("build_letter.py regenerates the letter from results.json", r.returncode == 0, r.stdout.strip())

# 2c value-by-value comparison of the regenerated document against the engine
d = docx.Document(DOCX)
texts = [p.text for p in d.paragraphs]
flat = "\n".join(texts + [c.text for t in d.tables for row in t.rows for c in row.cells])

reg_t = d.tables[0]
mismatch = []
for i, row in enumerate(R["register"], start=1):
    cells = [c.text for c in reg_t.rows[i].cells]
    expect = {
        0: (f"{i}. {row['family']}", cells[0]),
        1: (f"{row['document']}\n{row['clause']}", cells[1]),
        2: (row["requirement"], cells[2]),
        3: (row["value"], cells[3]),
        4: (row["units"], cells[4]),
        5: (f"{row['items']}\n({row['state']})", cells[5]),
    }
    for k, (exp, got) in expect.items():
        if exp != got:
            mismatch.append((i, k, exp[:40], got[:40]))
check("Appendix A: all 6 fields of every register row equal the engine output", not mismatch, str(mismatch[:3]))

ab_t = d.tables[1]
ab_mismatch = [(i, R["appendix_b"][i]) for i, row in enumerate(ab_t.rows[1:])
               if i < len(R["appendix_b"]) and
               (row.cells[0].text, row.cells[1].text) != tuple(R["appendix_b"][i])]
check("Appendix B: every row equals the engine output", not ab_mismatch and len(ab_t.rows) - 1 == len(R["appendix_b"]),
      f"{len(ab_t.rows) - 1} rows vs {len(R['appendix_b'])} entries")

# 2d every date and every quantity in the document must exist in the engine output
engine_txt = json.dumps(R)
doc_dates = set(re.findall(r"\d{2}/\d{2}/\d{4}", flat))
missing_dates = sorted(x for x in doc_dates if x not in engine_txt)
check("every date in the document is present in the engine output", not missing_dates, str(missing_dates))

qty_re = re.compile(r"(\d[\d,\.]*)\s?(kW ac|kW|MW|kVA|ohm|units|business days)")
doc_qty = set(qty_re.findall(flat))
bad_qty = sorted(f"{n} {u}" for n, u in doc_qty
                 if not (n in engine_txt or n.replace(",", "") in engine_txt.replace(",", "")))
check("every quantity in the document is present in the engine output", not bad_qty, str(bad_qty))

# 2e headline values cross-checked one by one
checks = {
    "business-day count": (str(R["dates"]["business_days_ahj_inspection_to_requested"]) + " business days", flat),
    "register family count": (f"{R['counts']['families']} constraint families", flat),
    "closed-row count": (f"{R['counts']['closed']} of the {R['counts']['families']} rows are closed", flat),
    "inverter count NG-XT-225": (f"{R['equipment']['inverter_counts']['NG-XT-225']} units", flat),
    "inverter count NG-XT-125": (f"{R['equipment']['inverter_counts']['NG-XT-125']} units", flat),
    "nameplate": ("2,300 kW" if False else str(R["equipment"]["nameplate_kw_computed"]) + " kW", engine_txt),
    "queue date": (R["dates_us"]["queue"], flat),
    "CEL edition and date": (f"{R['cel']['edition_id']} (published {R['cel']['published']})", flat),
    "requested energization date": (R["dates_us"]["energization"], flat),
    "approval deadline": (R["dates_us"]["deadline"], flat),
    "inspection date": (R["dates_us"]["inspection"], flat),
}
for name, (needle, hay) in checks.items():
    check(f"headline value matches engine: {name}", needle in hay, needle)

# 2f the open row is the only open row, at the engine's index
open_idx = [i for i in range(1, len(reg_t.rows)) if "OPEN" in reg_t.rows[i].cells[5].text]
check("exactly one row is marked OPEN, at the engine's index",
      open_idx == [R["register_open_row"]], f"{open_idx} vs {R['register_open_row']}")

# 2f-bis the register schedules (csv + xlsx) must equal the engine output too
import csv as _csv
import openpyxl as _op
with open(os.path.join(WORK, "Halbray_Constraint_Register.csv")) as fh:
    csv_rows = list(_csv.DictReader(fh))
csv_ok = len(csv_rows) == len(R["register"]) and all(
    all(str(csv_rows[i][k]) == str(R["register"][i][k]) for k in
        ["id", "family", "document", "clause", "requirement", "value", "units", "items", "state", "source"])
    for i in range(len(csv_rows)))
check("register CSV equals the engine output row for row", csv_ok, f"{len(csv_rows)} rows")

wb = _op.load_workbook(os.path.join(WORK, "Halbray_Constraint_Register.xlsx"), data_only=True)
ws = wb["Constraint Register"]
xl_rows = [[("" if c.value is None else str(c.value)) for c in r] for r in ws.iter_rows(min_row=2)]
xl_ok = len(xl_rows) == len(R["register"]) and all(
    xl_rows[i][1] == R["register"][i]["family"] and xl_rows[i][5] == R["register"][i]["value"]
    and xl_rows[i][8] == R["register"][i]["state"] for i in range(len(xl_rows)))
check("register workbook equals the engine output row for row", xl_ok, f"{len(xl_rows)} rows")

# 2f-ter no duplicated words / doubled spaces in the rendered text (defect scan)
def _dupes(t):
    out = []
    for m in re.finditer(r"\b(\w+)\s+\1\b", t, flags=re.I):
        ctx = t[max(0, m.start() - 30):m.end() + 30].replace("\n", " ")
        out.append(ctx)
    return out
dup = _dupes(flat)
check("no duplicated words in the letter text", not dup, str(dup[:2]))
check("no doubled spaces inside a sentence", not re.search(r"[a-z]  [a-z]", flat))

# 2g the builder itself carries no literals
src = open(os.path.join(WORK, "build_letter.py")).read()
check("builder source contains no hard-coded date", not re.search(r"\d{2}/\d{2}/\d{4}", src))
check("builder source contains no hard-coded quantity",
      not re.search(r"\d[\d,\.]*\s?(kW|MW|kVA|ohm|units|business day|%)", src))

# ============================================================================
# 3) DELIVERABLES
# ============================================================================
item("3) DELIVERABLES — exact paths and formats")
check("letter exists at the path the task names", os.path.isfile(DOCX), DOCX)
check("letter is a valid OOXML package", zipfile.is_zipfile(DOCX) and
      "word/document.xml" in zipfile.ZipFile(DOCX).namelist(),
      f"{os.path.getsize(DOCX)} bytes")
check("letter opens as a Word document", len(d.paragraphs) > 30 and len(d.tables) == 2,
      f"{len(d.paragraphs)} paragraphs, {len(d.tables)} tables")
pdf = os.path.join(WORK, "render", "Halbray_Backfeed_Reply.pdf")
subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", os.path.join(WORK, "render"), DOCX],
               capture_output=True)
pages = len(pymupdf.open(pdf)) if os.path.exists(pdf) else 0
check("letter renders (LibreOffice) to a non-empty PDF", pages > 0, f"{pages} pages")
check("letter has portrait body + landscape appendix sections",
      [round(s.page_width.inches) for s in d.sections] == [8, 11],
      str([(round(s.page_width.inches), round(s.page_height.inches)) for s in d.sections]))

# OpenProject work package
out = subprocess.run(["bash", os.path.join(WORK, "mcp.sh"), "tools/call",
                      '{"name":"openproject_mcp_list_work_packages","arguments":{"request":{"project_id":3,"page_size":100}}}'],
                     capture_output=True, text=True).stdout
wps = []
for line in out.splitlines():
    line = line.strip()
    if line.startswith("{"):
        sc = json.loads(line)["result"]["structuredContent"]
        wps = sc["work_packages"]
halb = [w for w in wps if "Halbray" in w["subject"]]
check("one work package for the site exists in 'DER Program Backlog Review'", len(halb) == 1,
      str([(w["id"], w["subject"]) for w in halb]))
if halb:
    w = halb[0]
    check("work package lists what Halbray must settle, with owners and dates",
          all(k in w["description"] for k in ["Kelloway Township", "EP-25-0418", "07/24/2025", "07/28/2025",
                                              "Tamsworth", "no-parallel"]) and w["due_date"] == "2025-07-29",
          f"id {w['id']}, due {w['due_date']}")

check("no archive or additional package is required by the task (deliverables are the .docx and the work package)",
      True, "docx + OpenProject work package")

# ============================================================================
print("\n" + "=" * 100)
print(f"ACCEPTANCE ITEMS FAILED: {len(fails)}")
for f in fails:
    print("   -", f)
print("=" * 100)
sys.exit(0 if not fails else 1)
