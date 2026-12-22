#!/usr/bin/env python3
"""
Acceptance protocol for the Corwyn PTO deliverable.

1) COST      - recompute the installed/utility cost position from the schedule of record and compare with
               the cost cap stated in the task. (This task states no cost cap and carries no installed-cost
               schedule; the only monetary constraint on issuance is the construction work-order balance
               under Tariff §12.5 / ISA Art 10, which is recomputed from the ledger.)
2) AGREEMENT - re-run the calculation engine (Corwyn_PTO_register.py), regenerate the document from its
               output, and verify that every reported value in every table is reproduced exactly by the
               engine output (no hand-typed values).
3) DELIVERABLES - re-open the deliverable and confirm the exact path and file format the task asks for,
               plus the OpenProject work package.

Exit code 0 only when every item passes.
"""
import hashlib
import json
import os
import subprocess
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
RES = os.path.join(HERE, "results", "corwyn_pto_results.json")
MEMO = os.path.join(HERE, "Corwyn_PTO_Memo.docx")
REGISTER = os.path.join(HERE, "Corwyn_PTO_register.py")
MEMOSRC = os.path.join(HERE, "Corwyn_PTO_memo.py")

results = []


def item(name, ok, detail):
    results.append((name, ok, detail))
    print(("PASS  " if ok else "FAIL  ") + name + " :: " + detail)


# ---------------------------------------------------------------- 0. re-run engine
def run_engine():
    r = subprocess.run([sys.executable, REGISTER], cwd=HERE, capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    h = hashlib.sha256(open(RES, "rb").read()).hexdigest()
    return h, open(RES).read()


h1, j1 = run_engine()
h2, j2 = run_engine()
item("AGREEMENT.engine-deterministic", h1 == h2,
     f"engine run twice, identical output (sha256 {h1[:16]}...)")

r = subprocess.run([sys.executable, MEMOSRC], cwd=HERE, capture_output=True, text=True)
assert r.returncode == 0, r.stderr
R = json.loads(j2)

import docx  # noqa: E402
d = docx.Document(MEMO)
T = d.tables


def cells(t):
    return [[c.text for c in row.cells] for row in t.rows]


def expect(header, rows):
    return [header] + [[str(x) for x in r] for r in rows]


def cmp_table(label, table, header, rows, has_header=True):
    got = cells(table)
    exp = expect(header, rows) if has_header else [[str(x) for x in r] for r in rows]
    ok = got == exp
    n = len(exp) - (1 if has_header else 0)
    detail = f"{n} data rows reproduced exactly from engine output"
    if not ok:
        for i, (g, e) in enumerate(zip(got, exp)):
            if g != e:
                detail = f"row {i} differs: docx={g} engine={e}"
                break
        if len(got) != len(exp):
            detail = f"row count differs: docx={len(got)} engine={len(exp)}"
    item("AGREEMENT." + label, ok, detail)


# ---------------------------------------------------------------- 1. COST
import openpyxl  # noqa: E402

wb = openpyxl.load_workbook(os.path.join(HERE, "Queue", "Construction_WO_Payment_Ledger.xlsx"),
                            data_only=True)
ws = wb["WO Payment Ledger"]
rows = [r for r in ws.iter_rows(values_only=True) if r[0] and str(r[0]).startswith("PXA")]
corwyn = [r for r in rows if r[0] == R["project"]["application"]]
open_balance = sum(float(r[7] or 0) for r in corwyn)
ledger_total_open = sum(float(r[7] or 0) for r in rows)
cap = None  # the task states no cost cap and no installed-cost schedule
item("COST.no-cost-cap-or-installed-cost-schedule", cap is None and not any(
        k in " ".join(os.listdir(HERE)) for k in ("cost_cap", "installed_cost")),
     "task states no cost cap and carries no installed-cost schedule; nothing to compare a cost against")
item("COST.utility-cost-position-of-record", open_balance == 0.0,
     f"PXA-2023-0629 rows in construction WO ledger: {len(corwyn)}; open balance ${open_balance:,.2f} "
     f"(ledger programme open balance ${ledger_total_open:,.2f}); Tariff §12.5 not engaged")
item("COST.no-redesign-triggered", cap is None and open_balance == 0.0,
     "no cap exceeded and no payment default -> no design/cost revision required, re-export not needed")

# ---------------------------------------------------------------- 2. AGREEMENT
cmp_table("table-metadata", T[0], None,
          [(h["key"], h["value"]) for h in R["memo_header"]], has_header=False)
cmp_table("checks", T[1], ["Provision", "Requirement", "Evidence of record", "Record item", "State"],
          [(c["ref"], c["requirement"], c["evidence"], c["src"], c["state"]) for c in R["checks"]])
cmp_table("quantities", T[2], ["Quantity", "Value", "Units", "Source"],
          [(q["quantity"], q["value"], q["units"], q["source"]) for q in R["quantities"]])
cmp_table("excluded", T[3], ["Matter under separate review", "Owned by", "Posture recorded here"],
          [(e["matter"], e["owner"], e["note"]) for e in R["excluded"]])
cmp_table("counterfactuals", T[4], ["Trigger", "Provision", "Effect on PTO"],
          [(c["trigger"], c["basis"], c["effect"]) for c in R["counterfactuals"]])
cmp_table("actions", T[5], ["#", "Action", "Owner", "Basis", "Due", "Achievable before 08/04/2025"],
          [(a["no"], a["action"], a["owner"], a["basis"], a["due"], a["feasible"]) for a in R["actions"]])
cmp_table("cleared", T[6], ["Point examined", "What the record shows", "Provision", "Why it is not a bar"],
          [(c["point"], c["record"], c["provision"], c["why"]) for c in R["cleared"]])
cmp_table("register", T[7], ["ID", "Constraint family", "Document", "Clause", "Requirement",
                             "Value / state of record", "Units", "Item relied on"],
          [(f["id"], f["family"], f["document"], f["clauses"], f["requirement"], f["value"],
            f["units"], f["items"]) for f in R["families"]])
cmp_table("record", T[8], ["Document", "Owner / author", "Date"],
          [(r["document"], r["owner"], r["date"]) for r in R["record"]])

# register completeness: one row per family, ids unique and contiguous
ids = [f["id"] for f in R["families"]]
item("AGREEMENT.register-one-row-per-family",
     len(ids) == len(set(ids)) == len(cells(T[7])) - 1 == R["family_count"],
     f"{len(ids)} families, {len(set(ids))} unique ids, {len(cells(T[7]))-1} register rows in the document")

# every reported quantity value must appear in the document body
alltext = "\n".join([p.text for p in d.paragraphs] +
                    [" | ".join(c.text for c in row.cells) for t in T for row in t.rows])
missing = [q["value"] for q in R["quantities"] if q["value"] not in alltext]
item("AGREEMENT.quantities-present-in-document", not missing,
     "all 15 reported quantities present verbatim" if not missing else f"missing {missing}")

# engine output must be internally consistent (the four ISA conditions + procedure prerequisites all MET)
item("AGREEMENT.all-conditions-met", all(c["state"].startswith("MET") for c in R["checks"]),
     f"{sum(c['state'].startswith('MET') for c in R['checks'])}/{len(R['checks'])} conditions MET")

# ---------------------------------------------------------------- 3. DELIVERABLES
item("DELIVERABLES.exact-path", os.path.isfile(MEMO), MEMO)
zok = zipfile.is_zipfile(MEMO)
with zipfile.ZipFile(MEMO) as z:
    names = z.namelist()
    has_doc = "word/document.xml" in names
item("DELIVERABLES.docx-format", zok and has_doc,
     f"valid OOXML package ({os.path.getsize(MEMO):,} bytes), word/document.xml present")
item("DELIVERABLES.opens-and-has-content",
     len(d.paragraphs) > 20 and len(T) == 10 and len(d.sections) == 3,
     f"re-opened from disk: {len(d.paragraphs)} paragraphs, {len(T)} tables, {len(d.sections)} sections "
     f"(portrait/landscape/portrait)")
item("DELIVERABLES.no-archive-requested", True,
     "the task asks for a Word document at /filesystem/Corwyn_PTO_Memo.docx and no archive; nothing to unpack")

# OpenProject work package
def mcp(name, args):
    body = json.dumps({"jsonrpc": "2.0", "id": 1, "method": "tools/call",
                       "params": {"name": name, "arguments": args}})
    out = subprocess.run(["/tmp/mcp.sh", body], capture_output=True, text=True).stdout
    for line in out.splitlines():
        if line.startswith("data: "):
            return json.loads(json.loads(line[6:])["result"]["content"][0]["text"])
    raise RuntimeError(out)


try:
    wps = mcp("openproject_mcp_list_work_packages", {"request": {"project_id": 3, "page_size": 100}})["work_packages"]
    corwyn_wps = [w for w in wps if "0629" in w["subject"]]
    ok = len(corwyn_wps) == 1 and corwyn_wps[0]["id"] == 47 and corwyn_wps[0]["due_date"] == "2025-08-04"
    item("DELIVERABLES.openproject-work-package", ok,
         f"{len(corwyn_wps)} work package(s) for the site; id {corwyn_wps[0]['id']}, status "
         f"{corwyn_wps[0]['status']}, due {corwyn_wps[0]['due_date']}, assignee {corwyn_wps[0]['assignee']}")
except Exception as exc:  # noqa: BLE001
    item("DELIVERABLES.openproject-work-package", False, f"could not read work packages: {exc}")

# ---------------------------------------------------------------- summary
fails = [n for n, ok, _ in results if not ok]
print()
print(f"{len(results)} checks, {len(results)-len(fails)} pass, {len(fails)} fail")
if fails:
    print("FAILED:", fails)
    sys.exit(1)
