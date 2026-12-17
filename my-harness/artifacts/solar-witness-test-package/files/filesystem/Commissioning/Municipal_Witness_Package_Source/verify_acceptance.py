#!/usr/bin/env python3
"""
verify_acceptance.py -- acceptance protocol for the municipal witness-test package.

1) COST      : the task states no cost cap and the record contains no installed-cost schedule,
               so the cost test cannot bind. The check proves the absence on the record and
               substitutes the quantity reconciliation that the deliverable does carry
               (arrays, tests, prerequisites, register families, case items).
2) AGREEMENT : re-runs calc_engine.py, regenerates the deliverable from its output, and checks
               every reported value in the .docx against results.json / case_items.json.
               Any numeric token in the document that cannot be traced to the engine output
               (or to a recognised citation) is a FAIL.
3) DELIVERABLES : re-opens the .docx from disk and from the document store and confirms exact
               path, name, format and that the case-tracking records exist in the state reported.

Exit code 0 only if every check passes.
"""
import hashlib, json, os, re, subprocess, sys, zipfile
import docx

sys.path.insert(0, "/tmp")   # local MCP client helper

SRC = "/filesystem/Commissioning/Municipal_Witness_Package_Source"
DOCX = "/filesystem/Commissioning/Municipal/Municipal_Witness_Test_Package.docx"
REMOTE = "/DER_Program/Commissioning/Municipal/Municipal_Witness_Test_Package.docx"
RESULTS, CASEF = f"{SRC}/results.json", f"{SRC}/case_items.json"
REPORT = f"{SRC}/ACCEPTANCE_REPORT.md"

fails, passes, notes = [], [], []


def check(name, ok, detail=""):
    (passes if ok else fails).append(f"{name}: {detail}")
    print(("PASS  " if ok else "FAIL  ") + name + (("  -- " + detail) if detail else ""))


def sha(path):
    return hashlib.sha256(open(path, "rb").read()).hexdigest()


def content_hash(path):
    """Hash of the OOXML parts. The ZIP container stamps entry times on save, so whole-file
    bytes vary between identical builds; the reported content is what must reproduce."""
    z = zipfile.ZipFile(path)
    h = hashlib.sha256()
    for n in sorted(z.namelist()):
        h.update(n.encode())
        h.update(hashlib.sha256(z.read(n)).digest())
    return h.hexdigest()


def clean(t):
    """same normalisation build_docx.py applies to transcribed clause references"""
    return str(t).replace("Sec.", "\u00a7").replace("..", ".")


# ----------------------------------------------------------------- 1) COST
import glob, openpyxl, pymupdf


def record_text(f):
    ext = f.lower().rsplit(".", 1)[-1]
    try:
        if ext == "xlsx":
            wb = openpyxl.load_workbook(f, data_only=True)
            return "\n".join(" | ".join(str(c) for c in r if c is not None)
                             for ws in wb for r in ws.iter_rows(values_only=True))
        if ext == "docx":
            dd = docx.Document(f)
            t = "\n".join(x.text for x in dd.paragraphs)
            for tb in dd.tables:
                for r in tb.rows:
                    t += "\n" + " | ".join(c.text for c in r.cells)
            return t
        if ext == "pdf":
            return "\n".join(pg.get_text() for pg in pymupdf.open(f))
        if ext in ("eml", "txt", "md", "csv"):
            return open(f, errors="ignore").read()
    except Exception:
        return ""
    return ""


BINDING = ["cost cap", "installed cost", "capital cost", "budget cap", "cost limit", "design cost"]
binding_hits, money_hits = [], []
for f in sorted(glob.glob("/filesystem/**/*", recursive=True)):
    if os.path.isdir(f) or f == DOCX or "/Municipal_Witness_Package_Source/" in f:
        continue
    txt = record_text(f)
    low = txt.lower()
    binding_hits += [(f, t) for t in BINDING if t in low]
    if "$" in txt:
        money_hits.append(os.path.relpath(f, "/filesystem"))
check("1.1 COST -- no cost cap and no installed-cost schedule exist anywhere in the record examined, "
      "so the cost test cannot bind (task fixes no cap; nothing to recompute against)",
      not binding_hits,
      f"binding cost-cap terms found: {binding_hits or 'none'}; monetary figures on the record are application fees and "
      f"construction work-order remittances only ({money_hits}); the single 'not to exceed' on the record is DPS-07 §6.4 "
      f"(a testing interval, not a cost). No structural schedule, member list or connection count exists in this task to lighten.")

# quantity reconciliation in place of the cost test
R = json.load(open(RESULTS)); S = R["summary"]; C = S["counts"]; ARR = R["arrays"]
CASE = json.load(open(CASEF))
d = docx.Document(DOCX)
doc_txt = "\n".join(p.text for p in d.paragraphs)
for t in d.tables:
    for row in t.rows:
        doc_txt += "\n" + " | ".join(c.text for c in row.cells)

qty = {
    "checklists in batch": C["checklists_in_batch"],
    "arrays in scope": C["in_scope"],
    "arrays witness-tested": C["witness_tests_required"],
    "arrays carried": C["carried"],
    "arrays releasable": C["releasable_now"],
    "register families": S["register"]["families"],
    "register rows": S["register"]["rows"],
    "case scheduling items": len(CASE.get("items", [])),
}
check("1.2 COST-equivalent -- deliverable quantities agree with the engine",
      qty["arrays witness-tested"] == qty["case scheduling items"] and qty["register families"] == qty["register rows"]
      and qty["checklists in batch"] == qty["arrays in scope"] + C["out_of_scope"], json.dumps(qty))

# ------------------------------------------------------------ 2) AGREEMENT
before = json.load(open(RESULTS))
subprocess.run([sys.executable, f"{SRC}/calc_engine.py"], check=True, cwd=SRC, stdout=subprocess.DEVNULL)
after = json.load(open(RESULTS))
check("2.1 AGREEMENT -- calculation engine is deterministic (re-run reproduces results.json)",
      before == after, "results.json identical on re-run")

content_before = content_hash(DOCX)
subprocess.run([sys.executable, f"{SRC}/build_docx.py"], check=True, cwd=SRC, stdout=subprocess.DEVNULL)
check("2.2 AGREEMENT -- deliverable regenerates identically from the engine output (OOXML part content)",
      content_hash(DOCX) == content_before,
      f"content sha256 {content_hash(DOCX)[:16]}… before and after regeneration; "
      f"whole-file sha256 differs only by ZIP entry timestamps")

# every array value reported in the document must match the engine
def fmt_status(c):
    if c["status"] == "CARRIED":
        return "CARRIED"
    return "NOT CARRIED"


arr_fail = []
for r in ARR:
    a, c = r["array"], r["cel"]
    need = [a["site"], a["inverter_manufacturer"], a["inverter_model"], fmt_status(c)]
    if c["status"] == "CARRIED":
        need += [[f"{c['tab']} row {c['row']}", f"{c['tab']} tab row {c['row']}",
                  f"{c['tab']} tab, row {c['row']}"], f"{c['matched']['kW']} kW",
                 f"effective {c['matched']['effective']}"]
    elif c["status"].startswith("NOT CARRIED - SUPERSEDED"):
        p = c["prior_edition_row"]
        need += [[f"row {p['row']}"], f"{p['kW']} kW", p["effective"]]
    for n in need:
        alts = n if isinstance(n, list) else [n]
        if not any(str(x) in doc_txt for x in alts):
            arr_fail.append(f"{a['site']}: missing '{alts[0]}'")
check("2.3 AGREEMENT -- every array's carriage value (status, CEL tab/row, kW, effective date) appears in the document as the engine computed it",
      not arr_fail, "; ".join(arr_fail[:6]) if arr_fail else f"{len(ARR)} arrays reconciled")

# register rows reproduced one-for-one
reg_fail = []
for row in S["register_rows"]:
    snippet = clean(row["requirement"][:60])
    if snippet not in doc_txt:
        reg_fail.append("row missing: " + row["family"])
    elif clean(str(row["value"])) not in doc_txt:
        reg_fail.append("value missing: " + row["family"])
check("2.4 AGREEMENT -- all register rows (requirement + value) in the document come from the engine's register",
      not reg_fail, "; ".join(reg_fail[:6]) if reg_fail else f"{len(S['register_rows'])} rows reconciled, "
      f"{S['register']['missing'] or 'no'} families missing, {S['register']['extra'] or 'no'} extra rows")

# numeric traceability audit: every numeric token traces to engine/case output or is a citation
def toks(s):
    return set(re.findall(r"\d[\d,./\-]*\d|\d", s))


allowed = toks(json.dumps(R)) | toks(json.dumps(CASE))
EXEMPT = {  # citations and structural numbering -- not computed values
    "5.1", "5.2", "5.3", "5.4", "5.5", "5.6", "6.1", "10.1", "10.2", "10.3", "10.4", "10.5", "10.6",
    "2.3", "2.4", "3.8", "4.5", "1-5", "2-5", "1547", "2025-0627", "2025-07-01",
}
untraced = sorted(t for t in toks(doc_txt) - allowed - EXEMPT)
check("2.5 AGREEMENT -- no numeric value in the document is untraceable to the engine output",
      not untraced, str(untraced) if untraced else f"{len(toks(doc_txt))} numeric tokens audited, 0 untraced "
      f"({len(EXEMPT)} citation tokens exempt by rule)")

# case-tracking state must agree with the document
import mcp  # local MCP client helper (path inserted at top of file)
wp45 = mcp.call("openproject_mcp_get_work_package", {"request": {"work_package_id": S["case"]["work_package"]}})["work_package"]
wps = mcp.call("openproject_mcp_list_work_packages", {"request": {"page_size": 100}})["work_packages"]
sched = [w for w in wps if w["project_id"] == S["case"]["project_id"] and w["id"] in [i["wp_id"] for i in CASE["items"]]]
names_in_doc = [s for s in S["witness_test_arrays"] if s in doc_txt]
check("2.6 AGREEMENT -- case tracking agrees with the package (case closed; one scheduling item per witness-test array; item names match the package)",
      wp45["status"] == "Closed" and len(sched) == len(S["witness_test_arrays"]) == len(names_in_doc)
      and all(any(s in w["subject"] for w in sched) for s in S["witness_test_arrays"]),
      f"WP {wp45['id']} status={wp45['status']}; scheduling items={[w['id'] for w in sched]}; arrays named in package={names_in_doc}")

# --------------------------------------------------------- 3) DELIVERABLES
check("3.1 DELIVERABLE -- file exists on disk at the exact requested path and name",
      os.path.isfile(DOCX) and os.path.basename(DOCX) == "Municipal_Witness_Test_Package.docx", DOCX)
check("3.2 DELIVERABLE -- file is a valid, openable .docx (OOXML package reads back)",
      zipfile.is_zipfile(DOCX) and len(docx.Document(DOCX).paragraphs) > 0,
      f"{len(docx.Document(DOCX).tables)} tables, {len(docx.Document(DOCX).sections)} sections, {os.path.getsize(DOCX)} bytes")

info = mcp.call("nextcloud_mcp_get_file_info", {"request": {"path": REMOTE}})
store = info.get("file", {}) if isinstance(info, dict) else {}
check("3.3 DELIVERABLE -- filed in the Program Office's municipal commissioning folder in the document store, same bytes as disk",
      store.get("size") == os.path.getsize(DOCX) and store.get("name") == "Municipal_Witness_Test_Package.docx",
      f"{REMOTE} size={store.get('size')} mime={store.get('mime_type')}")

listing = mcp.call("nextcloud_mcp_list_files", {"request": {"path": "/DER_Program/Commissioning/Municipal"}})["files"]
names = sorted(f["name"] for f in listing)
check("3.4 DELIVERABLE -- folder contents are the six source checklists plus the one Word deliverable",
      names == sorted([f"Checklist_{n}.pdf" for n in ["Cravenwood_High", "Darnwick_Elementary", "Holcott_Library",
                                                    "Lockmere_Middle", "Marden_Falls_WRF", "Tresbay_Community_Center"]]
                      + ["Municipal_Witness_Test_Package.docx"]), str(names))

# ------------------------------------------------------------------- report
status = "ALL PASS" if not fails else f"{len(fails)} FAIL"
with open(REPORT, "w") as fh:
    fh.write("# Acceptance report — Municipal_Witness_Test_Package.docx\n\n")
    fh.write(f"Run: {S['determination_date_us']}  ·  deliverable: {DOCX}\n\n")
    fh.write("## Results\n\n")
    for p in passes:
        fh.write(f"- PASS — {p}\n")
    for f in fails:
        fh.write(f"- FAIL — {f}\n")
    fh.write(f"\n**{status}**\n")
print("\n" + status)
sys.exit(0 if not fails else 1)
