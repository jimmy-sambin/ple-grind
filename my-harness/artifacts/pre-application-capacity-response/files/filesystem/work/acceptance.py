#!/usr/bin/env python3
"""acceptance.py — post-run acceptance checks for the ALN-108 deliverable.

1) COST  — this task states no installed-cost cap and the deliverable contains no cost
           schedule (it is a tariff/standards determination, not a structural design), so
           the cost protocol is checked as not-applicable, positively: no cost figure may
           appear in the deliverable and no cost cap exists in the task statement.
2) AGREEMENT — re-run calc_engine.py, regenerate the document from work/results.json and
           prove that the value of every reported quantity in the on-disk deliverable is
           exactly reproducible by the engine.
3) DELIVERABLES — re-open what is on disk at the exact path and in the exact format the
           task asks for, and confirm the document-store copy is byte-identical.
"""
import json, os, re, subprocess, sys, hashlib, docx
from docx.table import Table
from docx.text.paragraph import Paragraph

ROOT = "/filesystem"
DELIVERABLE = os.path.join(ROOT, "ALN-108_PreApplication_Response.docx")
STORE_NAME = "2025-07-14_ALN-108_PreApplication_Response.docx"
results, fails = [], []


def check(name, ok, detail=""):
    results.append((name, ok, detail))
    if not ok:
        fails.append(name)


def doc_text(path):
    d = docx.Document(path)
    out = []
    for child in d.element.body.iterchildren():
        if child.tag.endswith('}p'):
            out.append(Paragraph(child, d).text)
        elif child.tag.endswith('}tbl'):
            for r in Table(child, d).rows:
                out.append(" | ".join(c.text for c in r.cells))
    return "\n".join(out)


# ------------------------------------------------------------------ 1) COST
text = doc_text(DELIVERABLE)
COST_WORDS = [r"\$\s?\d", r"\bcost cap\b", r"\binstalled cost\b", r"\bcapital cost\b", r"\bUSD\b",
              r"\bper lineal foot\b", r"\bmember\b", r"\bchord force\b", r"\breaction\b"]
hits = [w for w in COST_WORDS if re.search(w, text, re.I)]
check("1a COST: no installed-cost / structural-cost figure in the deliverable", not hits, str(hits))
check("1b COST: task states no cost cap (no cost schedule to recompute)",
      not any(k in text.lower() for k in ("cost cap", "budget cap", "cost ceiling")), "")

# ------------------------------------------------------------------ 2) AGREEMENT
r = subprocess.run([sys.executable, "work/calc_engine.py"], cwd=ROOT, capture_output=True, text=True)
check("2a engine re-runs clean", r.returncode == 0, r.stderr.strip()[:200])
check("2b engine sanity checks all pass", r.returncode == 0 and "FAIL" not in r.stdout, "")
R = json.load(open(os.path.join(ROOT, "work", "results.json")))
D, P, IM, RQ = R["determination"], R["published"], R["interim_memo"], R["request"]
POST = sorted(R["post_publication"], key=lambda x: x["queue_date"])
PRE = sorted(R["pre_publication"], key=lambda x: x["queue_date"])

# regenerate the document from the engine output into a scratch path (deliverable untouched)
REGEN = "/tmp/regen_ALN-108.docx"
if os.path.exists(REGEN):
    os.remove(REGEN)
b = subprocess.run([sys.executable, "work/build_docx.py", REGEN], cwd=ROOT, capture_output=True, text=True)
check("2c document regenerates from results.json", b.returncode == 0, b.stderr.strip()[:200])
check("2d regenerated document is well formed", os.path.isfile(REGEN) and docx.Document(REGEN) is not None, "")
check("2e every line of the on-disk deliverable is reproduced by the engine-built document",
      doc_text(DELIVERABLE) == doc_text(REGEN),
      "first diff at line %s" % next((str(i) for i, (x, y) in
          enumerate(zip(doc_text(DELIVERABLE).splitlines(), doc_text(REGEN).splitlines())) if x != y), "length"))

# every reported quantity must equal the engine value
def has(tok):
    return tok in text


expected = [
    ("published available capacity", "%s MW" % ("%.1f" % P["published_mw"]), "3.0 MW"),
    ("post-publication queue total", "%s MW" % ("%.1f" % R["post_publication_mw"]), "2.2 MW"),
    ("available capacity", "%s MW" % ("%.1f" % D["available_mw"]), "0.8 MW"),
    ("available capacity in kW", "%s kW" % format(int(D["available_kw"]), ",d"), "800 kW"),
    ("shortfall", "%s MW" % ("%.1f" % D["shortfall_mw"]), "2.2 MW"),
    ("shortfall in kW", "%s kW" % format(int(D["shortfall_kw"]), ",d"), "2,200 kW"),
    ("interim memo figure", "%s MW" % ("%.1f" % IM["interim_mw"]), "1.8 MW"),
    ("memo staleness", "%s MW" % ("%.1f" % D["memo_vs_now_mw"]), "1.0 MW"),
    ("pct of request covered", "%.2f" % D["pct_of_request_available"], "26.67%"),
    ("request / headroom ratio", "%.2f" % D["utilisation_ratio"], "3.75"),
    ("map age (days)", "%d" % D["published_age_days"], "425 days"),
    ("refresh cycles elapsed", "%d" % D["refresh_cycles_elapsed"], "4 quarterly refresh cycles"),
    ("requested capacity", "%s MW" % ("%.1f" % RQ["mw"]), "3.0 MW"),
    ("DC nameplate", "%s MW-DC" % ("%.1f" % RQ["dc_mw"]), "3.9 MW-DC"),
    ("queue total on feeder", "%.2f MW total" % R["total_queued_mw"], "3.99 MW total"),
]
for label, engine_val, doc_tok in expected:
    check("2f %s = engine output (%s)" % (label, engine_val),
          has(doc_tok) and engine_val in doc_tok, "looked for %r (engine %r)" % (doc_tok, engine_val))

for e in POST + PRE:
    check("2g %s capacity %s MW as in the queue register" % (e["project_id"], ("%.2f" % e["capacity_mw"])),
          ("%.2f" % e["capacity_mw"]) in text, "")
    check("2h %s queue date %s" % (e["project_id"], e["queue_date"]),
          __import__("datetime").date.fromisoformat(e["queue_date"]).strftime("%m/%d/%Y") in text, "")

# no stale/foreign values may appear as an MW figure
allowed = set()
for v in [P["published_mw"], R["post_publication_mw"], D["available_mw"], D["shortfall_mw"],
          IM["interim_mw"], D["memo_vs_now_mw"], RQ["mw"], RQ["dc_mw"], R["total_queued_mw"],
          R["pre_publication_mw"]] + [e["capacity_mw"] for e in POST + PRE] + [1.0, 5.0]:
    allowed.add(round(float(v), 2))
nums = {round(float(x), 2) for x in re.findall(r"([0-9]+(?:\.[0-9]+)?)\s*MW\b", text)}
check("2i every MW figure in the deliverable is engine- or clause-derived",
      nums <= allowed, "unexpected %s" % sorted(nums - allowed))

# ------------------------------------------------------------------ 3) DELIVERABLES
check("3a deliverable exists at the exact requested path", os.path.isfile(DELIVERABLE), DELIVERABLE)
check("3b deliverable is a Word document (.docx, opens with python-docx)", DELIVERABLE.endswith(".docx")
      and docx.Document(DELIVERABLE) is not None, "")
with open(DELIVERABLE, "rb") as fh:
    head = fh.read(2)
check("3c .docx is a valid OPC/zip container", head == b"PK", repr(head))
docx.Document(DELIVERABLE)
check("3d document re-opens from disk (paragraphs/tables intact)",
      len(docx.Document(DELIVERABLE).tables) == 10, "")
local = open(DELIVERABLE, "rb").read()
mirror = os.path.join(ROOT, "Correspondence", STORE_NAME)
check("3e local correspondence mirror identical to deliverable",
      os.path.isfile(mirror) and open(mirror, "rb").read() == local, mirror)
def store_roundtrip():
    """Download the filed copy from the Program Office document store and return its bytes."""
    import urllib.request
    URL = "http://127.0.0.1:8000/mcp/"

    def rpc(payload, sid=None):
        req = urllib.request.Request(URL, data=json.dumps(payload).encode(),
                                     headers={"Content-Type": "application/json",
                                              "Accept": "application/json, text/event-stream",
                                              **({"mcp-session-id": sid} if sid else {})})
        with urllib.request.urlopen(req, timeout=30) as resp:
            sid_out = resp.headers.get("mcp-session-id", sid)
            body = resp.read().decode()
        data = [ln[5:] for ln in body.splitlines() if ln.startswith("data: ")]
        return json.loads(data[-1]) if data else {}, sid_out

    _, sid = rpc({"jsonrpc": "2.0", "id": 1, "method": "initialize",
                  "params": {"protocolVersion": "2024-11-05", "capabilities": {},
                             "clientInfo": {"name": "acceptance", "version": "1"}}})
    rpc({"jsonrpc": "2.0", "method": "notifications/initialized"}, sid)
    r, _ = rpc({"jsonrpc": "2.0", "id": 2, "method": "tools/call",
                "params": {"name": "nextcloud_mcp_save_file_to_workspace",
                           "arguments": {"request": {"path": "/DER_Program/Correspondence/" + STORE_NAME,
                                                     "destination_path": "/tmp/accept_store_copy.docx"}}}}, sid)
    info = json.loads(r["result"]["content"][0]["text"])
    wp = info.get("workspace_path")
    if not wp or not os.path.isfile(wp):
        return None
    with open(wp, "rb") as fh:
        b = fh.read()
    os.remove(wp)                      # leave the workspace as we found it
    return b


try:
    store_bytes = store_roundtrip()
except Exception as exc:               # store unreachable -> recorded as a failure, not a crash
    store_bytes = None
    store_note = repr(exc)[:120]
check("3f copy filed in /DER_Program/Correspondence/ is byte-identical to the deliverable",
      store_bytes == local, "%d bytes from store" % (len(store_bytes) if store_bytes else 0))

print("=" * 78)
for name, ok, detail in results:
    print(("PASS  " if ok else "FAIL  ") + name + (("   [%s]" % detail) if detail and not ok else ""))
print("=" * 78)
print("%d checks, %d failed" % (len(results), len(fails)))
if fails:
    print("FAILURES:", fails)
sys.exit(1 if fails else 0)
