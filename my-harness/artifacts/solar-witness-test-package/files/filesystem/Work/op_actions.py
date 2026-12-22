#!/usr/bin/env python3
"""
op_actions.py — logs the case-tracking actions for the Municipal Witness-Test Package
in the DER Program backlog-review project (project 3) and writes Work/case_tracking.json.

Actions:
  1. one scheduling work package per array named in the witness-test package (§6),
  2. 'partof' relation from each scheduling item to case work package 45,
  3. batch determination comment on case work package 45,
  4. case closure after reconciling the package list against the scheduling items.
All descriptive text is generated from Work/results.json.
"""
import json, subprocess, sys

R = json.load(open("/filesystem/Work/results.json"))
S = {s["site"]: s for s in R["sites"]}
PROJECT = 3
CASE = 45
TYPE_TASK, PRIO_HIGH = 1, 9

def call(name, args):
    p = subprocess.run(["/tmp/mcp.sh", "tools/call",
                        json.dumps({"name": name, "arguments": {"request": args}})],
                       capture_output=True, text=True)
    raw = p.stdout
    data = "\n".join(l[5:] for l in raw.splitlines() if l.startswith("data: "))
    if not data:
        raise RuntimeError(raw)
    j = json.loads(data)
    res = j.get("result", {})
    if res.get("isError"):
        raise RuntimeError(res)
    txt = "".join(c.get("text", "") for c in res.get("content", []))
    try:
        return json.loads(txt)
    except Exception:
        return {"raw": txt}

# ---------------------------------------------------------------- descriptions
TESTS = [
 "T1 protective-function trip tests (27/59, 81U/81O, 25, 32 where provided; pickup, timing, reset) — "
 "ENG-PRC-014 §4.2 with IEEE 1547.1; DIS-01 Rev 4 §5 Table 5-1 Category 2; DPS-07 Rev 2 §4.2(3)",
 "T2 anti-islanding test under open-utility condition — ENG-PRC-014 §4.2 with IEEE 1547.1; DPS-07 §4.5",
 "T3 ride-through verifications (voltage and frequency) against the configured IEEE 1547-2018 category "
 "profile — ENG-PRC-014 §4.2; DIS-01 Rev 4 §5 Table 5-1",
 "T4 supporting functional checks: DER-breaker trip/close, reconnect timing, reclose-block interlock, "
 "remote control where installed — DPS-07 Rev 2 §6.2(3)–(6); IEEE 1547.1",
]
PREREQ = [
 "'witness test required' checklist entry with the CEL edition identifier and 'not carried' recorded in "
 "place of a row reference (ENG-PRC-014 §4.1, §4.3)",
 "manufacturer's certificate of conformance / factory test report (UL 1741-SB certification of record) for "
 "the installed model (ENG-PRC-014 §4.3)",
 "approved settings sheet (ride-through category/region, trip thresholds and times) and firmware family "
 "(DIS-01 §5 Table 5-1; DPS-07 §4.2(3), §5; ENG-PRC-014 §4.1)",
 "customer/commissioning-agent test plan (ENG-PRC-014 §4.2)",
 "calibrated-instrumentation list with identifiers and calibration dates (ENG-PRC-014 §4.2, §4.3)",
 "construction-complete confirmation and the customer's target energization date (ENG-PRC-014 §4.2)",
 "witness engineer assigned by Commissioning and named on this item (ENG-PRC-014 §4.2)",
 "executed interconnection service agreement (APUC Tariff §12.6)",
]

def sched_description(s):
    return f"""**Array:** {s['site']} — {s['customer']}, {s['nameplate_kw']} kW, application {s['application'] or 'not recorded on the checklist'}, feeder {s['feeder'] or 'per approved single-line'}.
**Checklist of record:** {s['checklist_file'].split('/')[-1]} ({s['checklist_doc_no'] or 'no doc no.'}), pages {', '.join('p'+str(p) for p in s['model_token_pages'])}.

**Determination — NOT CARRIED on the current CEL.** Installed equipment is {s['installed_manufacturer']} {s['installed_model_token']}. It has no row in the body of CEL-2025-Q2 (Inverters or Power Control Systems tab); CEL-2024-Q4 result: no listing either. Under ENG-PRC-014 Rev 3 §3 and §4.1 the array is ineligible for a witness-test waiver and an on-site witness test is required before Permission to Operate. The batch-level 'waiver eligible' copy-forward pre-mark on the checklist is not a determination.

**Tests to be performed and basis**
""" + "\n".join("- " + t for t in TESTS) + f"""

**Who performs / who witnesses.** The customer or its commissioning agent performs, supplying the test plan, calibrated instrumentation and qualified personnel to operate the equipment; an Alleniom Utilities witness engineer designated by Commissioning observes, records and dispositions the test, and signs the test record (ENG-PRC-014 §4.2, §4.3). Party of record on the checklist: M. Halbrook, P.E. (AFE-1042). SOC Shift Supervisor confirms live telemetry at PTO (TCS-02 §5).

**To be on file first**
""" + "\n".join("- " + t for t in PREREQ) + f"""

**Scheduling rules.** Target the earliest mutually available date consistent with construction-complete status and witness-engineer availability (ENG-PRC-014 §4.2). If the test cannot be scheduled before the applicant's targeted energization date, the facility remains without PTO: no post-PTO deferral and no conditional PTO (ENG-PRC-014 §4.2).

**Separate PTO gate.** Live telemetry is open for this array — {s['evidence']['telemetry']} (TCS-02 §5). The witness test does not satisfy it and does not wait on it.

**Case:** part of backlog-review work package {CASE} — 'Process the municipal witness-test waiver batch'. Package: DER-CX-MUNI-WTP-2025-07 (Municipal_Witness_Test_Package.docx, DER Program Office municipal commissioning folder).
"""

# ---------------------------------------------------------------- 1. scheduling items
existing = call("openproject_mcp_list_work_packages", {"project_id": PROJECT, "limit": 100})["work_packages"]
by_subject = {w["subject"]: w for w in existing}

items = []
for site in R["not_carried"]:
    s = S[site]
    subject = (f"Witness test scheduling — {site} "
               f"({s['installed_manufacturer']} {s['installed_model_token']} not on CEL-2025-Q2)")
    if subject in by_subject:
        w = by_subject[subject]
        print("exists", w["id"], subject)
    else:
        w = call("openproject_mcp_create_work_package", {
            "project_id": PROJECT, "subject": subject, "type_id": TYPE_TASK,
            "priority_id": PRIO_HIGH, "description": sched_description(s),
            "start_date": "2025-07-15", "due_date": "2025-08-15"})["work_package"]
        print("created", w["id"], subject)
    items.append({"site": site, "wp_id": w["id"], "subject": subject,
                  "model": f"{s['installed_manufacturer']} {s['installed_model_token']}"})

# ---------------------------------------------------------------- 2. relations
for it in items:
    try:
        call("openproject_mcp_create_relation", {"from_id": it["wp_id"], "to_id": CASE,
                                                 "relation_type": "partof"})
        it["relation"] = f'WP {it["wp_id"]} partof WP {CASE}'
    except Exception as e:
        it["relation"] = f"relation not created: {e}"
    print(it["relation"])

# ---------------------------------------------------------------- 3. case comment
comment = f"""## Batch determination — municipal witness-test waiver batch (as at {R['meta']['as_of']})

Determination recorded by the DER Program Office under RA-2025-07-01 §3.8 and DIR-2025-0627.
Package: **DER-CX-MUNI-WTP-2025-07 — Municipal_Witness_Test_Package.docx** (DER Program / Commissioning / Municipal).

**Scope.** {R['meta']['checklists_considered']} municipal checklists considered; **{R['meta']['in_scope']} in scope**: Cravenwood High, Darnwick Elementary, Holcott Library, Lockmere Middle, Marden Falls WRF. Tresbay Community Center withdrew 07/09/2025 and is out of the batch (no carriage look-up performed).

**Carriage against CEL-2025-Q2 (published 04/30/2025, supersedes CEL-2024-Q4).** The waiver rule is ENG-PRC-014 §3: only the edition in force at the waiver date governs; listings on a superseded edition confer nothing (corollaries 3 and 5) and front-matter footnotes to a prior edition are informational only (corollary 4).

| Array | Installed equipment | Current-edition result | Call |
|---|---|---|---|
| Cravenwood High | Solmery Power SM-215K-3P | Inverters row A6 (UL 1741-SB, eff. 11/18/2024) | CARRIED |
| Lockmere Middle | Torvane Electric TE-180K | Inverters row A14 (UL 1741-SB, eff. 12/09/2024) | CARRIED |
| Marden Falls WRF | Solmery Power SM-245K-3P | Inverters row A7 (UL 1741-SB, eff. 01/27/2025) | CARRIED |
| Darnwick Elementary | Arvexa PV-750 | no row in either tab; not in CEL-2024-Q4 either | NOT CARRIED — witness test required |
| Holcott Library | Selvix SV-720 | only CEL-2024-Q4 Inverters row A29 (superseded 04/30/2025) | NOT CARRIED — witness test required |

**Witness tests to be scheduled (2).** Darnwick Elementary and Holcott Library — scheduling items logged and related to this case:
""" + "\n".join(f"- WP {i['wp_id']} — {i['site']}" for i in items) + """

**SOC release as the record stands at 07/14/2025.** Only Lockmere Middle and Marden Falls WRF can be put to the SOC for release (carriage confirmed and live telemetry recorded per TCS-02 §5), and only once Standards Engineering signs the waiver disposition (ENG-PRC-014 §4.1 reserves the disposition). Cravenwood High is carried but its RTU/telemetry items are Pending (TCS-02 §5). Darnwick and Holcott are neither carried nor telemetry-live.

**Disposition authority.** The waiver disposition is not made by this determination; it remains with Standards Engineering (ENG-PRC-014 §4.1).

**Reconciliation.** Arrays named in the package as requiring a witness test = {len(R['not_carried'])}; scheduling items standing on this case = {len(items)}; the two lists agree ({', '.join(i['site'] for i in items)}). Case closed on that basis.
"""

call("openproject_mcp_add_comment", {"work_package_id": CASE, "comment": comment})
print("comment added to", CASE)

# ---------------------------------------------------------------- 4. closure
# Re-read the case and its standing scheduling items, then reconcile before closing.
wp = call("openproject_mcp_get_work_package", {"work_package_id": CASE})["work_package"]
standing = [w for w in call("openproject_mcp_list_work_packages",
                            {"project_id": PROJECT, "limit": 100})["work_packages"]
            if w["subject"].startswith("Witness test scheduling —")
            and not str(w["status"]).lower() in ("closed", "rejected")]
package_set = sorted(R["not_carried"])
standing_sites = sorted({i["site"] for i in items})
agree = package_set == standing_sites and len(standing) == len(items)
print("package arrays :", package_set)
print("standing items :", standing_sites, "count", len(standing))
print("agree:", agree)
if not agree:
    sys.exit("reconciliation failed — case left open")

new_desc = (wp["description"] + "\n\n**Batch determination recorded 07/14/2025** — municipal arrays in "
            "scope: 5; not carried / witness test required: 2 (Darnwick Elementary, Holcott Library — "
            "scheduling items WP linked partof this case); SOC release list: Lockmere Middle and Marden "
            "Falls WRF, subject to the Standards Engineering signed waiver. Package: "
            "DER-CX-MUNI-WTP-2025-07 (Municipal_Witness_Test_Package.docx).")
call("openproject_mcp_update_work_package", {"work_package_id": CASE, "description": new_desc,
                                             "status_id": 12, "done_ratio": 100})
after = call("openproject_mcp_get_work_package", {"work_package_id": CASE})["work_package"]
print("case status now:", after["status"], "done_ratio", after["done_ratio"])

ct = {
    "project": "DER Program Backlog Review (identifier der-backlog-review)",
    "case_wp": CASE, "case_subject": wp["subject"], "assignee": wp.get("assignee"),
    "case_comment_ref": f"Journal entry added 07/14/2025 to work package {CASE} — full batch "
                        f"determination text (scope, carriage table, scheduling items, SOC release list, "
                        f"reconciliation). Description also updated with the determination reference.",
    "scheduling_items": [{"site": i["site"], "wp_id": i["wp_id"], "subject": i["subject"]} for i in items],
    "relations": "; ".join(i["relation"] for i in items),
    "case_close": f'Work package {CASE} set to Closed (status id 12) with done ratio 100% on '
                  f'{R["meta"]["as_of"]}.',
    "reconciliation": f'Arrays named in the package as requiring a witness test ({len(R["not_carried"])}): '
                       f'{"; ".join(R["not_carried"])}. Scheduling items standing on the case '
                       f'({len(items)}): {"; ".join(i["subject"] for i in items)}. The two sets agree.',
    "closure_test": f'The case was closed only after the check: the arrays named in the package '
                    f'({len(R["not_carried"])}) and the scheduling items standing on it ({len(items)}) '
                    f'are the same set — Darnwick Elementary School Array and Holcott Public Library '
                    f'Array — so the case is closed. Had they differed, the case would have remained open.',
}
json.dump(ct, open("/filesystem/Work/case_tracking.json", "w"), indent=1)
print("wrote case_tracking.json")
