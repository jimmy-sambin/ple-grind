#!/usr/bin/env python3
"""case_tracking.py — records the ALN-108 determination on the Program Office case
(OpenProject work package 44, project 3), logs the follow-ups the response requires as
separate work packages, and closes the case. Idempotent: existing items are reused.
Writes work/case_tracking.json, read by build_docx.py."""
import sys, json, os
sys.path.insert(0, "/tmp")
import mcpcall

R = json.load(open("/filesystem/work/results.json"))
D, P, IM, RQ = R["determination"], R["published"], R["interim_memo"], R["request"]
POST = sorted(R["post_publication"], key=lambda x: x["queue_date"])
PROJECT = 3
CASE = 44
STATUS_CLOSED = 12
USERS = {"June Halloway": 9, "Meera Vellanki": 7, "Harriet Ngoyi": 6}


def T(name, args):
    r = mcpcall.tool(name, args)
    try:
        txt = r["result"]["content"][0]["text"]
    except Exception:
        raise RuntimeError("tool %s failed: %r" % (name, r))
    try:
        return json.loads(txt)
    except Exception:
        return txt


def dmy(s):
    import datetime
    if "/" in s:
        return datetime.datetime.strptime(s, "%m/%d/%Y").strftime("%m/%d/%Y")
    return datetime.date.fromisoformat(s).strftime("%m/%d/%Y")


def mw(x, dp=None):
    if dp is not None:
        return ("%." + str(dp) + "f") % x
    s = ("%.2f" % x).rstrip("0")
    return s + "0" if s.endswith(".") else s


FOLLOWUPS = [
    dict(ref="F1", assignee="June Halloway", due="2025-07-31", priority=1,
         subject="Request priority refresh and republication of the Feeder ALN-108 capacity position",
         body=("Raised by case #44 (Feeder ALN-108 pre-application response, Northline Renewables LLC, "
               "request dated %s).\n\n"
               "Request a priority refresh of the Feeder ALN-108 planning study from Distribution Planning for "
               "incorporation in the next quarterly republication of the Hosting Capacity Map, and reissue or "
               "supersede PLN-ALN-108-2024-10 so that its interim figure reflects the %s queue entry "
               "(%s MW, queued %s).\n\n"
               "Position to be carried until republication: %s MW available for a new pure-generation request "
               "(published HCM-2024-Q2 value %s MW, dated %s, less %s MW of post-publication queue additions).\n\n"
               "Basis: RA-2025-07-01 §3.7 (confirm the figure reflects the current feeder state and request a "
               "priority refresh before any figure is communicated externally); HCM-2024-Q2 Title Block "
               "“Refresh prioritization criteria” and “Refresh commitment” (quarterly cadence — %d cycles "
               "elapsed at %s); PLN-ALN-108-2024-10 §5 (reissue or supersede on further queue activity)."
               % (dmy(R["request_date"]), POST[1]["project_id"], mw(POST[1]["capacity_mw"]),
                  dmy(POST[1]["queue_date"]), mw(D["available_mw"]), mw(P["published_mw"]),
                  dmy(R["publication_date"]), mw(R["post_publication_mw"]), D["refresh_cycles_elapsed"],
                  dmy(R["as_of"])))),
    dict(ref="F2", assignee="June Halloway", due="2025-10-31", priority=2,
         subject="Republish Feeder ALN-108 available capacity on the Hosting Capacity Map",
         body=("Raised by case #44 (Feeder ALN-108 pre-application response).\n\n"
               "Publish a corrected Feeder ALN-108 position at the next map republication. Until then the %s MW "
               "figure stated in the 07/14/2025 response letter is the operative position, and the published %s "
               "MW is not to be quoted externally without it.\n\n"
               "Basis: HCM-2024-Q2 Title Block “Refresh commitment” (quarterly republication); "
               "PLN-ALN-108-2024-10 §5." % (mw(D["available_mw"]), mw(P["published_mw"])))),
    dict(ref="F3", assignee="Harriet Ngoyi", due="2025-08-15", priority=1,
         subject="Carry the Feeder ALN-108 position into the League response and the APUC information response",
         body=("Raised by case #44 (Feeder ALN-108 pre-application response).\n\n"
               "Carry the %s MW Feeder ALN-108 position into (a) the 08/15/2025 Alleron Municipal League "
               "response queue accounting and (b) the reply to APUC information request ERD-IR-2025-07-014 "
               "(Item 1 queue accounting; Item 2, sufficiency of hosting-capacity information made available "
               "to prospective applicants).\n\n"
               "Basis: RA-2025-07-01 §§2–3 (hosting-capacity corrections; queue accounting on which the League "
               "response rests); ERD-IR-2025-07-014 Items 1–2." % mw(D["available_mw"]))),
    dict(ref="F4", assignee="June Halloway", due="2025-07-21", priority=2,
         subject="Convene the Feeder ALN-108 pre-application dialogue with Northline Renewables",
         body=("Raised by case #44 (Feeder ALN-108 pre-application response).\n\n"
               "Contact the requester within five business days of the 07/14/2025 response and convene the "
               "pre-application dialogue with Northline Renewables LLC (Peter Ashford) and Distribution "
               "Planning. Agenda: re-scoping to the %s MW available headroom; scope and timing of an ALN-108 "
               "re-study; protective-equipment and telemetry scope; the DIS-01 §3.6 controlled-capacity route "
               "if a nameplate of %s MW is retained.\n\n"
               "Basis: requester’s requested response item 3; response letter item 5."
               % (mw(D["available_mw"]), mw(RQ["mw"])))),
]

out = dict(case_wp_id=CASE, followups={})

# ---- existing work packages (idempotency)
existing = T("openproject_mcp_list_work_packages", {"request": {"project_id": PROJECT, "page_size": 100}})["work_packages"]
by_subject = {w["subject"]: w for w in existing}

for f in FOLLOWUPS:
    if f["subject"] in by_subject:
        w = by_subject[f["subject"]]
        out["followups"][f["ref"]] = {"id": w["id"], "subject": w["subject"], "created": False}
        print("reusing", f["ref"], w["id"])
        continue
    res = T("openproject_mcp_create_work_package", {"request": {
        "project_id": PROJECT, "subject": f["subject"], "description": f["body"],
        "type_id": 1, "priority_id": f["priority"], "assignee_id": USERS[f["assignee"]],
        "start_date": "2025-07-14", "due_date": f["due"]}})
    w = res["work_package"]
    out["followups"][f["ref"]] = {"id": w["id"], "subject": w["subject"], "created": True}
    print("created", f["ref"], w["id"], w["subject"])
    T("openproject_mcp_create_relation", {"request": {
        "from_id": w["id"], "to_id": CASE, "relation_type": "relates",
        "description": "Follow-up logged on closure of case #44 (Feeder ALN-108 pre-application response)"}})

# ---- record the call on the case itself
v = dict(
    req_date=dmy(R["request_date"]), req_mw=mw(RQ["mw"]), call=D["call"],
    avail_mw=mw(D["available_mw"]), avail_kw="%s kW" % format(int(round(D["available_kw"])), ",d"),
    as_of=dmy(R["as_of"]), short_mw=mw(D["shortfall_mw"]),
    pub_date=dmy(R["publication_date"]), pub_mw=mw(P["published_mw"]),
    p0=POST[0]["project_id"], c0=mw(POST[0]["capacity_mw"]), q0=dmy(POST[0]["queue_date"]),
    p1=POST[1]["project_id"], c1=mw(POST[1]["capacity_mw"]), q1=dmy(POST[1]["queue_date"]),
    post_mw=mw(R["post_publication_mw"]), memo_mw=mw(IM["interim_mw"]),
    stale_mw=mw(D["memo_vs_now_mw"]), dc_mw=mw(RQ["dc_mw"], 1),
    age=D["published_age_days"], cycles=D["refresh_cycles_elapsed"],
    age_days="%d days" % D["published_age_days"],
    fps=", ".join("#%d (%s)" % (out["followups"][f["ref"]]["id"], f["ref"]) for f in FOLLOWUPS),
)
comment = (
    "**ALN-108 PRE-APPLICATION RESPONSE — DETERMINATION RECORDED, CASE CLOSED**\n\n"
    "**Request:** Northline Renewables LLC (Peter Ashford), pre-application request dated {req_date}, asking for "
    "written confirmation of available capacity for a {req_mw} MW pure-generation (export-only, "
    "front-of-the-meter) project on Feeder ALN-108, Elderpine substation, 13.2 kV.\n\n"
    "**Call: {call}.** {avail_mw} MW ({avail_kw}) available capacity for a new pure-generation request as at "
    "{as_of}. The requested {req_mw} MW is refused; shortfall {short_mw} MW.\n\n"
    "**Basis (record of the figure):**\n"
    "1. HCM-2024-Q2 (published {pub_date}) shows {pub_mw} MW for ALN-108 (pure generation; last study 04/2024). "
    "The map front matter requires a pre-application response to be prepared against the published value *as "
    "adjusted for queue entries added since publication*.\n"
    "2. The Active Queue Report as of {as_of} shows two ALN-108 entries queued after publication: {p0} "
    "{c0} MW (queued {q0}, system impact study) and {p1} {c1} MW (queued {q1}, technical screening) — "
    "{post_mw} MW in total, both active.\n"
    "3. {pub_mw} MW − {post_mw} MW = **{avail_mw} MW**.\n"
    "4. PLN-ALN-108-2024-10 (10/15/2024) interim figure of {memo_mw} MW nets only the {p0} entry and, by its own "
    "§4 and §5, requires reassessment on further queue activity; it is stale by {stale_mw} MW and was not used.\n"
    "5. Pre-publication entries PXA-2023-0894 (1.1 MW, queued 11/20/2023, ISA executed) and PXA-2024-0091 "
    "(0.69 MW, queued 04/03/2024, construction) sit inside the published baseline and were not deducted again. "
    "No ALN-108 entry is on the on-hold report and no ALN-108 withdrawal notice is on file, so no headroom is "
    "released on either count.\n"
    "6. SRP-3 Rev 3 §5(c) confirms that queue entries not yet reflected in a published map remain applicable.\n\n"
    "**Conditions given to the requester:** {req_mw} MW AC = medium-scale DER (tariff §12.2(b); DIS-01 Rev 4 "
    "Table 3-1); initial screening plus system impact study, with a full feeder-level planning study required "
    "(DIS-01 Table 3-1; PLN-ALN-108-2024-10 §1); Category 3 protective equipment including a utility-owned POI "
    "recloser and the ANSI 32 directional-power element (DIS-01 Table 5-1); utility RTU and live SCADA telemetry "
    "as a condition of PTO (TCS-02 §5); queue position only on a complete application (tariff §12.3). Options "
    "given: re-scope to no more than {avail_mw} MW AC, or file at {req_mw} MW with DIS-01 §3.6 "
    "controlled-capacity recognition (UL 1741 / UL 3141 PCS certification plus approved Control Narrative).\n\n"
    "**Response issued:** letter dated {as_of}, filed at /DER_Program/Correspondence/"
    "2025-07-14_ALN-108_PreApplication_Response.docx (letter with determination record, reconciliation "
    "worksheet and queue record extract).\n\n"
    "**Map maintenance flagged:** published map {age_days} old at the response date and {cycles} quarterly "
    "refresh cycles elapsed without republication; PLN-ALN-108-2024-10 requires reissue. Follow-ups logged as "
    "related work packages: {fps}.\n\n"
    "**Case closed** on issue of the response."
).format(**v)

T("openproject_mcp_add_comment", {"request": {"work_package_id": CASE, "comment": comment}})
print("comment added to case", CASE)

upd = T("openproject_mcp_update_work_package", {"request": {
    "work_package_id": CASE,
    "description": ("A pre-application request dated %s asks for available capacity on Feeder ALN-108 and cites "
                    "the published hosting capacity map. Determine the figure the response should carry and what "
                    "the requester should be advised. Flag any map maintenance the request implies.\n\n"
                    "**Determination (recorded in the case comment): %s — %s MW available as at %s against a %s MW "
                    "request (shortfall %s MW).** Response letter issued 07/14/2025 and filed at "
                    "/DER_Program/Correspondence/2025-07-14_ALN-108_PreApplication_Response.docx. Follow-ups "
                    "F1–F4 logged as related work packages. Case closed."
                    % (dmy(R["request_date"]), D["call"], mw(D["available_mw"]), dmy(R["as_of"]), mw(RQ["mw"]),
                       mw(D["shortfall_mw"]))),
    "status_id": STATUS_CLOSED, "done_ratio": 100}})
print("case status ->", upd["work_package"]["status"], upd["work_package"]["done_ratio"])

out["case"] = dict(id=CASE, status=upd["work_package"]["status"], done_ratio=upd["work_package"]["done_ratio"])
json.dump(out, open("/filesystem/work/case_tracking.json", "w"), indent=1)
print(json.dumps(out, indent=1))
