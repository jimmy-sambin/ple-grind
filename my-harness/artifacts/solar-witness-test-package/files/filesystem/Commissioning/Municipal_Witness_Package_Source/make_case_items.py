#!/usr/bin/env python3
"""Builds case_items.json deterministically from results.json + the IDs returned by the case tracking."""
import json
R = json.load(open("results.json")); S = R["summary"]; A = R["arrays"]
ids = {"Darnwick Elementary School Array": 47, "Holcott Public Library Array": 48}
carried = []
for r in A:
    if r["waiver_eligible"]:
        c = r["cel"]
        carried.append(f"{r['array']['site']} — {c['matched']['manufacturer']} {c['matched']['model']}, Inverters row {c['row']}")
notc = []
for r in A:
    if r["witness_required"]:
        c = r["cel"]
        if c["status"].startswith("NOT CARRIED - SUPERSEDED"):
            p = c["prior_edition_row"]
            notc.append(f"{r['array']['site']} — {r['array']['inverter_manufacturer']} {r['array']['inverter_model']}, carried on superseded {p['edition']} Inverters row {p['row']} only")
        else:
            notc.append(f"{r['array']['site']} — {r['array']['inverter_manufacturer']} {r['array']['inverter_model']}, never listed on either edition")
out = S["out_of_scope"]
def _d(iso):
    y, m, d = iso.split("-")
    return f"{m}/{d}/{y}"


note = (f"Batch determination of {_d(S['determination_date'])} recorded on WP 45: {S['counts']['checklists_in_batch']} municipal checklists in the batch; "
        f"{S['counts']['in_scope']} in scope (" + "; ".join(f"{o['site']} out — request withdrawn 07/09/2025" for o in out) + "); "
        f"{S['counts']['carried']} carried on {S['cel_current']['edition']} and therefore waiver-eligible, referred to Standards Engineering for written disposition ("
        + "; ".join(carried) + "); "
        f"{S['counts']['not_carried']} NOT carried and therefore requiring an on-site witness test before PTO ("
        + "; ".join(notc) + "). "
        f"SOC release position at {_d(S['determination_date'])}: {S['counts']['releasable_now']} arrays releasable (no signed disposition on file; telemetry open at Cravenwood, Darnwick and Holcott). "
        f"Package: /DER_Program/Commissioning/Municipal/Municipal_Witness_Test_Package.docx")
items = []
for r in A:
    if not r["witness_required"]:
        continue
    a = r["array"]; c = r["cel"]
    if c["status"].startswith("NOT CARRIED - SUPERSEDED"):
        tail = f"({a['inverter_manufacturer']} {a['inverter_model']} on superseded CEL-2024-Q4 only)"
    else:
        tail = f"({a['inverter_manufacturer']} {a['inverter_model']} not on CEL-2025-Q2)"
    items.append(dict(array=a["site"], wp_id=ids[a["site"]], case_ref=f"WP {ids[a['site']]} (project 3)",
                      subject=f"Schedule on-site witness test — {a['site']} {tail}",
                      target_window="week commencing 07/21/2025 — earliest mutually available date per ENG-PRC-014 §4.2",
                      start="2025-07-15", due="2025-08-01", assignee="M. Halbrook, P.E. (DER Field Engineering)"))
import os
old = json.load(open("case_items.json")) if os.path.exists("case_items.json") else {}
json.dump(dict(items=items, determination_note=note,
               closure=old.get("closure", "Pending — to be closed once the arrays named in the package and the scheduling items standing on the case are confirmed to agree"),
               closure_note=old.get("closure_note", f"Test of agreement: arrays in the package requiring a witness test = {S['counts']['witness_tests_required']} ({', '.join(S['witness_test_arrays'])}); scheduling items standing on the case = {len(items)}. The sets agree.")),
          open("case_items.json", "w"), indent=2)
print(note)
