#!/usr/bin/env python3
"""create_work_package.py -- opens one work package in OpenProject project 3
(DER Program Backlog Review) listing what Halbray has to settle before the backfeed.
Text is generated from results.json so the package and the reply letter cannot drift."""
import json, subprocess, sys

R = json.load(open("/filesystem/results.json"))
D = R["derived"]


def d(iso):
    y, m, dd = iso.split("-")
    return f"{m}/{dd}/{y}"


ca = R["customer_actions"]
desc = f"""Pre-PTO backfeed request, Halbray Field Solar Site 3 (PXA-2024-0002), feeder ALN-159.

Halbray Community Solar LP (Imogen Strathe, Project Manager) asked by letter of 07/09/2025 that we energize the
site's step-up transformer and ac collection system from feeder ALN-159 on 07/29/2025 for the contractor's
pre-start checks, under the pre-PTO backfeed term of ISA-Halbray-Field-Site-3 (executed 11/18/2024). The record
has been read at {d(R['record_date'])}; our reply to Ms. Strathe issued the same day.

ANSWER ON THE RECORD AT {d(R['record_date'])}: we cannot confirm 07/29/2025. One item stands in the way, and it
is not ours to waive: Kelloway Township permit EP-25-0418 states "No permitted work shall be energized before
final approval", and the final inspection is only booked, for {d(R['dates']['ahj_final_inspection_booked']['date'])}.

Utility side is in place and accepted, so nothing on our side gates the date:
- Utility RTU installed, end-to-end point-to-point test accepted 07/02/2025 (TCS-02 §3.6).
- POI recloser settings and protection coordination study issued 06/16/2025 (DPS-07 §5.1); recloser site
  acceptance items 1 to 7 complete and accepted in writing 07/07/2025 (DPS-07 §6.2).
- Revenue meter RM-0002 set 07/08/2025.
- Installed inverters, 8 x NG-XT-225 and 4 x NG-XT-125 (2,300 kW ac), are carried in the body of CEL-2025-Q2,
  the current edition (ENG-PRC-014 §4.1).
- The site does not appear on DER-EQP-COMPL Rev 3 (Completed Sites Awaiting Utility Equipment) or on the SOC
  PTO-hold log, so constrained-equipment allocation under OG-17 does not gate it.

WHAT HALBRAY HAS TO SETTLE BEFORE THE BACKFEED:

1. AHJ final approval (the one open item). {ca[0]['action']}.
   Rests on: {ca[0]['rests_on']}. By whom: {ca[0]['by']}. Needed by {d(ca[0]['due'])}.
2. Transmit the Township's written final approval to the DER Program Office (der.program@alleniom.com).
   Needed by {d(ca[1]['due'])}.
3. {ca[2]['action']}. Rests on: {ca[2]['rests_on']}. Needed by {d(ca[2]['due'])}.
4. {ca[3]['action']}. Rests on: {ca[3]['rests_on']}. Needed by {d(ca[3]['due'])}.

Alleniem's own steps once the approval is on file: the DER Program Office issues written consent to the backfeed
for {d(R['dates']['requested_energization']['date'])}, and Distribution Operations sequences the switching under its own switching order (ISA
backfeed term).

Backfeed conditions: load-only energization. From ALN-159 through PSW-1 and T-1 (2,500 kVA) into CSB-1 and the
C-1 to C-4 collection feeders, with AD-1 to AD-4 open and padlocked and the inverters isolated. Station load is
AUX-1 only, at most {D['aux1_max_kva_at_100A']:.1f} kVA ({D['aux1_pct_of_T1']:.1f} % of T-1, about {D['aux1_primary_A']:.1f} A at 13.2 kV). No export, no
parallel operation; parallel operation begins only with written permission to operate.

Effect on the program record: none. PXA-2024-0002 keeps its queue date of
{d(R['queue_record']['queue_date'])} and its status "ISA executed"; a backfeed is not interconnection service under
tariff §12.6 and does not engage DIS-01 §7. Permission to operate remains a separate step and still requires the
witness-test disposition (ENG-PRC-014 §4) and the SOC Shift Supervisor's confirmation of live telemetry at the
moment PTO is issued (TCS-02 §5).

Held outside this work package (separate review, no action here): utility RTU and POI recloser acceptance
(SCADA/EMS Engineering and Distribution Protection Engineering, both accepted); recloser settings and protection
coordination study (Distribution Protection Engineering, issued and held there); the backfeed switching
(Distribution Operations, under its own switching order); queue position (Interconnection Studies, weekly queue
reports); system impact study and its conditions (Interconnection Studies).

Schedule note: there are {R['business_days_between_inspection_and_backfeed']} business days between the booked inspection ({d(R['dates']['ahj_final_inspection_booked']['date'])}) and the
requested date ({d(R['dates']['requested_energization']['date'])}) -- Friday 07/25, Monday 07/28, Tuesday 07/29 -- so the Township's approval must reach
us on or before Monday 07/28 for the switching order and crew to be set. If the inspection slips, the backfeed date
moves with it; nothing else on the site's record has to be redone.""".replace("Alleniem", "Alleniom")

payload = {"name": "openproject_mcp_create_work_package",
           "arguments": {"request": {
               "project_id": 3,
               "subject": "Clear the Halbray Field Solar Site 3 pre-PTO backfeed for 07/29/2025",
               "description": desc,
               "type_id": 1,        # Task
               "priority_id": 9,    # High
               "assignee_id": 31,   # S. Rennick, Commissioning
               "start_date": R["record_date"],
               "due_date": R["dates"]["requested_energization"]["date"],
           }}}

out = subprocess.run(["/tmp/mcp.sh", "tools/call", json.dumps(payload)],
                     capture_output=True, text=True).stdout
lines = [l for l in out.splitlines() if l.startswith("data: ")]
res = json.loads(lines[0][6:])["result"]
print(json.dumps(res.get("structuredContent", res), indent=2)[:2500])
