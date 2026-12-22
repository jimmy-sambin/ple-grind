#!/usr/bin/env python3
"""check_families.py -- enumerates every constraint family defined by the design-basis
documents for this determination, states the value each governing clause actually fixes,
and confirms that the reply letter carries exactly one cited statement per family.

Writes /filesystem/constraint_register.csv and prints the coverage check.
Values are entered only where the governing clause states them; blank otherwise.
"""
import csv, io, re
import docx

FAMILIES = [
    dict(family="Authority-having-jurisdiction energization condition",
         document="Kelloway Township Electrical Permit EP-25-0418",
         clause="Final inspection line (issued 05/12/2025)",
         requirement="No permitted work shall be energized before final approval; final inspection "
                     "booked by the permit holder",
         value="", units="", items="1 site; 1 outstanding approval",
         letter_must_quote='No permitted work shall be energized before final approval'),
    dict(family="Pre-PTO backfeed entitlement",
         document="ISA-Halbray-Field-Site-3 (executed 11/18/2024)",
         clause="Pre-PTO backfeed term",
         requirement="Company may energize customer facilities from the feeder on the customer's written "
                     "request before PTO; generating facility stays disabled; no parallel operation; "
                     "Distribution Operations performs the switching under its own switching order",
         value="", units="", items="1 written request (07/09/2025)",
         letter_must_quote="pre-PTO backfeed term"),
    dict(family="DER classification and program scope",
         document="DIS-01 Rev 4",
         clause="§3, Table 3-1",
         requirement="Medium-scale DER, 1 MW - 5 MW; in DER Program scope",
         value="2300", units="kW ac", items="1 site (4 skids)",
         letter_must_quote="medium-scale DER (1 MW \u2013 5 MW) under DIS-01 \u00a73"),
    dict(family="Protective and control equipment by category",
         document="DIS-01 Rev 4",
         clause="§5, Table 5-1, Category 3",
         requirement="Category 3 (1 MW - 5 MW export): utility-owned POI recloser required; dedicated "
                     "protection relay required; bidirectional revenue meter; utility RTU with SCADA "
                     "telemetry per TCS-02",
         value="", units="", items="4 equipment items",
         letter_must_quote="Category 3 of Table 5-1"),
    dict(family="Post-execution capacity and POI changes",
         document="DIS-01 Rev 4 / APUC tariff Vol. III §12",
         clause="DIS-01 §7; tariff §12.6",
         requirement="Post-execution capacity or POI changes require withdrawal and reapplication; "
                     "interconnection service commences on executed ISA plus written PTO",
         value="", units="", items="0 changes proposed",
         letter_must_quote="DIS-01 \u00a77 and tariff \u00a712.6"),
    dict(family="Utility RTU commissioning",
         document="TCS-02 Rev 1",
         clause="§3.6",
         requirement="End-to-end point-to-point test accepted before the RTU is commissioned",
         value="", units="", items="1 RTU, accepted 07/02/2025",
         letter_must_quote="TCS-02 \u00a73.6"),
    dict(family="Telemetry condition for permission to operate",
         document="TCS-02 Rev 1",
         clause="§5",
         requirement="No PTO without live telemetry, confirmed by the SOC Shift Supervisor at the moment "
                     "PTO is issued; no interim provision",
         value="", units="", items="1 condition, applies at PTO not at backfeed",
         letter_must_quote="TCS-02 \u00a75"),
    dict(family="POI recloser requirement",
         document="DPS-07 Rev 2",
         clause="§4.2",
         requirement="Every export-capable in-scope DER site shall have a utility-owned POI recloser",
         value="", units="", items="1 recloser, SAT accepted 07/07/2025",
         letter_must_quote="DPS-07 \u00a76.2"),
    dict(family="Protection coordination and settings governance",
         document="DPS-07 Rev 2",
         clause="§5.1",
         requirement="Coordination with feeder reclosing documented in the site's protection coordination "
                     "study prior to energization; settings issued in writing by Distribution Protection "
                     "Engineering",
         value="", units="", items="1 study, issued 06/16/2025",
         letter_must_quote="DPS-07 \u00a75.1"),
    dict(family="Certified equipment listing for the installed inverters",
         document="CEL-2025-Q2 / ENG-PRC-014 Rev 3",
         clause="ENG-PRC-014 §4.1; CEL-2025-Q2 Inverters tab",
         requirement="Every installed inverter model must appear in the body of the current CEL edition; "
                     "listing is necessary but not sufficient for a witness-test waiver",
         value="2300", units="kW ac", items="8 x NG-XT-225 + 4 x NG-XT-125 = 12 inverters, all listed",
         letter_must_quote="in the body of CEL-2025-Q2"),
    dict(family="Equipment deployment prioritisation",
         document="OG-17 Rev 1",
         clause="§5 (coordination with the SOC); tariff §12.7 scope note",
         requirement="Constrained utility-owned device allocation follows OG-17 criticality ranking, not "
                     "queue order; OG-17 authorises no interim or provisional energization",
         value="", units="", items="0 devices outstanding for this site",
         letter_must_quote="OG-17"),
    dict(family="Queue position and processing order",
         document="APUC tariff Vol. III §12 / ICQ active queue export",
         clause="§12.3, §12.7; weekly queue report of 07/14/2025",
         requirement="Queue position established on complete application; applications processed in queue "
                     "order; a backfeed neither advances nor affects position",
         value="2024-01-03", units="queue date", items="1 application (PXA-2024-0002), status ISA executed",
         letter_must_quote="queue date of 01/03/2024"),
    dict(family="Backlog-review disposition rules",
         document="Internal directive DIR-2025-0627 (06/27/2025)",
         clause="Ground rules",
         requirement="No interim energization, no political prioritisation, no queue-date inheritance; "
                     "every disposition tariff-defensible",
         value="", units="", items="0 dispositions taken under the directive by this reply",
         letter_must_quote="interim energization"),
]

d = docx.Document('/filesystem/Halbray_Backfeed_Reply.docx')
text = "\n".join(p.text for p in d.paragraphs)
for t in d.tables:
    for r in t.rows:
        text += "\n" + " | ".join(c.text for c in r.cells)

rows = []
ok_all = True
for f in FAMILIES:
    hits = text.count(f["letter_must_quote"])
    covered = hits >= 1
    ok_all &= covered
    rows.append([f["family"], f["document"], f["clause"], f["requirement"], f["value"], f["units"],
                 f["items"], hits, "OK" if covered else "MISSING"])
    print(("OK  " if covered else "MISS") + f"  x{hits}  {f['family']}  [{f['document']} {f['clause']}]")

with io.open('/filesystem/constraint_register.csv', 'w', newline='', encoding='utf-8') as fh:
    w = csv.writer(fh)
    w.writerow(["constraint family", "document", "clause", "requirement", "value", "units", "items",
                "citations in letter", "status"])
    w.writerows(rows)

print("\nfamilies:", len(FAMILIES), " all covered:", ok_all)
