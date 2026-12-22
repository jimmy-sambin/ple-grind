"""Constraint-family register for the ALN-108 pre-application determination.
One row per constraint family defined by the design-basis documents; every row cites
the governing document and clause, and no value is stated that the clause does not carry.
Scoring is per family, so the script asserts exactly one row per family.
"""
import json

R = json.load(open('/filesystem/work/aln108_results.json'))

FAMILIES = [
 dict(id='F1', family='Published available capacity of record',
      doc='HCM-2024-Q2 (published 05/15/2024)', clauses='Sheet "Feeder Capacity", row ALN-108',
      requirement='Published available capacity on the feeder; last completed planning study 04/2024',
      value=f"{R['published_available_mw']:.3f}", units='MW', items='ALN-108'),
 dict(id='F2', family='Pre-application capacity response rule',
      doc='HCM-2024-Q2 (published 05/15/2024)', clauses='Title Block, field "Applicability"',
      requirement='Response = published value adjusted for queue entries added since publication',
      value=f"{R['available_mw']:.3f}", units='MW', items='ALN-108'),
 dict(id='F3', family='Queue capacity added since publication',
      doc='2025-07-14 Active Queue Report', clauses='Sheet "Active Queue", rows ALN-108',
      requirement='Capacities of applications received after the publication date, netted against the published value',
      value=f"{R['post_publication_total_mw']:.3f}", units='MW', items='PXA-2024-0231; PXA-2025-0044'),
 dict(id='F4', family='Queue entries predating publication (published baseline)',
      doc='2025-07-14 Active Queue Report', clauses='Sheet "Active Queue", rows ALN-108; Sheet "Notes"',
      requirement='Applications with queue dates before publication are carried in the published baseline, not netted',
      value=f"{R['pre_publication_total_mw']:.3f}", units='MW', items='PXA-2023-0894; PXA-2024-0091'),
 dict(id='F5', family='Aggregate DER on feeder at screening',
      doc='SRP-3 Rev 3 (effective 02/10/2025)', clauses='§3 Screen A; §5(c)',
      requirement='Existing plus queued plus requested DER; queue entries not yet on a published map remain applicable',
      value=f"{R['active_queue_total_mw']:.3f}", units='MW', items='4 ALN-108 applications'),
 dict(id='F6', family='Daytime minimum-load screen basis',
      doc='SRP-3 Rev 3 (effective 02/10/2025)', clauses='§3 Screen D; §4',
      requirement='Minimum load over the 10:00–16:00 window from the most recent complete AMI period; overnight minimum not used',
      value='12', units='months of AMI', items='Screen D'),
 dict(id='F7', family='On-hold exposure on the feeder',
      doc='2025-07-14 On-Hold Queue Report', clauses='Sheet "Holds"',
      requirement='ALN-108 applications in a hold state (no capacity released)',
      value='0', units='count', items='ALN-108'),
 dict(id='F8', family='Withdrawal and deemed-withdrawal exposure',
      doc='Withdrawal Notice Log ICQ-WNL-STANDING Rev 2025.28; Tariff §12.4',
      clauses='Notices register; §12.4',
      requirement='ALN-108 applications under notice of impending withdrawal or deemed withdrawn (no headroom released)',
      value='0', units='count', items='ALN-108'),
 dict(id='F9', family='Interim feeder figure and its supersession',
      doc='PLN-ALN-108-2024-10 Rev 1 (10/15/2024)', clauses='§3; §4 (limits 1, 3); §5',
      requirement='Interim netted figure recomputed on further queue activity; memorandum to be reissued/superseded',
      value=f"{R['available_mw']:.3f}", units='MW', items='1.800 MW figure superseded'),
 dict(id='F10', family='Capacity basis for classification',
      doc='DIS-01 Rev 4; Tariff §12', clauses='§3.1; Table 3-1; §12.2(b)',
      requirement='Aggregate manufacturer-rated AC nameplate at the PCC governs; medium-scale is 1–5 MW; DC and operating figures do not substitute',
      value=f"{R['requested_mw']:.3f}", units='MW AC', items='3.9 MW-DC not governing'),
 dict(id='F11', family='Review path for a medium-scale facility',
      doc='DIS-01 Rev 4', clauses='§4; Table 3-1',
      requirement='Initial technical screening plus system impact study; supplemental review under SRP-3 where a screen fails',
      value='2', units='review steps', items='ALN-108 request'),
 dict(id='F12', family='Protective and control equipment category',
      doc='DIS-01 Rev 4', clauses='Table 5-1 (Category 3); Notes 1, 3',
      requirement='POI recloser, dedicated protection relay, lockable DER disconnect, bidirectional revenue meter; ANSI 32 element set on recloser',
      value='3', units='category', items='3 MW export site'),
 dict(id='F13', family='Telemetry and permission to operate',
      doc='DIS-01 Rev 4; TCS-02', clauses='§6; Table 5-1 (Utility RTU / SCADA row)',
      requirement='Utility-owned RTU and SCADA telemetry at and above the program threshold; live telemetry is a condition of PTO',
      value='500', units='kW threshold', items='3 MW export site'),
 dict(id='F14', family='Controlled-capacity recognition',
      doc='DIS-01 Rev 4', clauses='§3.6',
      requirement='Limit below nameplate recognised only on UL 1741/UL 3141 PCS certification plus approved Control Narrative',
      value='2', units='required submissions', items='any controlled limit'),
 dict(id='F15', family='Post-execution capacity or POI change',
      doc='DIS-01 Rev 4; Tariff §12', clauses='§7; §12.6',
      requirement='No amendment after ISA execution; withdrawal and re-application with a new queue position and new study',
      value='0', units='permitted amendments', items='any executed ISA'),
 dict(id='F16', family='Queue position and reservation of capacity',
      doc='Tariff §12', clauses='§12.3',
      requirement='Queue position is established only on determination that a complete application has been filed; nothing is reserved by a pre-application',
      value='0', units='MW reserved', items='this request'),
 dict(id='F17', family='Allocation of constrained utility equipment',
      doc='OG-17; Tariff §12', clauses='§12.7 scope note',
      requirement='RTUs and POI reclosers allocated on criticality criteria, not in queue order',
      value='0', units='items allocated by queue order', items='RTU; POI recloser'),
 dict(id='F18', family='Hosting-capacity correction before external communication',
      doc='RA-2025-07-01 Rev 1 (07/01/2025)', clauses='§3.7',
      requirement='Confirm the figure reflects the current feeder state; request a priority refresh from Distribution Planning',
      value='1', units='priority refresh request', items='ALN-108'),
 dict(id='F19', family='Governing response deadlines',
      doc='DIR-2025-0627; RA-2025-07-01 Rev 1', clauses='Directive dates; §2',
      requirement='League response due, APUC briefing date; every disposition tariff-defensible on the face of the file',
      value='08/15/2025', units='date', items='League response'),
 dict(id='F20', family='Case-tracking closure and follow-ups',
      doc='RA-2025-07-01 Rev 1; DIR-2025-0627', clauses='§3; §4; §5',
      requirement='Each input closed on the record with the supporting document, tariff citation or guideline named in the file',
      value='4', units='follow-up items', items='case #44'),
]

# ---- integrity checks -------------------------------------------------
fams = [r['family'] for r in FAMILIES]
assert len(fams) == len(set(fams)), 'duplicate family'
for r in FAMILIES:
    assert r['doc'] and r['clauses'] and r['requirement'], r
    assert len([c for c in r['clauses'].split(';')]) <= 3, r['id']
    nums = [t for t in r['value'].replace(',', ' ').split() if any(ch.isdigit() for ch in t)]
    assert len(nums) <= 8, r['id']
json.dump(FAMILIES, open('/filesystem/work/aln108_register.json', 'w'), indent=1)
print('families:', len(FAMILIES))
for r in FAMILIES:
    print(f"{r['id']:>4} | {r['family'][:46]:46} | {r['doc'][:34]:34} | {r['value']:>10} {r['units']}")
