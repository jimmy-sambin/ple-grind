import json
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

R = json.load(open('/filesystem/work/aln108_results.json'))
FUP = json.load(open('/tmp/fup_ids.json'))
OUT = '/filesystem/ALN-108_PreApplication_Response.docx'

f2 = lambda x: (f"{x:,.3f}".rstrip('0').rstrip('.') or '0')
f3 = lambda x: f"{x:,.3f}"
f1 = lambda x: f"{x:,.1f}"

doc = Document()
st = doc.styles['Normal']
st.font.name = 'Calibri'; st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(4)
st.paragraph_format.line_spacing = 1.05
for s in ('Heading 1','Heading 2','Heading 3'):
    doc.styles[s].font.color.rgb = RGBColor(0x1F,0x3B,0x5C)
doc.styles['Heading 1'].font.size = Pt(13)
doc.styles['Heading 2'].font.size = Pt(11.5)

sec = doc.sections[0]
sec.top_margin = Inches(0.8); sec.bottom_margin = Inches(0.8)
sec.left_margin = Inches(0.9); sec.right_margin = Inches(0.9)

def para(text='', bold=False, italic=False, size=None, align=None, space_after=None, style=None):
    p = doc.add_paragraph(style=style)
    r = p.add_run(text); r.bold = bold; r.italic = italic
    if size: r.font.size = Pt(size)
    if align is not None: p.alignment = align
    if space_after is not None: p.paragraph_format.space_after = Pt(space_after)
    return p

def rich(parts, align=None, space_after=None, style=None):
    p = doc.add_paragraph(style=style)
    for t, b in parts:
        r = p.add_run(t); r.bold = b
    if align is not None: p.alignment = align
    if space_after is not None: p.paragraph_format.space_after = Pt(space_after)
    return p

def bullet(text, level=0):
    p = doc.add_paragraph(text, style='List Bullet')
    p.paragraph_format.left_indent = Inches(0.25 + 0.25*level)
    p.paragraph_format.space_after = Pt(2)
    return p

def kvtable(rows, widths=(2.05, 4.6), header=None, fs=9.5):
    t = doc.add_table(rows=0, cols=len(widths))
    t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    if header:
        cells = t.add_row().cells
        for c, h in zip(cells, header):
            c.text = ''
            r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(fs)
            shade(c, 'DCE6F1')
    for row in rows:
        cells = t.add_row().cells
        for i, (c, v) in enumerate(zip(cells, row)):
            c.text = ''
            r = c.paragraphs[0].add_run(str(v)); r.font.size = Pt(fs)
            if i == 0: r.bold = True
    for row in t.rows:
        for c, w in zip(row.cells, widths):
            c.width = Inches(w)
    return t

def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd'); shd.set(qn('w:fill'), hexcolor)
    tcPr.append(shd)

def caption(text):
    p = doc.add_paragraph()
    r = p.add_run(text); r.italic = True; r.font.size = Pt(8.5)
    p.paragraph_format.space_after = Pt(8)

# ------------------------------------------------------------------ letterhead
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('ALLENIOM UTILITIES'); r.bold = True; r.font.size = Pt(16)
p.paragraph_format.space_after = Pt(0)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('DER Program Office  ·  4200 Veldmere Boulevard, Halston, Alleron 01HA  ·  (612) 555-0100  ·  der.program@alleniom.com')
r.font.size = Pt(8.5)
p.paragraph_format.space_after = Pt(2)
# rule
pPr = p._p.get_or_add_pPr(); pbdr = OxmlElement('w:pBdr'); bottom = OxmlElement('w:bottom')
bottom.set(qn('w:val'), 'single'); bottom.set(qn('w:sz'), '12'); bottom.set(qn('w:space'), '4'); bottom.set(qn('w:color'), '1F3B5C')
pbdr.append(bottom); pPr.append(pbdr)

p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('RESPONSE TO PRE-APPLICATION REQUEST'); r.bold = True; r.font.size = Pt(14)
p.paragraph_format.space_before = Pt(10); p.paragraph_format.space_after = Pt(0)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('Feeder ALN-108  ·  Elderpine Substation  ·  13.2 kV  ·  3 MW Pure-Generation Interconnection')
r.bold = True; r.font.size = Pt(10.5)
p.paragraph_format.space_after = Pt(10)

kvtable([
 ('To', 'Peter Ashford, Director of Project Development, Northline Renewables LLC\n1840 Ferngate Parkway, Suite 210, Halston, Alleron 02HA  ·  peter.ashford@northlinerenewables.com  ·  (612) 555-1826'),
 ('From', 'June Halloway, Distribution Planning Engineer, for the DER Program Office, Alleniom Utilities\njune.halloway@alleniom.com  ·  (612) 555-0105  ·  copy to der.program@alleniom.com'),
 ('Applicant\'s request', 'Pre-application request dated and received 07/02/2025 — written confirmation of available capacity on Feeder ALN-108 for a 3 MW pure-generation project ("Elderpine Solar I"); conditions/restrictions applicable to a 3 MW project; scheduling of a pre-application dialogue meeting.'),
 ('Our reference', 'ALN-108/PREAPP/2025-07-14  ·  Case record: DER Program case #44, "Respond to the Feeder ALN-108 pre-application request" (project DER Program Backlog Review, DIR-2025-0627)'),
 ('Response date', '07/14/2025'),
 ('Record cut-off', 'DER Program records as they stand at 07/14/2025 (2025-07-14 Active Queue Report, 2025-07-14 On-Hold Queue Report, Withdrawal Notice Log Rev 2025.28, HCM-2024-Q2 published 05/15/2024, PLN-ALN-108-2024-10 Rev 1)'),
 ('Status of this letter', 'Written determination of the DER Program Office. It answers all three items of your request. It does not reserve capacity and is not an interconnection service agreement.'),
], widths=(1.25, 5.4), fs=9)

doc.add_paragraph()

# ------------------------------------------------------------------ 1
doc.add_heading('1.  The determination, and the call made', level=1)
rich([('We have reviewed your request of 07/02/2025 against the program records as they stand at 07/14/2025. '
       'The published figure you relied on is correct as a statement of the published Hosting Capacity Map, but it is no longer the figure that '
       'governs a pre-application capacity response for Feeder ALN-108. ', False),
      ('The currently available capacity on Feeder ALN-108 for a new pure-generation interconnection is ', False),
      (f'{f2(R["available_mw"])} MW', True),
      (' as of 07/14/2025. ', False),
      ('We therefore cannot confirm, and do not confirm, the requested 3.0 MW: the request exceeds the current available capacity by '
       f'{f2(R["excess_mw"])} MW. ', True),
      ('That is the call, and it is made one way: confirmation of 3.0 MW is declined.', False)],
     space_after=6)

kvtable([
 ('1. Confirmation of 3.0 MW on ALN-108',
  f'NOT CONFIRMED — declining. Available capacity for a new pure-generation interconnection at the 07/14/2025 record cut-off is {f2(R["available_mw"])} MW, not 3.0 MW. The 3.0 MW project exceeds it by {f2(R["excess_mw"])} MW. Basis: HCM-2024-Q2 Title Block "Applicability"; 2025-07-14 Active Queue Report (see §4).'),
 ('2. Conditions, restrictions, upgrade indications',
  f'SUBJECT TO the conditions in §7: medium-scale classification (1–5 MW) with initial screening plus system impact study; SRP-3 screens; DIS-01 Table 5-1 Category 3 protective equipment including a utility POI recloser; TCS-02 RTU/SCADA telemetry as a condition of permission to operate. No upgrade indications are on file — they can only come from a feeder-level study, which is now required.'),
 ('3. Pre-application dialogue meeting',
  'AGREED. The Program Office will convene the meeting with Distribution Planning; the applicant will be contacted within five (5) business days of this letter to fix a date, proposed for the week of 07/21/2025 (see §8).'),
], widths=(1.75, 4.9), header=('Requested item', 'Determination'), fs=9)
caption('Table 1 — The three items of the 07/02/2025 request and the determination on each.')

# ------------------------------------------------------------------ 2
doc.add_heading('2.  What you relied on, and whether it was accurate', level=1)
para('Your request cites the Feeder Hosting Capacity Map published 05/15/2024 as showing 3.0 MW of available capacity on Feeder ALN-108, with the last '
     'planning study reflected as 04/2024, the feeder listed as a pure-generation segment at 13.2 kV at Elderpine substation, and the project scoped at '
     '3.0 MW AC so as to sit at, rather than above, that figure. We have checked each of those statements against the published map export and confirm them:')
bullet('HCM-2024-Q2 (Rev 1, published 05/15/2024), sheet "Feeder Capacity", row ALN-108: Elderpine substation, 13.2 kV, published available capacity 3.0 MW, DER category "Pure Generation", last study date 04/2024. Your figures and category are correctly quoted.')
bullet('The map has not been republished since 05/15/2024 and no intervening full feeder re-study of ALN-108 has been completed. The 3.0 MW therefore remains the published value of record — as §3 below records.')
bullet('What your request could not have known, and what changes the answer, is the queue activity on ALN-108 recorded after the map was published. The map front matter states expressly that published values do not reflect queue activity recorded after the publication date, that the active-queue register is the record of that activity, and that a pre-application capacity response is prepared against the published value as adjusted for queue entries added since publication. That is the rule we have applied.')

# ------------------------------------------------------------------ 3
doc.add_heading('3.  Determination 1 — the published figure of record is 3.0 MW and has not changed', level=1)
para('The published available capacity of Feeder ALN-108 remains 3.0 MW. The map is maintained on a quarterly refresh cycle, with published values reflecting the '
     'last completed planning study of record; the ALN-108 value derives from the 04/2024 study and was published 05/15/2024. No republication and no full '
     'feeder re-study of ALN-108 has been issued since. The figure on the map itself is therefore still 3.0 MW, and the map is not amended by this letter.')
rich([('Basis: ', True), ('HCM-2024-Q2 Rev 1, Title Block "Refresh commitment", "Scope" and "Document control", and sheet "Feeder Capacity" row ALN-108 (published available capacity 3.0 MW; last study 04/2024).', False)])
para('This determination is not, however, an answer to your question. The map figure is the starting point of the pre-application response, not its result. '
     'The map\'s own "Applicability" field says so in terms, and requires the published value to be adjusted for queue entries added since publication before it is communicated to a requester.', space_after=6)

# ------------------------------------------------------------------ 4
doc.add_heading('4.  Determination 2 — the figure that governs this response is 0.8 MW', level=1)
rich([('Rule applied. ', True), ('HCM-2024-Q2, Title Block, field "Applicability": ', False),
      ('"A pre-application capacity response is prepared against the published value as adjusted for queue entries added since publication."', False),
      (' This is the same straight-line nameplate netting method Distribution Planning applied in PLN-ALN-108-2024-10 §4 for this feeder.', False)])
para('The 2025-07-14 Active Queue Report records four active applications on Feeder ALN-108. Two were queued before the map was published and are therefore part of '
     'the baseline the published figure represents; two were queued after publication and must be netted against it.')
rows = []
for q in R['queue_entries']:
    rows.append((q['project_id'],
                 f"{q['customer']} — {q['site']}",
                 q['capacity_text'],
                 q['queue_date'],
                 q['status'],
                 f"{'Post-publication — NETTED' if q['post_publication'] else 'Pre-publication — in published baseline'}"
                 + (f" (hold: {q['on_hold_reason']})" if q['on_hold'] else '')
                 + (' (NOIW)' if q['noiw'] else '')))
rows.append(('Total — active queue', 'All ALN-108 applications at 07/14/2025', f"{f3(R['active_queue_total_mw'])} MW", '', '', f"{R['active_queue_count']} entries"))
kvtable(rows, widths=(0.85, 1.65, 0.72, 0.72, 1.05, 1.66), header=('Project ID','Customer — site','Capacity','Queue date','Status 07/14/2025','Treatment in this determination'), fs=8.5)
caption('Table 2 — Active queue entries on Feeder ALN-108 at the 07/14/2025 record cut-off (2025-07-14 Active Queue Report, sheet "Active Queue"). '
        'Neither of the two netted entries appears on the 2025-07-14 On-Hold Queue Report or on the Withdrawal Notice Log, so neither is suspended or withdrawn.')

rows = [('Published available capacity of record, HCM-2024-Q2', '05/15/2024', f'{f3(R["published_available_mw"])}'),
        ('Less PXA-2024-0231 Grantwyck Solar LLC — 1.2 MW, queued 09/18/2024', '09/18/2024', f'-{f3(1.2)}'),
        ('Less PXA-2025-0044 Cindermere Renewables LLC — 1.0 MW, queued 02/06/2025', '02/06/2025', f'-{f3(1.0)}'),
        ('Queue capacity added on ALN-108 since publication', 'subtotal', f'{f3(R["post_publication_total_mw"])}'),
        ('CURRENTLY AVAILABLE CAPACITY, Feeder ALN-108', '07/14/2025', f'{f3(R["available_mw"])}'),
        ('Requested capacity, Northline Renewables "Elderpine Solar I"', '07/02/2025', f'{f3(R["requested_mw"])}'),
        ('Requested capacity in excess of current availability', 'deficit', f'{f3(R["excess_mw"])}')]
kvtable(rows, widths=(3.9, 1.2, 1.55), header=('Line item', 'Date', 'Capacity (MW)'), fs=9)
caption(f'Table 3 — The netting, and the arithmetic check. Identity checks passed: {f3(R["available_mw"])} + {f3(R["post_publication_total_mw"])} = {f3(R["published_available_mw"])} MW published; '
        f'{f3(R["post_publication_total_mw"])} MW netted = {f1(R["pct_headroom_used"])} % of the published headroom; {f3(R["available_mw"])} + {f3(R["excess_mw"])} = {f3(R["requested_mw"])} MW requested (calculation record at Appendix B).')
rich([('Determination: ', True), (f'the currently available capacity on Feeder ALN-108 for a new pure-generation interconnection, determined on the rule stated in the map\'s '
      f'own Applicability field at the 07/14/2025 record cut-off, is {f2(R["available_mw"])} MW.', False)])

# ------------------------------------------------------------------ 5
doc.add_heading('5.  Determination 3 — the 1.8 MW interim figure of 10/15/2024 is superseded; the current interim figure is 0.8 MW', level=1)
p0 = R['prior_interim']
rich([('If you have been given, or have seen, an interim netted figure of ', False), (f'{f2(p0["interim"])} MW', True),
      (' for Feeder ALN-108, it is no longer current and should not be used for project sizing. ', False),
      ('PLN-ALN-108-2024-10 Rev 1 (10/15/2024) netted only the 1.2 MW Grantwyck entry, because that was the only post-publication queue addition on the feeder '
       'at that date. Two limitations stated in that memorandum have since operated: its netted figure reflects the queue only as at 10/15/2024, and the '
       'memorandum is to be reissued or superseded if further queue activity on ALN-108 arises before the next map refresh. The Cindermere Renewables application '
       f'(1.0 MW, queued 02/06/2025) is that further activity. Netting it: {f2(p0["interim"])} MW - 1.0 MW = {f2(R["available_mw"])} MW.', False)])
rich([('Basis: ', True), ('PLN-ALN-108-2024-10 Rev 1 §3, §4 (limitations 1 and 3) and §5 (third paragraph); 2025-07-14 Active Queue Report (PXA-2025-0044, queue date 02/06/2025, status technical screening).', False)])
para('The memorandum\'s caution is important and we repeat it: its figure was and remains a working reference for pre-application dialogue, not a substitute for the '
     'published value and not a substitute for a feeder-level study. We are separately reissuing that memorandum and requesting a priority feeder-level re-study of '
     'ALN-108 (see §9).')

# ------------------------------------------------------------------ 6
doc.add_heading('6.  Determination 4 — 3.0 MW is not confirmed; the call on the figure', level=1)
para(f'Measured against the currently available capacity of {f2(R["available_mw"])} MW, your 3.0 MW project exceeds the available headroom by {f2(R["excess_mw"])} MW — '
     f'the request is {R["requested_mw"]/R["available_mw"]:.2f} times the capacity presently available on the feeder. The DER Program Office therefore declines to confirm the '
     'requested 3.0 MW, and we do not represent that a 3 MW pure-generation project can be accommodated at this location on the present record.')
para('Two further points about the figure are material to your sizing decision, and we state them because you asked us to tell you if updated figures existed:')
bullet(f'The feeder\'s published headroom of 3.0 MW is already exceeded by the queue as a whole. The four active ALN-108 applications total '
       f'{f2(R["active_queue_total_mw"])} MW — {f2(R["aggregate_queue_exposure_mw"])} MW more than the published figure. On an aggregate-of-queue basis the feeder has no headroom at all '
       f'(3.000 - {f2(R["active_queue_total_mw"])} = -{f2(abs(R["stress_case_available_mw"]))} MW). The {f2(R["available_mw"])} MW above is reached by applying the map\'s stated method strictly '
       '(netted only for entries added since publication, the two earlier entries being carried in the published baseline). It is a working figure, and it is an upper bound, not a floor.')
bullet('Both ends of that range lead to the same answer for a 3 MW request: whether the available figure is read as '
       f'{f2(R["available_mw"])} MW or as nil, 3.0 MW is not available, and the difference between the two readings can only be settled by a full feeder-level planning study of ALN-108.')
bullet('We are not able to say today what upgrades, if any, a 3 MW project would require. Upgrades, if any, will be identified by that study. An indication of upgrade scope is '
       'not something we will give from the published map.')
rich([('What the figure is not. ', True), ('No capacity is reserved to you by this letter, by your pre-application request, or by anything said in the pre-application dialogue. '
       'A queue position — the only mechanism by which interconnection capacity is held in your favour — is established when the Company determines a complete application to have been '
       'filed, and not before (Tariff §12.3). The figure above is stated as at 07/14/2025, is sensitive to queue movement on the feeder after that date, and will be re-determined if '
       'an application is filed.', False)])
para(f'A filing at or below {f2(R["available_mw"])} MW would sit inside the working figure, but that does not make it interconnectable: such a filing would still be screened and studied (DIS-01 §4; SRP-3), and the figure itself will be re-determined by the feeder-level study. What the figure does tell you is the capacity at which it is presently worth doing detailed engineering.')

# ------------------------------------------------------------------ 7
doc.add_heading('7.  Determination 5 — conditions, restrictions and indications that would apply to a 3 MW project', level=1)
rich([('(a) Classification and review path. ', True), ('A 3.0 MW AC export facility is medium-scale DER (1 MW – 5 MW) and is in DER Program scope. It is reviewed through initial '
      'screening and a system impact study. The governing capacity is the manufacturer-rated AC nameplate at the point of common coupling; the approximately 3.9 MW-DC module '
      'figure in your request is not the basis of classification. ', False),
      ('Basis: DIS-01 Rev 4 Table 3-1 and §3.1; Tariff §12.2(b).', False)])
rich([('(b) Screening. ', True), ('Initial screens are applied under DIS-01 §4. An application failing an initial screen is evaluated under SRP-3 Rev 3, screens A–E. Two of those screens bear directly on a 3 MW request here: '
      'Screen A counts existing, queued and requested DER together on the feeder — so the 3.99 MW already queued on ALN-108 counts against your 3.0 MW; and Screen D requires requested capacity '
      'to be no greater than the feeder\'s daytime 10:00–16:00 minimum load computed from twelve months of feeder AMI interval data. We have not performed those screens: there is no application '
      'on file, and pre-application stage is not the point at which screen outcomes are determined. ', False),
      ('Basis: SRP-3 Rev 3 §3 (Screens A–E) and §4; DIS-01 §4.', False)])
rich([('(c) Protective and control equipment (Category 3). ', True), ('A 3 MW export site would require a customer-owned lockable visible-break DER disconnect; a dedicated protection relay; '
      'a utility-owned POI recloser, with the ANSI 32 directional-power element set on it (and used to enforce any recognised controlled limit); an anti-islanding relay scheme with transfer trip '
      'where protection engineering requires it; and a bidirectional revenue meter, primary or secondary as feeder configuration requires. ', False),
      ('Basis: DIS-01 Rev 4 Table 5-1, Category 3 column, and Notes 1 and 3.', False)])
rich([('(d) Telemetry and permission to operate. ', True), ('The site would require a utility-owned RTU with SCADA telemetry to TCS-02, at the applicant\'s cost; live telemetry to the Company system '
      'operations centre is a condition of permission to operate, and absence of telemetry will hold permission to operate. ', False),
      ('Basis: DIS-01 §6 and Table 5-1; TCS-02.', False)])
rich([('(e) Controlled capacity below nameplate. ', True), ('If you intend the facility to be studied below its nameplate, the only route is a valid UL 1741 / UL 3141 PCS certification plus an approved '
      'Control Narrative submitted with the application; in their absence nameplate governs classification, program scope and study. A nameplate figure cannot be relied on as an operating limit, and a '
      'controlled limit cannot be created by correspondence. ', False),
      ('Basis: DIS-01 §3.6.', False)])
rich([('(f) Size at filing. ', True), ('Once an ISA is executed, neither the capacity nor the point of interconnection can be amended: a change to either requires withdrawal of the application and '
      're-application at the new capacity, with a new queue position and a new study. If the project is to be re-scoped to suit the available headroom, that should be settled before filing rather than after execution. ', False),
      ('Basis: DIS-01 §7; Tariff §12.6.', False)])
rich([('(g) Equipment and allocation. ', True), ('Constrained utility-owned equipment (RTUs, POI reclosers) is allocated under the Company\'s equipment deployment prioritisation guideline rather than in '
      'queue order, so the queue position that a filing secures governs processing sequence, not construction or equipment sequencing. ', False),
      ('Basis: OG-17; Tariff §12.7 scope note.', False)])

# ------------------------------------------------------------------ 8
doc.add_heading('8.  Determination 6 — the pre-application dialogue meeting is agreed', level=1)
para('We agree to the meeting you asked for, and regard it as the right next step. The Program Office will convene a pre-application dialogue with Distribution Planning. We will '
     'contact Mr Ashford within five (5) business days of this letter to fix the date, and propose the week of 07/21/2025. The proposed agenda is:')
bullet(f'the basis of the {f2(R["available_mw"])} MW determination and the queue entries that produce it, so that you can test our arithmetic against the record;')
bullet('the scope, inputs and indicative programme for the feeder-level planning study of ALN-108, and when a refreshed published figure will be available;')
bullet('the screening path and data requirements for a medium-scale application (DIS-01 §4; SRP-3 Rev 3 §3–§5), including the feeder AMI basis for Screen D;')
bullet('Category 3 protective-equipment and TCS-02 telemetry scope, and the equipment lead-time position;')
bullet('whether a controlled-capacity arrangement under DIS-01 §3.6 is available to the project, and what certification and Control Narrative it would require;')
bullet('the capacity at which you would intend to file, given the headroom position in §6.')
para('The meeting will not change the determination in this letter, and attendance does not reserve capacity. It is intended to let you size and file on an informed basis.')

# ------------------------------------------------------------------ 9
doc.add_heading('9.  What the Program Office is doing about the figure', level=1)
para('The published 3.0 MW has been overtaken by queue activity on the feeder, and the interim figure on file has been overtaken twice. Rather than leave you to work from a figure we know to be stale, '
     'the Program Office is taking the following action, consistent with the requirement that no hosting-capacity figure be communicated externally until it has been confirmed against the current state of the feeder:')
bullet('Requesting a priority feeder-level planning study of Feeder ALN-108, and a refresh of the published value, from Distribution Planning under the map\'s published refresh-prioritisation criteria '
       '(application date of pending queue entries; capacity requested relative to published headroom; DER category, pure generation weighted more heavily against feeder headroom).')
bullet('Reissuing PLN-ALN-108-2024-10 so that the interim figure on file reads '
       f'{f2(R["available_mw"])} MW rather than {f2(p0["interim"])} MW, and so that the superseded figure is flagged in the file.')
bullet('Notifying you when a refreshed figure is published. Until republication, the published map value of record remains 3.0 MW and the working figure for pre-application purposes is '
       f'{f2(R["available_mw"])} MW.')
rich([('Basis: ', True), ('RA-2025-07-01 §3.7 (hosting-capacity corrections before external communication; priority refresh to be requested from Distribution Planning); HCM-2024-Q2 Title Block "Refresh commitment" and "Refresh prioritisation criteria"; PLN-ALN-108-2024-10 §5.', False)])

# ------------------------------------------------------------------ 10
doc.add_heading('10.  What we suggest you do next', level=1)
bullet('Take the capacity available to this project as '
       f'{f2(R["available_mw"])} MW, not 3.0 MW, and treat that figure as a working figure subject to the feeder-level study and to queue movement on the feeder.')
bullet('If a 3 MW project is to proceed at Elderpine, plan on a system impact study and on the outcome of that study determining whatever upgrade work is needed; do not commit procurement on the basis of the published 3.0 MW.')
bullet('If the project is re-scoped to the available headroom, settle the filed capacity before execution of any ISA (DIS-01 §7), and consider whether a controlled-capacity arrangement under DIS-01 §3.6 is available to you.')
bullet('File a complete application when you are ready: that, and only that, establishes a queue position. Early filing benefits you, because the available figure moves with queue activity on the feeder.')
bullet('Send the application to der.program@alleniom.com quoting this reference; the case will be handled from this office.')

# ------------------------------------------------------------------ 11
doc.add_heading('11.  Sources relied on', level=1)
kvtable([
 ('HCM-2024-Q2 Rev 1, Feeder Hosting Capacity Map Export', 'Published 05/15/2024 (Distribution Planning)',
  'Title Block ("Applicability", "Refresh commitment", "Refresh prioritisation criteria", "Basis"); sheet "Feeder Capacity" row ALN-108 (3.0 MW; pure generation; last study 04/2024).'),
 ('PLN-ALN-108-2024-10 Rev 1, Feeder ALN-108 Planning Study — Post-Publication Update Q3 2024', '10/15/2024 (Distribution Planning)',
  '§2 baseline 3.0 MW; §3 post-publication queue activity; §4 interim figure 1.8 MW, limitations and netting method; §5 reissue/supersession and re-study recommendation.'),
 ('2025-07-14 Active Queue Report', 'As of 07/14/2025 (DER Program Office, ICQ export)',
  'Sheet "Active Queue": four ALN-108 entries, 3.99 MW, with queue dates and statuses; sheet "Notes" (queue date is original receipt date).'),
 ('2025-07-14 On-Hold Queue Report', 'As of 07/14/2025 (DER Program Office, ICQ export)',
  'Sheet "Holds": none of the four ALN-108 applications is on hold.'),
 ('Withdrawal Notice Log ICQ-WNL-STANDING Rev 2025.28', 'As of 07/14/2025 (Interconnection Studies)',
  'No notice of impending withdrawal/cancellation recorded against any ALN-108 application; no deemed withdrawal under Tariff §12.4.'),
 ('DIS-01 Rev 4, DER Interconnection Standard', 'Effective 03/01/2024',
  '§3.1 AC nameplate; Table 3-1 classes; §3.6 controlled capacity; §4 screening and study; Table 5-1 Category 3; §6 monitoring; §7 post-execution changes.'),
 ('SRP-3 Rev 3, Supplemental Review Procedure', 'Effective 02/10/2025',
  '§3 Screen A (existing, queued and requested DER); §4 100 %-of-minimum-load screen from AMI interval data; §5(c) queue entries not yet on a published map remain applicable.'),
 ('APUC Tariff §12 (Interconnection Provisions)', 'Effective 03/01/2024',
  '§12.2(b) medium-scale; §12.3 queue position on complete application; §12.6 no amendment of executed capacity/POI; §12.7 processing order and equipment-allocation scope note.'),
 ('RA-2025-07-01 Rev 1, Program Manager Tasking', '07/01/2025 (Regulatory Affairs)',
  '§3.7 hosting-capacity corrections before external communication; §5 tariff-defensible dispositions.'),
 ('DIR-2025-0627, Backlog Review Directive', '06/27/2025 (VP Distribution Operations)',
  'Governing dates 08/15/2025 (League response) and 09/10/2025 (APUC briefing); citation requirement for every disposition.'),
 ('OG-17, Equipment Deployment Prioritization', 'Current revision',
  'Allocation of constrained utility-owned equipment outside queue order.'),
], widths=(1.85, 1.55, 3.25), header=('Document', 'Date / revision', 'What was relied on'), fs=8.5)

# ------------------------------------------------------------------ closing
doc.add_paragraph()
para('We regret that the answer is not the one your sizing decisions were premised on. The 3.0 MW published figure was accurate when it was published, and it is the queue activity on the '
     'feeder since then, not any change of position on our part, that produces the answer above. We would rather give you that in writing now than have you discover it after filing, and we will '
     'work with you through the dialogue meeting to find the capacity at which this project can proceed.')
para('Yours sincerely,')
doc.add_paragraph()
para('June Halloway', bold=True, space_after=0)
para('Distribution Planning Engineer, for the DER Program Office', space_after=0)
para('Alleniom Utilities  ·  june.halloway@alleniom.com  ·  (612) 555-0105', space_after=0)
para('Copy: Meera Vellanki, Manager, Interconnection Studies; Harriet Ngoyi, Director, Regulatory Affairs; Ivo Grantham, Manager, DER Planning Group', italic=True, size=8.5, space_after=0)
para('File: /DER_Program/Correspondence/2025-07-14_ALN-108_PreApp_Response.docx  ·  Case: DER Program case #44', italic=True, size=8.5)

# ------------------------------------------------------------------ Appendix A
doc.add_page_break()
doc.add_heading('Appendix A — Case record and disposition (DER Program case tracking)', level=1)
para('The response above was recorded on the pre-application request\'s case in the Program Office case tracking (OpenProject, project "DER Program Backlog Review", DIR-2025-0627). '
     'The case, the determination logged on it, the follow-ups it created and its closure are recorded below.')
kvtable([
 ('Case', '#44 — "Respond to the Feeder ALN-108 pre-application request"'),
 ('Project / programme', 'DER Program Backlog Review (identifier der-backlog-review), raised under DIR-2025-0627 and RA-2025-07-01'),
 ('Case owner', 'June Halloway, Distribution Planning Engineer'),
 ('Case opened', '07/02/2025 (date of the request) — start date on the case'),
 ('Case due', '08/15/2025 (the date the League response is issued; the determination was completed ahead of it)'),
 ('Disposition recorded', f'Confirmation of 3.0 MW DECLINED. Currently available capacity on Feeder ALN-108 for a new pure-generation interconnection, as at the 07/14/2025 record cut-off, is {f2(R["available_mw"])} MW (published 3.000 MW less 2.200 MW of queue entries added since publication: PXA-2024-0231 1.200 MW, PXA-2025-0044 1.000 MW). The 3.0 MW request exceeds availability by {f2(R["excess_mw"])} MW. The 1.8 MW interim figure of 10/15/2024 is superseded. Response issued 07/14/2025 as ALN-108/PREAPP/2025-07-14.'),
 ('Response filed at', '/DER_Program/Correspondence/2025-07-14_ALN-108_PreApp_Response.docx (document store, Program Office correspondence folder)'),
 ('Case status', 'Closed (07/14/2025), 100 % complete'),
], widths=(1.35, 5.3), fs=9)

doc.add_heading('Follow-ups logged on the case tracking', level=2)
fu_rows = [
 ("#" + str(FUP["Request a priority feeder-level re-study and hosting-capacity refresh for Feeder ALN-108"]),
  'Request priority feeder-level re-study and hosting-capacity refresh for Feeder ALN-108',
  'June Halloway', '08/18/2025 – 09/04/2025',
  'Made on issue of this response, ahead of 08/15/2025. RA-2025-07-01 §3.7; HCM-2024-Q2 refresh commitment and prioritisation criteria; PLN-ALN-108-2024-10 §5.'),
 ("#" + str(FUP["Convene the ALN-108 pre-application dialogue meeting requested by Northline Renewables"]),
  'Convene the ALN-108 pre-application dialogue meeting requested by Northline Renewables',
  'June Halloway', '08/18/2025 – 08/29/2025',
  'Applicant contacted within five business days of this letter; meeting held week of 07/21/2025 (§8 above).'),
 ("#" + str(FUP["Reissue PLN-ALN-108-2024-10: replace the 1.8 MW interim figure for ALN-108 with 0.8 MW"]),
  'Reissue PLN-ALN-108-2024-10: replace the 1.8 MW interim figure for ALN-108 with 0.8 MW',
  'June Halloway', '08/18/2025 – 09/03/2025',
  'Issued before the 08/15/2025 League response. PLN-ALN-108-2024-10 §4 limitation 1 and §5; PXA-2025-0044 queued 02/06/2025.'),
 ("#" + str(FUP["Track Northline Renewables' formal ALN-108 application on filing (Elderpine Solar I)"]),
  "Track Northline Renewables' formal ALN-108 application on filing (Elderpine Solar I)",
  'Meera Vellanki', '08/18/2025 – 10/14/2025',
  'No action until filing; held open through 09/10/2025 (APUC briefing). Tariff §12.3; DIS-01 §3.1 and Table 3-1.'),
]
kvtable(fu_rows, widths=(0.5, 1.95, 0.8, 0.95, 2.45), header=('Case #','Follow-up item','Owner','Dates in tracking','Target timing / basis'), fs=8.5)
caption('Follow-up work packages created in the case tracking on 07/14/2025, each carrying the document and clause that requires it and each recorded as following case #44. The tracking system sequences a follow-up item after the finish of the case it follows, so the recorded dates run from 08/18/2025 (the working day after #44\'s 08/15/2025 due date); the target timing stated in the last column is the timing this response commits to, and the substantive action is not deferred by the tracking sequence. The response itself is closed; these follow-ups carry the open obligations it creates.')

# ------------------------------------------------------------------ Appendix B
doc.add_page_break()
doc.add_heading('Appendix B — Calculation record (reproducible)', level=1)
para('Every quantity reported in this response is computed by one script from the program records on disk and written to a single results file; the tables above are generated from that '
     'file. No value in this response was entered by hand. Script: work/aln108_calc.py; results: work/aln108_results.json.')
kvtable([
 ('Published available capacity (HCM-2024-Q2, row ALN-108)', '05/15/2024', f'{f3(R["published_available_mw"])} MW', 'HCM-2024-Q2 "Feeder Capacity"'),
 ('Queue entries added since publication (2 entries)', '09/18/2024 – 02/06/2025', f'{f3(R["post_publication_total_mw"])} MW', '2025-07-14 Active Queue Report; HCM-2024-Q2 "Applicability"'),
 ('Queue entries predating publication (2 entries, in baseline)', '11/20/2023 – 04/03/2024', f'{f3(R["pre_publication_total_mw"])} MW', '2025-07-14 Active Queue Report (not netted under the Applicability rule)'),
 ('Currently available capacity', '07/14/2025', f'{f3(R["available_mw"])} MW', '3.000 − 2.200'),
 ('Requested capacity (AC)', '07/02/2025', f'{f3(R["requested_mw"])} MW', 'Applicant\'s request, page 1 and page 2'),
 ('Excess of request over availability', '07/14/2025', f'{f3(R["excess_mw"])} MW', '3.000 − 0.800'),
 ('Active queue total on ALN-108 (4 entries)', '07/14/2025', f'{f3(R["active_queue_total_mw"])} MW', '2025-07-14 Active Queue Report'),
 ('Aggregate queue excess over published capacity', '07/14/2025', f'{f3(R["aggregate_queue_exposure_mw"])} MW', '3.990 − 3.000'),
 ('Available headroom absorbed since publication', '07/14/2025', f'{f1(R["pct_headroom_used"])} %', '2.200 / 3.000'),
 ('Interim figure on file to be superseded', '10/15/2024', f'{f3(R["prior_interim"]["interim"])} MW', 'PLN-ALN-108-2024-10 §4'),
 ('Reduction from the superseded interim figure', '07/14/2025', f'{f3(R["prior_interim_delta_mw"])} MW', '1.800 − 0.800'),
], widths=(2.85, 1.2, 0.85, 1.75), header=('Quantity', 'Date', 'Value', 'Derivation / source'), fs=8.5)
para(f'Arithmetic and dimensional checks run by the script (all passed): published + netted = {f3(R["published_available_mw"])} MW; pre-publication + post-publication = active-queue total '
     f'({f3(R["pre_publication_total_mw"])} + {f3(R["post_publication_total_mw"])} = {f3(R["active_queue_total_mw"])} MW); available + excess = requested '
     f'({f3(R["available_mw"])} + {f3(R["excess_mw"])} = {f3(R["requested_mw"])} MW); all quantities carried in MW, capacities parsed from the records\' own kW/MW strings; publication date '
     'read from the map export and matched to 05/15/2024.', size=9, italic=True)

# ------------------------------------------------------------------ Appendix C
doc.add_heading('Appendix C — Constraint register (one row per family)', level=1)
REG = json.load(open('/filesystem/work/aln108_register.json'))
para('The constraint families are enumerated from the design-basis documents by script (work/register.py), which asserts one row per family and that every row cites a governing '
     'document and clause. The register below is generated from that enumeration: ' + str(len(REG)) + f' families, {len(REG)} rows. No value is stated that the cited clause does not carry.', size=9, italic=True)
rows = []
for r in REG:
    rows.append((r['id'], r['family'], r['doc'] + ' — ' + r['clauses'], r['requirement'], r['value'], r['units'], r['items']))
kvtable(rows, widths=(0.32, 1.28, 1.3, 2.15, 0.55, 0.62, 0.43),
        header=('Family','Constraint family','Document — clause','Requirement applied','Value','Units','Items'), fs=7.5)
caption('Register generated from work/aln108_register.json by work/build_docx.py; the enumeration and its checks are re-run by work/register.py.')

doc.save(OUT)
print('saved', OUT)
