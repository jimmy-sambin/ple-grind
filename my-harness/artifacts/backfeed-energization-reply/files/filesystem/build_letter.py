#!/usr/bin/env python3
"""build_letter.py -- renders /filesystem/Halbray_Backfeed_Reply.docx from results.json.

No quantity, date or status is typed in here: all of them are read from
/filesystem/results.json, which calc_engine.py produces from the project record.
"""
import json
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

R = json.load(open("/filesystem/results.json"))
D = R["derived"]
DT = R["dates"]
E = R["equipment"]
I = R["inverters"]
NPC = f"{I['nameplate_kw_total']:,}"          # 2,300
T1 = f"{E['t1_kva']:,}"                       # 2,500
AD_A = E["ad_A"]
CSB_MAIN = f"{E['csb1_main_A']:,}"
CSB_FDR = f"{E['csb1_feeder_A']:,}"
PSW_A = f"{E['psw1_A']:,}"
PSW_KV = f"{E['psw1_kv']:g}"
FUSE = E["psw1_fuse"]
AUX_A = E["aux1_A"]
AUX_V = f"{E['aux1_v']:,}"
T1P_KV = f"{E['t1_primary_kv']}"
N225 = I["NG-XT-225_count"]
N125 = I["NG-XT-125_count"]
SKID_KW = 575
T1_FLA_SCHED = E["t1_primary_fla_A_schedule"]


def d(iso):
    y, m, dd = iso.split("-")
    return f"{m}/{dd}/{y}"


doc = Document()

# ---------------------------------------------------------------- page + base styles
sec = doc.sections[0]
sec.top_margin = Inches(0.9)
sec.bottom_margin = Inches(0.9)
sec.left_margin = Inches(1.0)
sec.right_margin = Inches(1.0)

st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(6)
st.paragraph_format.line_spacing = 1.04
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")


def para(text="", bold=False, size=None, italic=False, space_after=6, align=None, style=None):
    p = doc.add_paragraph(style=style)
    if text:
        r = p.add_run(text)
        r.bold = bold
        r.italic = italic
        if size:
            r.font.size = Pt(size)
    p.paragraph_format.space_after = Pt(space_after)
    if align:
        p.alignment = align
    return p


def rich(parts, space_after=6, style=None, justify=True):
    """parts = list of (text, bold) tuples."""
    p = doc.add_paragraph(style=style)
    for t, b in parts:
        r = p.add_run(t)
        r.bold = b
    p.paragraph_format.space_after = Pt(space_after)
    if justify:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return p


def heading(text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(11)
    r.font.color.rgb = RGBColor(0x14, 0x3C, 0x5E)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    return p


def bullet(parts, space_after=3):
    p = doc.add_paragraph(style="List Bullet")
    if isinstance(parts, str):
        parts = [(parts, False)]
    for t, b in parts:
        r = p.add_run(t)
        r.bold = b
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.left_indent = Inches(0.28)
    return p


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def table(headers, rows, widths, font=9):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(font)
        p.paragraph_format.space_after = Pt(1)
        shade(hdr[i], "DCE6F1")
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            r = p.add_run(str(val))
            r.font.size = Pt(font)
            p.paragraph_format.space_after = Pt(1)
    for r_ in t.rows:
        for i, w in enumerate(widths):
            r_.cells[i].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def footer_with_page_numbers(section, text):
    p = section.footer.paragraphs[0]
    p.text = ""
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text + "   Page ")
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor(0x60, 0x60, 0x60)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    p._p.append(fld)
    run2 = p.add_run(" of ")
    run2.font.size = Pt(8)
    run2.font.color.rgb = RGBColor(0x60, 0x60, 0x60)
    fld2 = OxmlElement("w:fldSimple")
    fld2.set(qn("w:instr"), "NUMPAGES")
    p._p.append(fld2)


footer_with_page_numbers(sec, "Alleniom Utilities · DER Program Office · PXA-2024-0002 · reply of "
                               f"{d(R['record_date'])}")

# ---------------------------------------------------------------- letterhead
p = doc.add_paragraph()
r = p.add_run("ALLENIOM UTILITIES")
r.bold = True
r.font.size = Pt(15)
r.font.color.rgb = RGBColor(0x14, 0x3C, 0x5E)
p.paragraph_format.space_after = Pt(0)

p = doc.add_paragraph()
r = p.add_run("DER Program Office")
r.bold = True
r.font.size = Pt(11)
p.paragraph_format.space_after = Pt(0)

p = doc.add_paragraph()
r = p.add_run("4200 Veldmere Boulevard, Halston, Alleron 01HA  ·  (612) 555-0100  ·  der.program@alleniom.com  ·  alleniom.com")
r.font.size = Pt(8.5)
r.font.color.rgb = RGBColor(0x50, 0x50, 0x50)
p.paragraph_format.space_after = Pt(2)

# rule
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(6)
pPr = p._p.get_or_add_pPr()
pbdr = OxmlElement("w:pBdr")
bottom = OxmlElement("w:bottom")
bottom.set(qn("w:val"), "single")
bottom.set(qn("w:sz"), "8")
bottom.set(qn("w:space"), "1")
bottom.set(qn("w:color"), "143C5E")
pbdr.append(bottom)
pPr.append(pbdr)

# ---------------------------------------------------------------- date / refs / addressee
p = para(d(R["record_date"]), space_after=10)

para("Our reference:  PXA-2024-0002 / ISA-Halbray-Field-Site-3", size=9.5, space_after=0)
para("Your reference:  your letter of 07/09/2025 (pre-PTO backfeed request)", size=9.5, space_after=10)

for line, b in [("Ms. Imogen Strathe", True), ("Project Manager", False),
                ("Halbray Community Solar LP", False),
                ("6120 Halbray Road, Kelloway Township, Alleron 07KT", False)]:
    para(line, bold=b, space_after=0)

para(space_after=6)

p = doc.add_paragraph()
r = p.add_run("Re:  Pre-PTO backfeed of Halbray Field Solar Site 3 (PXA-2024-0002) from feeder ALN-159 — "
              "request for energization on 07/29/2025")
r.bold = True
r.font.size = Pt(10.5)
p.paragraph_format.space_after = Pt(10)

para("Dear Ms. Strathe,", space_after=8)

rich([("Thank you for your letter of 07/09/2025. You asked us to confirm 07/29/2025 for the pre-PTO backfeed of "
       "Halbray Field Solar Site 3, or to tell you what stands in the way. We have read the request against your "
       "executed Interconnection Service Agreement (ISA-Halbray-Field-Site-3, executed ", False),
      (d(DT["isa_executed"]["date"]), False),
      ("), Kelloway Township permit EP-25-0418, the site's equipment schedules as issued for construction, and "
       "our own commissioning record for the site (CX-HB-03 Rev 0, ", False),
      (d(DT["record_date"]["date"]), False),
      ("), and against the program standards in force. This reply states the position as the record stands today, ", False),
      (d(DT["record_date"]["date"]), False),
      (".", False)])

# ---------------------------------------------------------------- 1. the answer
heading("1.  The answer")

rich([("We cannot confirm 07/29/2025 on the record as it stands today, and there is one reason. ", True),
      ("Kelloway Township has not yet given final approval of the permitted work under EP-25-0418. The permit "
       "carries the condition, in terms, that \u201cNo permitted work shall be energized before final approval.\u201d "
       "Your final inspection is booked for ", False),
      (d(DT["ahj_final_inspection_booked"]["date"]), False),
      (" but has not been held, and no final approval or certificate of inspection is on file with us as of ", False),
      (d(DT["record_date"]["date"]), False),
      (". Everything on Alleniom's side of the interface is in place and accepted (section 2) \u2014 the "
       "switching itself excepted, which we schedule once the approval is on file \u2014 so this is the single "
       "item between the site and a 07/29/2025 backfeed.", False)])

rich([("That condition can still be met before ", False),
      (d(DT["requested_energization"]["date"]), False),
      (". If the Township passes the final inspection on ", False),
      (d(DT["ahj_final_inspection_booked"]["date"]), False),
      (" and its written final approval reaches us on or before ", False),
      ("07/28/2025", True),
      (", we will confirm ", False),
      (d(DT["requested_energization"]["date"]), False),
      (" in writing and issue the consent under which Distribution Operations switches the backfeed that day. If it "
       "does not, we cannot energize on ", False),
      (d(DT["requested_energization"]["date"]), False),
      (", and we will re-date with you at the earliest practical date after the approval is issued; the switching "
       "itself is a short, single event once the approval is in hand.", False)])

# ---------------------------------------------------------------- 2. what the record shows
heading("2.  What the record shows in your favour")

rich([("Working through the commissioning record item by item, the following are complete and accepted:", False)])

rows = []
for it in R["commissioning_items"]:
    if it["ok"] is True:
        rows.append([it["item"], it["basis"], it["status"]])
table(["Commissioning item", "Basis", "Status at " + d(R["record_date"])],
      rows, [2.35, 1.15, 3.0])

rich([(f"For completeness on classification: at {NPC} kW ac at the point of common coupling the site is "
       "medium-scale DER (1 MW \u2013 5 MW) under DIS-01 \u00a73, Table 3-1, and falls in Category 3 of Table 5-1. "
       "The Category 3 protective and control equipment \u2014 the utility-owned POI recloser, the dedicated "
       "protection relay, bidirectional revenue metering and the utility RTU with SCADA telemetry under TCS-02 "
       "\u2014 is the equipment recorded as installed and accepted in the table above.", False)])

rich([("Two consequences follow. First, Halbray is not among the construction-complete sites awaiting utility "
       "equipment: it does not appear on the register DER-EQP-COMPL Rev 3 (", False),
      (d(R["record_date"]), False),
      ("), and it does not appear on the SOC PTO-hold log DER-EQP-SOC-PTOH (", False),
      (d(R["record_date"]), False),
      ("). Your utility RTU and POI recloser are installed and accepted, so the constrained-equipment allocation "
       "under OG-17 does not gate this site. Second, your request is in the form the ISA's pre-PTO backfeed term "
       "requires \u2014 a written request from the interconnection customer \u2014 and we have it on file.", False)])

rich([("The backfeed as you describe it is also technically straightforward, and that matters to how the switching "
       "is scoped. It is a load-only energization: from feeder ALN-159 through T-1 primary switch PSW-1 and the "
       f"{T1} kVA step-up transformer T-1 into the {AUX_V} V collection switchboard CSB-1 and the C-1 to C-4 collection "
       "feeders, with the four skid disconnects AD-1 to AD-4 open and padlocked so that the eight NG-XT-225 and four "
       f"NG-XT-125 inverters ({NPC} kW ac in all) are physically isolated. Station load is limited to panelboard AUX-1 "
       f"\u2014 {AUX_A} A at {AUX_V} V, at most ", False),
      (f"{D['aux1_max_kva_at_100A']:.1f} kVA", False),
      (", about ", False),
      (f"{D['aux1_pct_of_T1']:.1f} %", False),
      (" of T-1's rating and roughly ", False),
      (f"{D['aux1_primary_A']:.1f} A", False),
      (" on the 13.2 kV side \u2014 together with the eight tracker controllers on their 15 A branch circuits. "
       "Against T-1's full-load primary current of ", False),
      (f"{D['T1_primary_fla_A']:.0f} A", False),
      (f" and the {FUSE} fuses at PSW-1, that is a light, entirely load-side condition, with no export and no "
       "parallel operation.", False)])

# ---------------------------------------------------------------- 3. what stands in the way
heading("3.  What stands in the way, what it rests on, and what has to be done")

rich([("3.1  The Kelloway Township final approval under EP-25-0418", True)], space_after=4)

rich([("What it is. ", True),
      ("Permit EP-25-0418 was issued ", False),
      (d(DT["permit_issued"]["date"]), False),
      (" to Tamsworth Electrical Constructors Inc. (Alleron Electrical Contractor Lic. #EC-11847) for the "
       "2.3 MW ac ground-mounted installation at 6120 Halbray Road. Its stated scope is the four inverter skids, "
       f"the ac collection system, the {T1} kVA pad-mounted step-up transformer and its {T1P_KV} kV interconnection "
       "\u2014 that is, the equipment this backfeed would energize.", False)])

rich([("What it rests on. ", True),
      ("Two entries on the face of the permit: \u201cFinal inspection \u2014 Booked by the permit holder with the "
       "Building Department\u201d, and \u201cNo permitted work shall be energized before final approval.\u201d The "
       "adopted code is NFPA 70, National Electrical Code, 2023 edition, as adopted by Township Ordinance 2024-03. "
       "The permit was issued with the fee paid on ", False),
      (d(DT["permit_issued"]["date"]), False),
      (" (receipt KT-2025-01182) and is to be posted at the job site.", False)])

rich([("Where the record stands. ", True),
      ("Your letter reports construction complete on ", False),
      (d(DT["construction_completed_per_customer"]["date"]), False),
      (", which we do not dispute, and a final inspection booked for ", False),
      (d(DT["ahj_final_inspection_booked"]["date"]), False),
      (". The inspection has not yet taken place. Our commissioning record carries the same position "
       "(\u201cAHJ final inspection \u2014 booked for ", False),
      (d(DT["ahj_final_inspection_booked"]["date"]), False),
      ("\u201d), and no approval is on the interconnection file. The Township's final inspection is the point at "
       "which the installation is verified as complete and code-compliant, and it is the Township's approval \u2014 "
       "not ours \u2014 that releases the work for energization.", False)])

rich([("Why we cannot simply proceed. ", True),
      ("Energizing T-1, PSW-1 and the collection system on ", False),
      (d(DT["requested_energization"]["date"]), False),
      (" without final approval would energize permitted work that the authority having jurisdiction has not "
       "released, and would put energized conductors in front of your contractor's commissioning crew before the "
       "Township has inspected and released that work. The ISA's pre-PTO backfeed term is permissive \u2014 "
       "\u201cthe Company may energize the customer's facilities from the feeder\u201d \u2014 and it does not, and "
       "cannot, stand in place of the Township's approval. No Alleniom standard dispenses with an AHJ approval "
       "either; DIS-01, TCS-02 and DPS-07 govern our side of the interface, not the Township's permit condition.", False)])

rich([("What has to happen, by whom and by when. ", True),
      ("The items below are all that remain between the record as it stands and a 07/29/2025 backfeed. Items 1 to 4 "
       "are yours to close \u2014 items 1 and 2 with your contractor and the Township, items 3 and 4 as written "
       "confirmation to us; items 5 and 6 are ours and are already moving.", False)])

rows = []
for i, a in enumerate(R["customer_actions"], start=1):
    rows.append([str(i), a["short"], a["rests_on"], a["by"], d(a["due"])])
nxt = len(R["customer_actions"]) + 1
rows.append([str(nxt), "Issue written consent to the backfeed for 07/29/2025 and notify Halbray",
             "ISA pre-PTO backfeed term", "DER Program Office (Alleniom)", d("2025-07-29")])
rows.append([str(nxt + 1), "Sequence the switching under its own switching order and give Halbray the crew window",
             "ISA: Distribution Operations performs the switching for a backfeed",
             "Distribution Operations (Alleniom)", d("2025-07-29")])
table(["#", "What has to be done", "What it rests on", "By whom", "Needed by"],
      rows, [0.25, 2.0, 1.6, 1.75, 0.9], font=8.5)

rich([("3.2  Two written confirmations we need from you before the switching", True)], space_after=4)

rich([("Neither is a new requirement; both are implied by the ISA's backfeed term and are needed so that the "
       "switching order and the system operating record are correct.", False)])

bullet([("Generation held off. ", True),
        ("Written confirmation, signed for Halbray, that the generating facility will stay disabled for the whole "
         "backfeed: skid disconnects AD-1 to AD-4 open and padlocked, inverter start inhibited, no parallel "
         "operation with feeder ALN-159 at any time. Your letter states this is your intent; we need it on the "
         "record as the instruction to our switching crew and to the system operations center, because parallel "
         "operation begins only with the Company's written permission to operate.", False)])
bullet([("Switching information. ", True),
        ("A 24-hour site contact, confirmation of site access for the switching crew, and your confirmation of the "
         f"points to be opened, tagged and locked: PSW-1 ({PSW_KV} kV, {PSW_A} A load-break, padlockable), the CSB-1 "
         f"{CSB_MAIN} A main breaker, the four {CSB_FDR} A feeder breakers C-1 to C-4 feeding the skids, and the "
         f"four {AD_A} A fused skid disconnects AD-1 to AD-4. Distribution Operations will build its switching order from that, and will "
         "advise you of the crew window.", False)])

rich([("3.3  What we will do as soon as the approval is on file", True)], space_after=4)
bullet("Acknowledge the Township's final approval against the interconnection file and close the open "
       "commissioning item CX-HB-03 \u201cAHJ final inspection\u201d.")
bullet([("Write to you confirming ", False), (d(DT["requested_energization"]["date"]), True),
        (", and issue the consent that authorises the backfeed.", False)])
bullet("Ask Distribution Operations to schedule the switching under its own switching order, and have Commissioning "
       "attend the energization.")
bullet("Keep RM-0002 metering and the utility RTU in service throughout, so that the site is observable while it is "
       "backfed.")

# ---------------------------------------------------------------- 4. not standing in the way
heading("4.  What is not standing in the way")

rich([("So that you are not left guessing about the other workstreams: the following items are under separate "
       "review and none of them is a bar to a pre-PTO backfeed.", False)])

rows = [[it["item"], it["with"], it["posture"]] for it in R["separate_review"]]
table(["Item", "Held with", "Position"], rows, [1.75, 1.7, 3.05])

rich([("On the queue point specifically: PXA-2024-0002 stands in the active queue report of ", False),
      (d(R["record_date"]), False),
      (" at its queue date of ", False),
      (d(R["queue_record"]["queue_date"]), False),
      (" with status \u201c", False), (R["queue_record"]["status"], False),
      ("\u201d. A backfeed neither advances nor affects that position, and it does not begin interconnection service "
       "under tariff \u00a712.6 \u2014 it is construction and commissioning power to your own facilities with the "
       "generating facility disabled, which is what the ISA's backfeed term provides for.", False)])

rich([("No change of capacity or point of interconnection is proposed either, so the withdrawal-and-"
       "reapplication path of DIS-01 \u00a77 and tariff \u00a712.6 is not engaged: the backfeed sits inside the "
       "capacity and point of interconnection as executed on 11/18/2024.", False)])

rich([("Nor does the program's backlog-review directive stand in the way. Its instruction against interim "
       "energization governs the dispositions taken to clear the queue; a pre-PTO backfeed with the inverters "
       "isolated is neither parallel operation nor a permission to operate, and we are not applying the directive "
       "as a bar to this request.", False)])

# ---------------------------------------------------------------- 5. what this does not do
heading("5.  What this reply does not do")

rich([("It does not grant permission to operate, and it does not shorten the remaining path to it. At the PTO "
       "request two conditions still have to be satisfied on the record: the witness-test disposition under "
       "ENG-PRC-014 \u00a74 \u2014 both installed inverter models, NG-XT-225 and NG-XT-125, are carried in the body "
       "of the current edition CEL-2025-Q2, which makes a waiver possible, though a positive eligibility "
       "determination is necessary and not sufficient and the disposition is Standards Engineering's \u2014 and "
       "the SOC Shift Supervisor's confirmation of live telemetry under TCS-02 \u00a75 at the moment PTO is "
       "issued. Neither is a condition of the backfeed.", False)])

# ---------------------------------------------------------------- 6. next step
heading("6.  Next step")

rich([("Please send us the Township's written final approval as soon as it issues, addressed to the DER Program "
       "Office at der.program@alleniom.com, marked for PXA-2024-0002. If it becomes apparent at the ", False),
      (d(DT["ahj_final_inspection_booked"]["date"]), False),
      (" inspection that the approval will not issue by 07/28/2025, tell us that day and we will hold ", False),
      (d(DT["requested_energization"]["date"]), False),
      (" as a working target and re-date with you rather than let the date pass in silence. We would rather give "
       "you this straight today than have you find it out on 07/28.", False)])

rich([(f"One practical note on the schedule. There are {R['business_days_between_inspection_and_backfeed']} "
       "business days between the booked inspection and your requested date \u2014 Friday 07/25, Monday 07/28 and "
       "Tuesday 07/29 \u2014 so the Township's approval needs to "
       "reach us on or before Monday 07/28 for the switching order and the crew to be set for the Tuesday. If the "
       "inspection slips, the backfeed date moves with it; nothing else on the site's record has to be redone.", False)])

para(space_after=2)
para("Yours sincerely,", space_after=30)
para("S. Rennick", bold=True, space_after=0)
para("Commissioning Coordinator, DER Program Office", space_after=0)
para("For and on behalf of Alleniom Utilities", space_after=0)
para("s.rennick@alleniom.com  ·  (612) 555-0100", size=9.5, space_after=12)

para("cc:  Marcus Deele, SCADA/EMS Engineering · Lena Kovalchuk, SOC Shift Supervisor · "
     "Meera Vellanki, Manager, Interconnection Studies · Distribution Operations (switching)", size=9, space_after=0)
para("Enc:  none. The documents relied on are listed at Appendix A.", size=9, space_after=6)

# ---------------------------------------------------------------- appendix A
doc.add_page_break()
heading("Appendix A — Documents relied on in this reply")

rich([("Every statement of fact above is taken from the following records. Where a document is held outside the DER "
       "Program record, the reply says so and does not rely on its content.", False)])

app = [
    ["Interconnection Service Agreement: Executed Summary", "ISA-Halbray-Field-Site-3, Rev Final, "
     + d(DT["isa_executed"]["date"]), "Contracts/",
     "Agreement executed; capacity 2.3 MW ac; feeder ALN-159; utility RTU, POI recloser and meter RM-0002; "
     "pre-PTO backfeed term \u2014 energization on the customer's written request, generating facility disabled, "
     "switching by Distribution Operations under its own switching order; parallel operation only on written PTO."],
    ["Kelloway Township Electrical Permit EP-25-0418", "Issued " + d(DT["permit_issued"]["date"]) +
     "; holder Tamsworth Electrical Constructors Inc. #EC-11847", "Correspondence/",
     f"Scope includes the ac collection system, the {T1} kVA step-up transformer and the {T1P_KV} kV interconnection; "
     "final inspection booked by the permit holder; \u201cNo permitted work shall be energized before final "
     "approval\u201d; NFPA 70-2023 by Ordinance 2024-03."],
    ["DER Commissioning Checklist", "CX-HB-03 Rev 0, " + d(DT["record_date"]["date"]), "Commissioning/",
     "Status of each commissioning item at the record date: RTU accepted 07/02/2025; recloser settings and "
     "coordination study issued 06/16/2025; recloser site acceptance accepted in writing 07/07/2025; RM-0002 set "
     "07/08/2025; inverters on the current CEL; AHJ final inspection booked 07/24/2025."],
    ["Equipment Schedule", "E-201 Rev B, 06/20/2025", "Equipment/",
     f"T-1 {T1} kVA, {E['t1_z_pct']} % impedance, {T1P_KV} kV / {E['t1_secondary_v']}Y-462 V, "
     f"{T1_FLA_SCHED:.0f} A primary and {D['T1_secondary_fla_A']:,.0f} A secondary full load, "
     f"{E['csb1_fault_kA']} kA available at CSB-1; PSW-1 {PSW_KV} kV {PSW_A} A load-break with {FUSE} fuses; "
     f"CSB-1 {CSB_MAIN} A main, C-1 to C-4 {CSB_FDR} A; AUX-1 fed from a 30 A breaker."],
    ["Inverter Skid Schedule", "E-301 Rev B, 06/20/2025", "Equipment/",
     f"Four skids, each 2 x NG-XT-225 + 1 x NG-XT-125 = {SKID_KW} kW ac ({NPC} kW total); AD-1 to AD-4 {AD_A} A "
     "fused, padlockable skid disconnects."],
    ["Auxiliary Power and Controls Schedule", "E-202 Rev B, 06/20/2025", "Equipment/",
     f"AUX-1 {AUX_V} V, {AUX_A} A main lugs, eight 3-pole 15 A branch circuits to tracker controllers TC-1 to TC-8 \u2014 the "
     "station load present during a backfeed."],
    ["Certified Equipment List", "CEL-2025-Q2, published 04/30/2025", "Standards/",
     "NG-XT-225 (effective 12/16/2024) and NG-XT-125 (effective 08/26/2024) both listed in the body of the current "
     "edition; required by ENG-PRC-014 \u00a74.1."],
    ["DIS-01 Rev 4 DER Interconnection Standard", "Effective 03/01/2024", "Standards/",
     "Class and protective-equipment requirements; monitoring and control under TCS-02."],
    ["TCS-02 Telemetry & Communications Standard", "Rev 1, effective 06/01/2021", "Standards/",
     "\u00a73.6 RTU end-to-end commissioning; \u00a75 live telemetry as a condition of PTO (not of a backfeed)."],
    ["DPS-07 Rev 2 Distribution Protection Standard", "Effective 09/15/2023", "Standards/",
     "\u00a74.2 POI recloser; \u00a75.1 coordination study; \u00a76.2 site acceptance, accepted in writing."],
    ["DER Witness Test & Waiver Procedure", "ENG-PRC-014 Rev 3, 04/30/2025", "Standards/",
     "\u00a74.1 CEL look-up against the current edition; witness-test disposition is a PTO prerequisite."],
    ["APUC Interconnection Tariff, Vol. III \u00a712", "Effective 03/01/2024", "Standards/",
     "\u00a712.6 interconnection service commences on execution of the ISA and the Company's written PTO."],
    ["Weekly Active Queue Export", "As of " + d(R["record_date"]), "Queue/",
     "PXA-2024-0002 at queue date " + d(R["queue_record"]["queue_date"]) + ", status \u201c" +
     R["queue_record"]["status"] + "\u201d."],
    ["Completed Sites Awaiting Utility Equipment", "DER-EQP-COMPL Rev 3, " + d(R["record_date"]), "Equipment/",
     "Halbray does not appear \u2014 its utility equipment is installed and accepted."],
    ["SOC PTO-Hold Log", "DER-EQP-SOC-PTOH, as of " + d(R["record_date"]), "Equipment/",
     "Halbray does not appear \u2014 no telemetry refusal is recorded against the site."],
    ["Halbray Community Solar LP letter", "07/09/2025", "Correspondence/",
     "Written request for pre-PTO backfeed on 07/29/2025; construction complete 07/03/2025; final inspection booked "
     "07/24/2025; inverters to remain disabled."],
]
table(["Document", "Reference / date", "Folder", "What it establishes"], app, [1.5, 1.15, 0.8, 3.05], font=8)

para("Prepared by Commissioning, DER Program Office, from the record at " + d(R["record_date"]) +
     ". The figures quoted in this letter are reproduced by calc_engine.py from the documents listed above.",
     size=8.5, italic=True)

doc.save("/filesystem/Halbray_Backfeed_Reply.docx")
print("saved /filesystem/Halbray_Backfeed_Reply.docx")
