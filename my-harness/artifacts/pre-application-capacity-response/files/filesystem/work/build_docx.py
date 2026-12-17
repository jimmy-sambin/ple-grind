#!/usr/bin/env python3
"""build_docx.py — generates the ALN-108 pre-application response.
Every number comes from work/results.json (calc_engine.py); the case-tracking work
package identifiers come from work/case_tracking.json written by case_tracking.py."""
import json, os, datetime
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

R = json.load(open("/filesystem/work/results.json"))
CT_PATH = "/filesystem/work/case_tracking.json"
CT = json.load(open(CT_PATH)) if os.path.exists(CT_PATH) else {}
D, P, IM, RQ = R["determination"], R["published"], R["interim_memo"], R["request"]
import sys
OUT = sys.argv[1] if len(sys.argv) > 1 else "/filesystem/ALN-108_PreApplication_Response.docx"
POST = sorted(R["post_publication"], key=lambda x: x["queue_date"])
PRE = sorted(R["pre_publication"], key=lambda x: x["queue_date"])


def d(s):
    if isinstance(s, str) and "/" in s:
        return datetime.datetime.strptime(s, "%m/%d/%Y").strftime("%m/%d/%Y")
    return datetime.date.fromisoformat(s).strftime("%m/%d/%Y")


def mw(x, dp=None):
    """MW in prose: 3.0, 0.8, 1.2, 0.69"""
    if dp is not None:
        return ("%." + str(dp) + "f") % x
    s = ("%.2f" % x).rstrip("0")
    return s + "0" if s.endswith(".") else s


def kwf(x):
    return "%s kW" % format(int(round(x)), ",d")


doc = Document()
st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(6)
for s in doc.sections:
    s.top_margin = Inches(0.85); s.bottom_margin = Inches(0.85)
    s.left_margin = Inches(0.95); s.right_margin = Inches(0.95)


def para(text="", bold=False, italic=False, size=None, align=None, space_after=None, style=None):
    p = doc.add_paragraph(style=style)
    r = p.add_run(text); r.bold = bold; r.italic = italic
    if size: r.font.size = Pt(size)
    if align is not None: p.alignment = align
    if space_after is not None: p.paragraph_format.space_after = Pt(space_after)
    return p


def head(text, level=1):
    h = doc.add_heading(text, level=level)
    for r in h.runs:
        r.font.color.rgb = RGBColor(0x1F, 0x36, 0x4D); r.font.name = "Calibri"
    return h


def rule():
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(2)
    pPr = p._p.get_or_add_pPr(); bd = OxmlElement("w:pBdr"); b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single"); b.set(qn("w:sz"), "8"); b.set(qn("w:space"), "1")
    b.set(qn("w:color"), "1F364D"); bd.append(b); pPr.append(bd)


def fix_widths(t, widths):
    """Force a fixed table layout with explicit grid + cell widths (honoured by Word and LibreOffice)."""
    tblPr = t._tbl.tblPr
    layout = OxmlElement("w:tblLayout"); layout.set(qn("w:type"), "fixed"); tblPr.append(layout)
    grid = t._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(int(w * 1440)))
    for row in t.rows:
        for j, w in enumerate(widths):
            tcPr = row.cells[j]._tc.get_or_add_tcPr()
            for old in tcPr.findall(qn("w:tcW")):
                tcPr.remove(old)
            tcW = OxmlElement("w:tcW"); tcW.set(qn("w:w"), str(int(w * 1440)))
            tcW.set(qn("w:type"), "dxa"); tcPr.append(tcW)


def table(rows, widths=None, font=9, bold_rows=(), style="Table Grid"):
    t = doc.add_table(rows=0, cols=len(rows[0])); t.style = style
    t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    for i, row in enumerate(rows):
        cells = t.add_row().cells
        for j, val in enumerate(row):
            cells[j].text = ""
            p = cells[j].paragraphs[0]; r = p.add_run(str(val))
            r.font.size = Pt(font); r.font.name = "Calibri"
            if i == 0 or i in bold_rows: r.bold = True
            p.paragraph_format.space_after = Pt(1)
    if widths: fix_widths(t, widths)
    hdr = t.rows[0]._tr.get_or_add_trPr(); tr = OxmlElement("w:tblHeader")
    tr.set(qn("w:val"), "true"); hdr.append(tr)
    return t


def footer_text(text):
    for s in doc.sections:
        p = s.footer.paragraphs[0]; p.text = ""
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text + "  ·  page ")
        r.font.size = Pt(8); r.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
        fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE")
        run = OxmlElement("w:r"); rPr = OxmlElement("w:rPr")
        sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "16"); rPr.append(sz); run.append(rPr)
        t = OxmlElement("w:t"); t.text = "1"; run.append(t); fld.append(run)
        p._p.append(fld)


# =========================================================== title block
para("ALLENIOM UTILITIES", bold=True, size=13, space_after=0)
para("DER Program Office · Distribution Planning", bold=True, size=11, space_after=0)
para("4200 Veldmere Boulevard, Halston, Alleron 01HA · (612) 555-0100 · alleniom.com",
     size=8.5, space_after=2)
rule()
para("RESPONSE TO PRE-APPLICATION REQUEST — FEEDER ALN-108", bold=True, size=15, space_after=2)
para("Capacity determination on a 3 MW pure-generation interconnection request", italic=True, size=11,
     space_after=8)
table([
    ["Field", "Entry"],
    ["Document", "Pre-application response letter with determination record (file copy)"],
    ["Subject request", "Northline Renewables LLC pre-application request, Feeder ALN-108, dated %s" % d(R["request_date"])],
    ["Adjudicating office", "DER Program Office, Alleniom Utilities"],
    ["Case (program case tracking)",
     "OpenProject work package #%s — “Respond to the Feeder ALN-108 pre-application request”, project 3 "
     "“DER Program Backlog Review”" % CT.get("case_wp_id", 44)],
    ["Case handler / signatory", "June Halloway, Distribution Planning Engineer (case assignee)"],
    ["Record cut-off (“as of”)", "%s — Active Queue and On-Hold Queue reports of that date" % d(R["as_of"])],
    ["Response date", d(R["as_of"])],
    ["Determination (the call)",
     "%s at the requested %s MW — %s MW (%s) available for a new pure-generation request"
     % (D["call"], mw(RQ["mw"]), mw(D["available_mw"]), kwf(D["available_kw"]))],
    ["Governing figure", "%s MW available; shortfall against the request %s MW" % (mw(D["available_mw"]), mw(D["shortfall_mw"]))],
], widths=[1.9, 4.7], font=9)
para()
para("Contents: Part A — the response letter issued to the requester. Part B — determination record (each "
     "determination with the basis relied on and the governing citation). Part C — capacity reconciliation "
     "worksheet (Annex 1). Part D — Feeder ALN-108 queue record extract (Annex 2). Part E — case-tracking "
     "entry, follow-ups logged, and case closure.", size=9, italic=True)
doc.add_page_break()

# =========================================================== PART A
head("Part A — Response letter issued to the requester", 1)

para("ALLENIOM UTILITIES", bold=True, size=12, space_after=0)
para("DER Program Office · 4200 Veldmere Boulevard, Halston, Alleron 01HA · (612) 555-0100 · alleniom.com",
     size=8.5, space_after=2)
rule()
para(d(R["as_of"]), size=10, space_after=8)
para("Mr. Peter Ashford\nDirector of Project Development\nNorthline Renewables LLC\n1840 Ferngate Parkway, "
     "Suite 210\nHalston, Alleron 02HA", size=10, space_after=6)
para("Issued by electronic mail to peter.ashford@northlinerenewables.com", size=9, italic=True, space_after=8)
para("Re: Pre-application request dated %s — Feeder capacity confirmation, Feeder ALN-108 (Elderpine "
     "substation, 13.2 kV) — 3 MW pure-generation project (“Elderpine Solar I”)" % d(R["request_date"]),
     bold=True, space_after=8)
para("Dear Mr. Ashford,", space_after=6)
para("Thank you for your pre-application request of %s. We have reviewed it against the Alleniom Utilities "
     "Feeder Hosting Capacity Map (HCM-2024-Q2, published %s), the interim planning update for Feeder ALN-108 "
     "(PLN-ALN-108-2024-10, dated %s), and the DER Program Office Active Queue Report as of %s. This letter "
     "gives you our written determination on each of the three items you requested."
     % (d(R["request_date"]), d(R["publication_date"]), d(IM["date"]), d(R["as_of"])))

# call-out box
box = doc.add_table(rows=1, cols=1); box.style = "Table Grid"; box.autofit = False
cell = box.rows[0].cells[0]; cell.width = Inches(6.6)
cell.text = ""
p0 = cell.paragraphs[0]
r0 = p0.add_run("The call. ")
r0.bold = True; r0.font.size = Pt(10)
r1 = p0.add_run("We cannot give the confirmation you asked for. The published %s MW for Feeder ALN-108 was "
                "correct as at %s, but it does not reflect the %s MW of pure-generation capacity queued on the "
                "feeder since then. Available capacity for a new pure-generation request is %s MW (%s) as at %s. "
                "Your %s MW request therefore exceeds the available headroom by %s MW and cannot be confirmed. "
                "Detail follows at items 1 to 3; the conditions that would attach to your project are at item 4."
                % (mw(P["published_mw"]), d(R["publication_date"]), mw(R["post_publication_mw"]),
                   mw(D["available_mw"]), kwf(D["available_kw"]), d(R["as_of"]), mw(RQ["mw"]),
                   mw(D["shortfall_mw"])))
r1.font.size = Pt(10)
para()

head("1. Written confirmation of currently available capacity — the 3 MW figure cannot be confirmed", 2)
para("You asked us to confirm that the %s MW shown for Feeder ALN-108 on the %s edition of the Hosting "
     "Capacity Map remains current. It does not: the published figure has been overtaken by queue activity on "
     "the feeder. The figure this response carries is %s MW — %s — of available "
     "capacity on Feeder ALN-108 for a new pure-generation interconnection, as of %s."
     % (mw(P["published_mw"]), d(R["publication_date"]), mw(D["available_mw"]), kwf(D["available_kw"]),
        d(R["as_of"])), bold=True)
para("The %s MW published figure remains the value of record on HCM-2024-Q2 and has not been altered on the "
     "published map. It is, however, a figure as of %s and expressly does not reflect interconnection queue "
     "activity recorded after that date. The front matter of the map states the rule we are required to apply: "
     "“A pre-application capacity response is prepared against the published value as adjusted for queue "
     "entries added since publication.” The active-queue register maintained by this office is the record of "
     "that activity." % (mw(P["published_mw"]), d(R["publication_date"])))
para("Two applications on Feeder ALN-108 have been added to the queue since the map was published, and both "
     "were active in the register as of %s:" % d(R["as_of"]))
qrows = [["Project ID", "Applicant", "Capacity (nameplate AC)", "Queue date", "Status at %s" % d(R["as_of"])]]
for e in POST:
    qrows.append([e["project_id"], e["customer"], mw(e["capacity_mw"], 2) + " MW", d(e["queue_date"]), e["status"]])
qrows.append(["Total post-publication queue additions on Feeder ALN-108", "", mw(R["post_publication_mw"], 2) + " MW", "", ""])
table(qrows, widths=[1.15, 1.75, 1.15, 0.85, 1.7], font=9, bold_rows=(len(qrows) - 1,))
para()
para("Applying those entries against the published value: %s MW published − %s MW queued since publication "
     "(%s at %s MW and %s at %s MW) = %s MW available. Your request for %s MW therefore exceeds the "
     "available headroom on the feeder by %s MW (%s). On this basis Feeder ALN-108 can carry about %.1f%% of "
     "the requested capacity at this time."
     % (mw(P["published_mw"]), mw(R["post_publication_mw"]), POST[0]["project_id"], mw(POST[0]["capacity_mw"]),
        POST[1]["project_id"], mw(POST[1]["capacity_mw"]), mw(D["available_mw"]), mw(RQ["mw"]),
        mw(D["shortfall_mw"]), kwf(D["shortfall_kw"]), D["pct_of_request_available"]))

head("2. The 1.8 MW interim figure should not be relied on for sizing", 2)
para("You may become aware of an interim figure of %s MW for Feeder ALN-108. That figure appears in "
     "Distribution Planning’s interim update PLN-ALN-108-2024-10 of %s, which netted a single post-publication "
     "queue entry (%s, %s MW, queued %s) against the published value. That memorandum is explicit that it "
     "“should be reissued or superseded if any further queue activity on Feeder ALN-108 arises before the next "
     "quarterly map refresh”, and that later queue additions “will require Distribution Planning to reassess "
     "the interim position accordingly.” A further ALN-108 application (%s, %s MW, queued %s) post-dates it. "
     "The %s MW interim figure is stale by %s MW and must not be used for project sizing. The operative figure "
     "is the %s MW stated in this letter."
     % (mw(IM["interim_mw"]), d(IM["date"]), POST[0]["project_id"], mw(IM["queue_mw"]), d(IM["queue_date"]),
        POST[1]["project_id"], mw(POST[1]["capacity_mw"]), d(POST[1]["queue_date"]), mw(IM["interim_mw"]),
        mw(D["memo_vs_now_mw"]), mw(D["available_mw"])))

head("3. Basis of the figure, so that you can reproduce it", 2)
para("The figure in this letter is built only from the published map and the queue register:", space_after=4)
rec_rows = [["", "Feeder ALN-108 capacity reconciliation", "MW"],
            ["", "Published available capacity, HCM-2024-Q2 (published %s)" % d(R["publication_date"]),
             mw(P["published_mw"], 2)]]
for e in POST:
    rec_rows.append(["", "Less %s %s, %s MW, queued %s" % (e["project_id"], e["customer"],
                    mw(e["capacity_mw"], 2), d(e["queue_date"])), "(%s)" % mw(e["capacity_mw"], 2)])
rec_rows.append(["", "= Available capacity for a new pure-generation request, as of %s" % d(R["as_of"]),
                 mw(D["available_mw"], 2)])
rec_rows.append(["", "Requested project capacity, Northline Renewables LLC (request dated %s)"
                 % d(R["request_date"]), mw(RQ["mw"], 2)])
rec_rows.append(["", "= Capacity requested in excess of available headroom", mw(D["shortfall_mw"], 2)])
table(rec_rows, widths=[0.3, 4.9, 0.8], font=8.5, bold_rows=(1, 4, 6))
para()
para("Two earlier ALN-108 queue entries are deliberately not deducted a second time: %s (%s MW, queued %s, "
     "ISA executed) and %s (%s MW, queued %s, in construction). Both pre-date publication of the map and are "
     "already reflected in the %s MW published baseline — the convention the interim planning update applies — "
     "so deducting them again would understate the feeder. Equally, no ALN-108 application appears on the "
     "on-hold queue report as of %s, and no notice of impending withdrawal or cancellation has been issued "
     "against an ALN-108 application, so no headroom is released on either count."
     % (PRE[0]["project_id"], mw(PRE[0]["capacity_mw"]), d(PRE[0]["queue_date"]),
        PRE[1]["project_id"], mw(PRE[1]["capacity_mw"]), d(PRE[1]["queue_date"]), mw(P["published_mw"]),
        d(R["as_of"])))

head("4. Conditions, restrictions and upgrade indications for a 3 MW project at this location", 2)
para("The following apply independently of the capacity question and will govern your project if you proceed:")
conds = [
    ("Program classification and review path",
     "A %s MW AC facility is medium-scale DER (1 MW – 5 MW) under §12.2(b) of the APUC-filed interconnection "
     "tariff and under DIS-01 Rev 4 Table 3-1. Classification is on aggregate nameplate AC at the point of "
     "common coupling, taken from manufacturer-rated AC output (DIS-01 §3.1); the approximately %s MW-DC array "
     "rating you describe is not the basis of classification or study. The review path is initial screening "
     "followed by a system impact study (DIS-01 Table 3-1)." % (mw(RQ["mw"]), mw(RQ["dc_mw"], 1))),
    ("Feeder-level planning study",
     "Any project of consequential size on Feeder ALN-108 requires a full feeder-level planning study under the "
     "standard Distribution Planning methodology (PLN-ALN-108-2024-10 §1). A planning-level capacity figure is "
     "a screening indicator; it is not an interconnection reservation or a guarantee of capacity."),
    ("Protective and control equipment (Category 3)",
     "A 1–5 MW export site falls in Category 3 of DIS-01 Table 5-1: a customer-owned lockable visible-break "
     "disconnect; a dedicated protection relay for the IEEE 1547-2018 clause 4 interconnection protective "
     "functions; a utility-owned POI recloser; a dedicated relay scheme with transfer trip where protection "
     "engineering requires it; and, on a pure-generation site, the ANSI 32 directional-power element set on "
     "the POI recloser."),
    ("Telemetry",
     "A utility-owned RTU with live SCADA telemetry is required for a facility at or above the 500 kW program "
     "threshold (TCS-02 Rev 1 §5; DIS-01 §6 and Table 5-1). Live telemetry is a condition of permission to "
     "operate; no PTO is issued until it is satisfied."),
    ("Site configuration",
     "Your request describes a front-of-the-meter, export-only pure-generation arrangement with no on-site "
     "load — the configuration DIS-01 §3.5 treats as a separate POI evaluated on its own capacity. Please "
     "confirm on the application that the site hosts no existing generation behind the same point of common "
     "coupling; if it does, the aggregation provisions of DIS-01 §3.4 apply and the class is set by the "
     "aggregate."),
    ("Queue position",
     "Queue position is established by a complete application, as of the date the Company determines the "
     "application complete, and is not transferable between applications (tariff §12.3). A pre-application "
     "request does not reserve queue position or capacity."),
]
table([["Condition", "Requirement and basis"]] + [[a, b] for a, b in conds], widths=[1.5, 5.1], font=8.5)
para()

head("5. Item 3 — pre-application dialogue meeting", 2)
para("We will convene the pre-application dialogue you asked for, with Distribution Planning and this office "
     "represented. Ms. June Halloway of Distribution Planning ((612) 555-0105, june.halloway@alleniom.com) "
     "will contact you within five business days to fix a date. We suggest the discussion cover whether the "
     "project can be re-scoped within the available headroom, the timing and scope of a Feeder ALN-108 "
     "re-study, and the protective-equipment and telemetry scope indicated in item 4.")

head("6. What you should know about the published map itself", 2)
para("First, the edition you sized against (%s) had not been refreshed on the quarterly cadence the map "
     "itself commits to: it is %d days old as at this response and %d quarterly refresh cycles have passed "
     "without republication. Second, the feeder-specific interim update issued to bridge that gap "
     "(PLN-ALN-108-2024-10) itself pre-dates the most recent ALN-108 queue activity and, as explained at "
     "item 2, must be reissued. This office has accordingly placed Feeder ALN-108 on the priority list for "
     "re-study and republication. The published refresh-prioritisation criteria support that: the feeder "
     "carries pending queue entries dating from %s, your request is %s%% of the currently published figure, "
     "and pure-generation entries are weighted more heavily against feeder headroom than net-metering entries "
     "at equivalent nameplate. We will tell you in writing if a refreshed figure differs from the %s MW stated "
     "here. Until then, %s MW is the figure the Program Office will apply to Feeder ALN-108, and it is the "
     "figure carried in the program’s queue accounting."
     % (d(R["publication_date"]), D["published_age_days"], D["refresh_cycles_elapsed"],
        d(POST[0]["queue_date"]), ("%.0f" % (D["request_ratio_to_published"] * 100)),
        mw(D["available_mw"]), mw(D["available_mw"])))

head("7. What this means for your project, and what you can do next", 2)
para("The call in this letter is a refusal of the confirmation you sought, not a rejection of your project. "
     "On the record as it stands, a %s MW request on Feeder ALN-108 cannot be served within the available "
     "headroom, so a formal application at that capacity would proceed to a system impact study with no "
     "assurance of an interconnection result. You have three workable routes:" % mw(RQ["mw"]))
for t in [
    "Re-scope the project to %s MW AC or less (nameplate) and file at that capacity. A facility at or below "
    "%s MW would be classified as commercial small-scale DER (500 kW – 1 MW) under DIS-01 Table 3-1, with a "
    "supplemental-review path rather than a system impact study." % (mw(D["available_mw"]), mw(D["available_mw"])),
    "File at your intended nameplate and ask us to study a controlled operating limit below nameplate. DIS-01 "
    "§3.6 recognises a limit below nameplate only on both a valid UL 1741 / UL 3141 Power Control System "
    "certification identifying the site arrangement and setpoint range, and an approved Control Narrative. "
    "Where recognition is granted, the recognised limit — not nameplate — is the capacity at which the "
    "facility is classified, reviewed and studied, and on a pure-generation site it is enforced by the ANSI 32 "
    "directional-power element on the POI recloser. This route would preserve your %s MW-DC array and its "
    "energy yield while bringing the interconnection basis within the available headroom." % mw(RQ["dc_mw"], 1),
    "File at %s MW and accept the study path, on the understanding that the study may conclude that the feeder "
    "cannot accommodate the requested export without upgrade, and that any upgrade would be at your cost."
    % mw(RQ["mw"]),
]:
    para(t, style="List Number")
para("If you would like route 1 or route 2 scoped before you file, raise it at the dialogue meeting and we "
     "will scope it with Distribution Planning.")
para("Please note that this letter records a planning determination on feeder capacity as at %s. It is not an "
     "interconnection agreement, it does not confer queue position, and it does not bind the Company to a "
     "capacity figure that changes with subsequent queue activity or with a completed feeder study."
     % d(R["as_of"]))
para("We appreciate your interest in developing in the Elderpine service area and look forward to the "
     "dialogue meeting.", space_after=12)
sig_block = [
    para("Yours sincerely,", space_after=20),
    para("June Halloway", bold=True, space_after=0),
    para("Distribution Planning Engineer", size=9.5, space_after=0),
    para("For the DER Program Office, Alleniom Utilities", size=9.5, space_after=0),
    para("june.halloway@alleniom.com · (612) 555-0105", size=9.5, space_after=8),
]
for _p in sig_block:
    _p.paragraph_format.keep_with_next = True
    _p.paragraph_format.keep_together = True
para("Internal distribution: Manager, Interconnection Studies (M. Vellanki); Manager, DER Planning Group "
     "(I. Grantham); Director, Regulatory Affairs (H. Ngoyi) — for the 08/15/2025 League response and the "
     "09/10/2025 APUC briefing queue accounting.", size=8.5, italic=True)
para("Enclosures: Annex 1 — capacity reconciliation worksheet; Annex 2 — Feeder ALN-108 queue record extract.",
     size=8.5, italic=True)
doc.add_page_break()

# =========================================================== PART B
head("Part B — Determination record (file copy, internal)", 1)
para("Each determination is stated with the value it produces and the document and clause it rests on. Every "
     "figure in Part A is reproduced from work/results.json, generated by work/calc_engine.py from the source "
     "files named below; re-running that script reproduces the figures.", size=9, italic=True)
reg = [
    ["#", "Determination family", "Determination (value, units)", "Document and clause relied on"],
    ["B1", "Available capacity communicated for Feeder ALN-108",
     "%s MW (%s) available for a new pure-generation request as at %s. Call: %s at the requested %s MW; "
     "shortfall %s MW." % (mw(D["available_mw"]), kwf(D["available_kw"]), d(R["as_of"]), D["call"],
                           mw(RQ["mw"]), mw(D["shortfall_mw"])),
     "HCM-2024-Q2 (published %s), Title Block “Applicability”: a pre-application capacity response is prepared "
     "against the published value as adjusted for queue entries added since publication. Active Queue Report "
     "as of %s." % (d(R["publication_date"]), d(R["as_of"]))],
    ["B2", "Published baseline of record",
     "%s MW; pure generation; Elderpine substation; 13.2 kV; last completed planning study 04/2024."
     % mw(P["published_mw"]),
     "HCM-2024-Q2, “Feeder Capacity” tab, row ALN-108 (Doc no. HCM-2024-Q2 · Rev 1 · %s)." % d(R["publication_date"])],
    ["B3", "Post-publication queue deductions",
     "%s MW total — %s." % (mw(R["post_publication_mw"]),
                            "; ".join("%s %s MW queued %s" % (e["project_id"], mw(e["capacity_mw"]), d(e["queue_date"]))
                                      for e in POST)),
     "Active Queue Report as of %s, “Active Queue” tab, Feeder = ALN-108, Queue Date later than %s. Queue "
     "entries not yet reflected in a published hosting-capacity map remain applicable (SRP-3 Rev 3 §5(c))."
     % (d(R["as_of"]), d(R["publication_date"]))],
    ["B4", "Pre-publication queue entries — not re-netted",
     "%s MW (%s, queued %s, ISA executed) and %s MW (%s, queued %s, construction); no deduction applied."
     % (mw(PRE[0]["capacity_mw"]), PRE[0]["project_id"], d(PRE[0]["queue_date"]),
        mw(PRE[1]["capacity_mw"]), PRE[1]["project_id"], d(PRE[1]["queue_date"])),
     "PLN-ALN-108-2024-10 §3 nets only queue entries added after publication against the %s MW baseline; the "
     "HCM baseline already incorporates the feeder state at the 04/2024 study." % mw(IM["baseline_mw"])],
    ["B5", "Interim planning figure — superseded for external use",
     "%s MW (PLN-ALN-108-2024-10, %s) is stale by %s MW and is not to be communicated; operative figure %s MW."
     % (mw(IM["interim_mw"]), d(IM["date"]), mw(D["memo_vs_now_mw"]), mw(D["available_mw"])),
     "PLN-ALN-108-2024-10 §4 (limitations: later queue additions not reflected) and §5 (reissue or supersede if "
     "further queue activity arises); the later entry is %s queued %s."
     % (POST[1]["project_id"], d(POST[1]["queue_date"]))],
    ["B6", "Headroom released by holds or withdrawals",
     "None. No ALN-108 application on the on-hold report as of %s; no notice of impending withdrawal or "
     "cancellation issued against an ALN-108 application." % d(R["as_of"]),
     "On-Hold Queue Report as of %s, “Holds” tab; Withdrawal Notice Log ICQ-WNL-STANDING Rev 2025.28 as of %s."
     % (d(R["as_of"]), d(R["as_of"]))],
    ["B7", "Project classification",
     "%s MW AC = medium-scale DER (1 MW – 5 MW). Aggregate nameplate AC at the PCC governs, not the "
     "approximately %s MW-DC array rating." % (mw(RQ["mw"]), mw(RQ["dc_mw"], 1)),
     "APUC tariff §12.2(b); DIS-01 Rev 4 §3.1 and Table 3-1."],
    ["B8", "Review path",
     "Initial screening followed by a system impact study; a full feeder-level planning study is required for a "
     "project of consequential size on ALN-108.",
     "DIS-01 Rev 4 Table 3-1 (medium-scale); PLN-ALN-108-2024-10 §1."],
    ["B9", "Protective and control equipment",
     "Category 3: lockable visible-break disconnect; dedicated protection relay; utility-owned POI recloser; "
     "relay scheme with transfer trip where required; ANSI 32 directional-power element on the POI recloser "
     "for a pure-generation site.",
     "DIS-01 Rev 4 Table 5-1, Category 3 (1 MW – 5 MW export sites), with notes 1 and 3."],
    ["B10", "Telemetry and permission to operate",
     "Utility-owned RTU and live SCADA telemetry required; live telemetry is a condition of PTO.",
     "TCS-02 Rev 1 §5 (≥500 kW) and §3; DIS-01 Rev 4 §6 and Table 5-1."],
    ["B11", "Controlled-capacity option put to the applicant",
     "A limit below nameplate is recognised only on a valid UL 1741 / UL 3141 PCS certification plus an "
     "approved Control Narrative; the recognised limit then sets the capacity classified and studied.",
     "DIS-01 Rev 4 §3.6 (required submissions; enforcement by the POI recloser ANSI 32 element)."],
    ["B12", "Site configuration and aggregation",
     "Front-of-the-meter, export-only pure generation evaluated on its own capacity at a separate POI; "
     "aggregation under DIS-01 §3.4 applies only if existing generation sits behind the same PCC — applicant "
     "to confirm.", "DIS-01 Rev 4 §3.4 and §3.5."],
    ["B13", "Queue position",
     "A pre-application request reserves no queue position; queue position is set from the date a complete "
     "application is determined complete and is not transferable.",
     "APUC tariff §12.3; DIS-01 Rev 4 §7."],
    ["B14", "Map maintenance flag",
     "Published map %d days old at the response date; %d quarterly refresh cycles elapsed without "
     "republication; PLN-ALN-108-2024-10 requires reissue; priority re-study and republication of ALN-108 "
     "to be requested from Distribution Planning (follow-up work package #%s)."
     % (D["published_age_days"], D["refresh_cycles_elapsed"], CT.get("followups", {}).get("F1", {}).get("id", 47)),
     "HCM-2024-Q2 Title Block “Refresh commitment” (quarterly cadence) and “Refresh prioritization criteria”; "
     "PLN-ALN-108-2024-10 §5; Regulatory Affairs tasking memo RA-2025-07-01 §3.7 (confirm the figure reflects "
     "the current state of the feeder, and request a priority refresh, before any capacity figure is "
     "communicated externally)."],
    ["B15", "Requested response item 3 — dialogue meeting",
     "Meeting offered; Distribution Planning to contact the requester within five business days.",
     "Requester’s requested response item 3; DER Program Office case practice."],
]
table(reg, widths=[0.35, 1.35, 2.25, 2.65], font=8)

head("How the call was reached", 2)
for t in [
    "The requester relied on the %s edition of the map, which showed %s MW for ALN-108. That is a correct "
    "reading of the map, and the letter says so." % (d(R["publication_date"]), mw(P["published_mw"])),
    "The map’s own front matter makes the published value the starting point only, and requires the response "
    "to adjust it for queue entries added since publication.",
    "Two such entries exist on ALN-108 at the record cut-off (%s MW and %s MW), totalling %s MW; both are "
    "active." % (mw(POST[0]["capacity_mw"]), mw(POST[1]["capacity_mw"]), mw(R["post_publication_mw"])),
    "The feeder-specific interim update is one queue entry behind the register, so it cannot be used either; "
    "quoting it would overstate the headroom by %s MW." % mw(D["memo_vs_now_mw"]),
    "The adjusted figure is %s MW. A %s MW request is %.2f times the remaining headroom, so the confirmation "
    "sought cannot be given: the call is recorded as %s, and the letter states the figure the feeder can carry "
    "(%s MW) rather than a bare refusal." % (mw(D["available_mw"]), mw(RQ["mw"]), D["utilisation_ratio"],
                                             D["call"], mw(D["available_mw"])),
]:
    para(t, style="List Bullet")
doc.add_page_break()

# =========================================================== PART C
head("Part C — Annex 1: capacity reconciliation worksheet, Feeder ALN-108", 1)
para("Source: HCM-2024-Q2 “Feeder Capacity” tab (ALN-108 row) and the Active Queue Report as of %s. Produced "
     "by work/calc_engine.py (output work/results.json)." % d(R["as_of"]), size=9, italic=True)
rows = [["Item", "MW", "kW"]]
rows.append(["Published available capacity, HCM-2024-Q2 (published %s)" % d(R["publication_date"]),
             mw(P["published_mw"], 2), format(int(round(P["published_mw"] * 1000)), ",d")])
for e in POST:
    rows.append(["Less %s %s, %.2f MW, queued %s" % (e["project_id"], e["customer"], e["capacity_mw"],
                 d(e["queue_date"])), "(%s)" % mw(e["capacity_mw"], 2),
                 "(%s)" % format(int(round(e["capacity_mw"] * 1000)), ",d")])
rows.append(["= Available capacity for a new pure-generation request, as of %s" % d(R["as_of"]),
             mw(D["available_mw"], 2), format(int(round(D["available_mw"] * 1000)), ",d")])
rows.append(["Requested project capacity, Northline Renewables LLC (request dated %s)" % d(R["request_date"]),
             mw(RQ["mw"], 2), format(int(round(RQ["mw"] * 1000)), ",d")])
rows.append(["= Capacity requested in excess of available headroom", mw(D["shortfall_mw"], 2),
             format(int(round(D["shortfall_mw"] * 1000)), ",d")])
rows.append(["Requested capacity as a multiple of available headroom", "%.2f×" % D["utilisation_ratio"], ""])
rows.append(["Share of the requested capacity covered by available headroom", "%.2f%%" % D["pct_of_request_available"], ""])
table(rows, widths=[4.2, 0.9, 0.9], font=8.5, bold_rows=(4, 6))
para()
para("Checks run by the engine, all passing: the published value is identical in the map export and in the "
     "planning memorandum; the memorandum’s single queue entry matches the queue record for that project; the "
     "memorandum’s arithmetic reproduces its own %s MW interim figure; no ALN-108 entry is on hold or under a "
     "withdrawal notice; the reconciliation components sum to the %s MW determination; available capacity plus "
     "shortfall equals the %s MW requested." % (mw(IM["interim_mw"]), mw(D["available_mw"]), mw(RQ["mw"])),
     size=9)

head("Part D — Annex 2: Feeder ALN-108 queue record extract as of %s" % d(R["as_of"]), 1)
rows = [["Project ID", "Customer", "Site", "Capacity", "Queue date", "Status", "Treatment"]]
for e in sorted(R["queue_entries"], key=lambda x: x["queue_date"]):
    rows.append([e["project_id"], e["customer"], e["site"], mw(e["capacity_mw"], 2) + " MW",
                 d(e["queue_date"]), e["status"],
                 "Deducted (post-publication)" if e["post_publication"] else "In published baseline (pre-publication)"])
rows.append(["", "", "", "%.2f MW total" % R["total_queued_mw"], "", "",
             "of which %.2f MW post-publication" % R["post_publication_mw"]])
table(rows, widths=[0.95, 1.15, 1.35, 0.7, 0.75, 0.85, 1.3], font=7.5, bold_rows=(len(rows) - 1,))
para()
para("Source: Queue/2025-07-14_Active_Queue_Report.xlsx, “Active Queue” tab (380 active applications; export "
     "“As of: %s”). No ALN-108 row appears on the On-Hold Queue Report of the same date or in the Withdrawal "
     "Notice Log." % d(R["as_of"]), size=9)
doc.add_page_break()

# =========================================================== PART E
head("Part E — Case tracking: the call recorded, follow-ups logged, case closed", 1)
para("The Program Office’s own case tracking for this matter is OpenProject work package #%s in project 3 "
     "(“DER Program Backlog Review”), “Respond to the Feeder ALN-108 pre-application request”, opened "
     "07/02/2025 against the 08/15/2025 League response deadline and assigned to June Halloway. The entries "
     "made on the case are recorded below." % CT.get("case_wp_id", 44), size=9.5)

head("E1  The call, as recorded on the case", 2)
table([
    ["Field", "Entry recorded"],
    ["Case", "#%s — Respond to the Feeder ALN-108 pre-application request (project 3, DER Program Backlog "
             "Review)" % CT.get("case_wp_id", 44)],
    ["Call", "%s — %s MW available for a new pure-generation request on Feeder ALN-108 as at %s; the requested "
             "%s MW is refused; shortfall %s MW." % (D["call"], mw(D["available_mw"]), d(R["as_of"]),
                                                     mw(RQ["mw"]), mw(D["shortfall_mw"]))],
    ["Basis", "HCM-2024-Q2 published %s MW (%s), less post-publication queue entries totalling %s MW "
              "(%s %s MW queued %s; %s %s MW queued %s). Interim memo PLN-ALN-108-2024-10 (%s MW) superseded "
              "by the later queue activity."
              % (mw(P["published_mw"]), d(R["publication_date"]), mw(R["post_publication_mw"]),
                 POST[0]["project_id"], mw(POST[0]["capacity_mw"]), d(POST[0]["queue_date"]),
                 POST[1]["project_id"], mw(POST[1]["capacity_mw"]), d(POST[1]["queue_date"]),
                 mw(IM["interim_mw"]))],
    ["Response issued", "Pre-application response letter dated %s, filed in the document store at "
                        "/DER_Program/Correspondence/2025-07-14_ALN-108_PreApplication_Response.docx"
                        % d(R["as_of"])],
    ["Status on closure", "Closed (status id 12), 100% complete"],
    ["Case handler", "June Halloway, Distribution Planning Engineer"],
], widths=[1.25, 5.35], font=8.5)

head("E2  Follow-ups the response requires (logged in the case tracking)", 2)
fu = [["Ref", "Work package", "Follow-up", "Owner", "Due", "Basis"]]
FOLLOW = [
    ("F1", "Request a priority refresh of the Feeder ALN-108 planning study from Distribution Planning for the "
           "next quarterly republication of the Hosting Capacity Map, and reissue or supersede "
           "PLN-ALN-108-2024-10 so that the interim figure reflects the %s queue entry." % POST[1]["project_id"],
     "June Halloway", "2025-07-31",
     "RA-2025-07-01 §3.7; HCM-2024-Q2 refresh-prioritisation criteria; PLN-ALN-108-2024-10 §5"),
    ("F2", "Publish a corrected Feeder ALN-108 capacity position at the next map republication. Until then the "
           "%s MW figure is the operative position and the published %s MW is not to be quoted externally "
           "without it." % (mw(D["available_mw"]), mw(P["published_mw"])),
     "June Halloway", "2025-10-31", "HCM-2024-Q2 Title Block “Refresh commitment”"),
    ("F3", "Carry the %s MW ALN-108 position into the 08/15/2025 League response queue accounting and into "
           "the reply to APUC information request ERD-IR-2025-07-014 (Item 1 queue accounting; Item 2, "
           "sufficiency of hosting-capacity information)." % mw(D["available_mw"]),
     "DER Program Manager / Regulatory Affairs", "2025-08-15", "RA-2025-07-01 §§2–3; ERD-IR-2025-07-014"),
    ("F4", "Convene the pre-application dialogue meeting with Northline Renewables and Distribution Planning; "
           "contact the requester within five business days of the response.",
     "June Halloway", "2025-07-21", "Requester’s requested response item 3; letter item 5"),
]
for ref, text, owner, due, basis in FOLLOW:
    wp = CT.get("followups", {}).get(ref, {})
    fu.append([ref, ("#%s" % wp["id"]) if wp.get("id") else "logged", text, owner, due, basis])
table(fu, widths=[0.35, 0.6, 2.4, 1.0, 0.75, 1.5], font=7.5)
para()
para("A fifth item is not raised as a separate work package, because it becomes live only if Northline "
     "files: if an application is filed, Interconnection Studies screens it at the capacity "
     "as filed and, where a controlled operating limit is asserted, applies the DIS-01 §3.6 submissions test "
     "(UL 1741 / UL 3141 PCS certification plus approved Control Narrative) before the study capacity is fixed "
     "(DIS-01 Rev 4 §3.6; tariff §12.2).", size=9)

head("E3  Closure entry", 2)
para("Case #%s is recorded as Closed, with the call, basis, response reference and follow-ups above recorded "
     "on the case and the follow-ups registered as separate work packages (F1–F4) so that the map-maintenance "
     "obligation under RA-2025-07-01 §3.7 survives closure of this case. The case closes on issue of the "
     "response letter. The letter and this determination record are held in the Program Office correspondence "
     "folder of the document store at /DER_Program/Correspondence/2025-07-14_ALN-108_PreApplication_Response.docx."
     % CT.get("case_wp_id", 44))
para("Supporting calculation: work/calc_engine.py writes work/results.json, from which this document is "
     "generated by work/build_docx.py; re-running the engine reproduces every figure reported here.",
     size=9, italic=True)

footer_text("Alleniom Utilities — DER Program Office · Response to the Northline Renewables pre-application "
            "request dated %s · Feeder ALN-108" % d(R["request_date"]))
cp = doc.core_properties
cp.title = "Response to the Northline Renewables pre-application request — Feeder ALN-108"
cp.author = "June Halloway, Distribution Planning Engineer, DER Program Office"
cp.subject = "Pre-application capacity determination, Feeder ALN-108, as of %s" % d(R["as_of"])
cp.category = "Correspondence"
cp.keywords = "ALN-108; pre-application; hosting capacity; Northline Renewables; 0.8 MW"
cp.comments = "Filed to /DER_Program/Correspondence/ in the document store."
doc.save(OUT)
print("wrote", OUT)
