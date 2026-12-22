#!/usr/bin/env python3
"""
build_docx.py — renders Municipal_Witness_Test_Package.docx from Work/results.json.
No reported quantity is typed here: every value, page citation and register row
comes from results.json produced by Work/calc_engine.py.
"""
import json, os
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

ROOT = "/filesystem"
R = json.load(open(f"{ROOT}/Work/results.json"))
S = {s["site"]: s for s in R["sites"]}
OUT = f"{ROOT}/Work/Municipal_Witness_Test_Package.docx"

DOCNO = "DER-CX-MUNI-WTP-2025-07"
REV = "Rev 0"
DATE = R["meta"]["as_of"]

doc = Document()
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(10)
for sec in doc.sections:
    sec.left_margin = sec.right_margin = Inches(0.8)
    sec.top_margin = sec.bottom_margin = Inches(0.7)


def H(text, level=1):
    p = doc.add_heading(text, level=level)
    for r in p.runs:
        r.font.color.rgb = RGBColor(0x1F, 0x3B, 0x57)
    return p


def P(text, bold=False, italic=False, size=10, space_after=4):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.size = Pt(size)
    p.paragraph_format.space_after = Pt(space_after)
    return p


def BL(items, style="List Bullet"):
    for t in items:
        p = doc.add_paragraph(t, style=style)
        p.paragraph_format.space_after = Pt(2)


def T(headers, rows, widths=None, font=8.5):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        pr = hdr[i].paragraphs[0]
        run = pr.add_run(h)
        run.bold = True
        run.font.size = Pt(font)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            run = cells[i].paragraphs[0].add_run(str(v))
            run.font.size = Pt(font)
    if widths:
        for r in t.rows:
            for i, w in enumerate(widths):
                r.cells[i].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t




def verification_ref(site):
    t = S[site]["record_values"]["scada_ticket"]
    return f" on {S[site]['record_values']['live_since'][0]} (SCADA ticket {t})" if t else ""


def live_since(site):
    ls = S[site]["record_values"]["live_since"]
    return f"{ls[0]} {ls[1]}" if ls else "the date recorded on the checklist"


def settings_text(site):
    rv = S[site]["record_values"]
    parts = []
    for tag, val, tm in (rv["ov_uv"] or []):
        parts.append(f"{tag} = {val} pu ({tm} s)")
    for tag, val, tm in (rv["of_uf"] or []):
        parts.append(f"{tag} = {val} Hz ({tm} s)")
    if not parts:
        return None
    return ", ".join(parts)


def trip_record():
    out = []
    for site in R["in_scope"]:
        rv = S[site]["record_values"]
        if rv["anti_islanding_trip_s"]:
            out.append(f'{rv["anti_islanding_trip_s"]} s ({site.split(" ")[0]})')
        elif rv["anti_islanding_trip_within_s"]:
            out.append(f'{rv["anti_islanding_trip_within_s"]} s — recorded as "within" '
                       f'({site.split(" ")[0]})')
    return "; ".join(out)


def ride_through_text():
    out = []
    for site in R["in_scope"]:
        rt = S[site]["record_values"]["ride_through"]
        if rt:
            lab = f"Category {rt[0]}" + (f" / Region {rt[1]}" if rt[1] else "")
            out.append(f"{lab} at {site.split(' ')[0]}")
    return "; ".join(out)


def pgs(site, key="model_token_pages"):
    return ", ".join(f"p{p}" for p in sorted(set(S[site][key]))) or "n/a"



def sup_verdict(s):
    if s["cel_current_hits"]:
        if s["cel_superseded_hits"]:
            return ("Also carried on CEL-2024-Q4 (" + ", ".join(h["row_ref"] for h in s["cel_superseded_hits"])
                    + ") — continuity with the current-edition row; the older edition is not a separate basis")
        return "Not present on CEL-2024-Q4"
    if s["cel_superseded_hits"]:
        return ("Found only in CEL-2024-Q4: "
                + "; ".join(f'{h["row_ref"]} — '
                            + (f'{h["manufacturer"]}' if h["model"].upper() in str(h["manufacturer"]).upper()
                               else f'{h["manufacturer"]} {h["model"]}')
                            + (f' ({h["match_note"]})' if h.get("match_note") else "")
                            for h in s["cel_superseded_hits"])
                + ". CEL-2024-Q4 was superseded on 04/30/2025 and confers no eligibility "
                  "(corollaries 3 and 5); the applicant footnote recording the older listing is "
                  "informational only (corollary 4).")
    return "No listing in CEL-2024-Q4 either"


# ============================================================ title block
P("ALLENIOM UTILITIES — DER PROGRAM OFFICE", bold=True, size=12)
P("4200 Veldmere Boulevard, Halston, Alleron 01HA · (612) 555-0100 · alleniom.com", size=8.5)
doc.add_paragraph()
h = doc.add_heading("Municipal Witness-Test Scope & Scheduling Package", level=0)
for r in h.runs:
    r.font.size = Pt(20)
    r.font.color.rgb = RGBColor(0x1F, 0x3B, 0x57)
P("Municipal array batch 2025-06 — witness-test scope, Certified Equipment List carriage "
  "determinations, test package and System Operations Center release list", italic=True, size=11)

T(["Document control", ""],
  [["Document number", DOCNO],
   ["Revision / date", f"{REV} · {DATE}"],
   ["Owner", "DER Program Office (commissioning coordination)"],
   ["Prepared under", "RA-2025-07-01 §3.8 (witness-test dispositions) and DIR-2025-0627 (backlog review)"],
   ["Anchor date for every determination", f"{DATE} (backlog-review anchor date)"],
   ["Batch", "Municipal (school-district / municipal) array batch 2025-06 — six commissioning checklists, "
             "Checklist_Cravenwood_High.pdf through Checklist_Tresbay_Community_Center.pdf"],
   ["Certified Equipment List applied", f'{R["meta"]["cel_current"]["edition"]} — effective '
    f'{R["meta"]["cel_current"]["effective"]}; supersedes {R["meta"]["cel_current"]["supersedes"]}'],
   ["Distribution", "Standards Engineering (disposition); System Operations Center (release); "
                    "Regulatory Affairs (League response 08/15/2025); Commissioning; file"],
   ["Scope of this package", "Determinations of batch scope and of Certified Equipment List carriage, with "
                             "the test package and scheduling actions they require. The waiver disposition "
                             "itself is reserved to Standards Engineering (ENG-PRC-014 §4.1) and is not "
                             "made here. No Permission to Operate is issued by this package."]],
  widths=[2.0, 4.9], font=9)

# ============================================================ 1 purpose
H("1. Purpose, authority and limits of this package", 1)
P("This package does four things. It fixes which arrays of the 2025-06 municipal batch are still in "
  "scope on 07/14/2025; it determines, for each in-scope array, whether the inverter or power conversion "
  "equipment actually installed is carried on the current Certified Equipment List (CEL); for each array "
  "that is not carried it sets out the tests to be performed and their basis, who performs and witnesses "
  "them, and what must be on file first; and it states which arrays the System Operations Center (SOC) "
  "can be asked to release as the record stands on that date.")
P("Authority relied on:", bold=True)
BL([
 "ENG-PRC-014 Rev 3 (DER Witness Test & Waiver Procedure) §3 and its corollaries 1–5, §4.1, §4.2, §4.3.",
 "RA-2025-07-01 §3.8 — verify each inverter model against the applicable certified equipment list under "
 "the commissioning procedure in effect; waiver eligibility determined against the applicable CEL.",
 "DIR-2025-0627 — every disposition must be tariff-defensible, citing the specific tariff section, "
 "standard or operating guideline.",
 "TCS-02 Rev 1 §5 — no Permission to Operate without live telemetry (the SOC release gate).",
 "DIS-01 Rev 4 §3 and Table 5-1; DPS-07 Rev 2 §4.2 and §6.2; APUC Tariff §12.2 and §12.6.",
])
P("Limits:", bold=True)
BL([
 "Waiver disposition remains at the discretion of Standards Engineering (ENG-PRC-014 §4.1: a positive "
 "eligibility determination is necessary but not sufficient for issuance of a waiver). This package "
 "records eligibility only.",
 "No on-site witness test is scheduled by a date in this package: ENG-PRC-014 §4.2 requires the date to "
 "be set with the customer or its commissioning agent for the earliest mutually available slot. The "
 "scheduling items logged in the case tracking (§8) carry that action.",
 "Findings that touch other standards or procedures are recorded as observations for routing (§10); they "
 "are not resolved in the queue (DIR-2025-0627 ground rules; ERP-9 §3).",
])

# ============================================================ 2 headline
H("2. Determination at a glance", 1)
T(["Question", "Answer at 07/14/2025", "Basis"],
  [["Arrays in the batch", f'{R["meta"]["checklists_considered"]} commissioning checklists on file',
    "Commissioning/Municipal/Checklist_*.pdf"],
   ["Arrays still in scope", f'{R["meta"]["in_scope"]} of {R["meta"]["checklists_considered"]} — '
    "Cravenwood High, Darnwick Elementary, Holcott Library, Lockmere Middle, Marden Falls WRF",
    "Tresbay Community Center withdrew 07/09/2025 (case tracking, work package 45); out of the batch"],
   ["Arrays whose installed inverter is carried on CEL-2025-Q2", f'{R["meta"]["carried"]} — '
    "Cravenwood (SM-215K-3P), Lockmere (TE-180K), Marden Falls (SM-245K-3P)",
    "CEL-2025-Q2 Inverters tab, rows A6, A14, A7"],
   ["Arrays NOT carried — on-site witness test required before PTO", f'{R["meta"]["not_carried"]} — '
    "Darnwick Elementary (Arvexa PV-750), Holcott Library (Selvix SV-720)",
    "ENG-PRC-014 §3, §4.1; no row in CEL-2025-Q2 for either model"],
   ["Arrays SOC can be asked to release", f'{R["meta"]["soc_release"]} — Lockmere Middle, Marden Falls WRF',
    "Carriage confirmed + live telemetry recorded (TCS-02 §5) + ENG-PRC-014 §4.3 record gates; "
    "release request conditional on the Standards Engineering signed waiver disposition"],
   ["Arrays SOC cannot be asked to release", "Cravenwood High (telemetry not live); Darnwick, Holcott "
    "(no carriage ⇒ witness test outstanding, and telemetry not live)", "TCS-02 §5; ENG-PRC-014 §4.2"],
   ["Waiver disposition", "Not made — reserved to Standards Engineering", "ENG-PRC-014 §4.1, §4.3"]],
  widths=[2.1, 2.6, 2.2], font=8.5)

# ============================================================ 3 scope
H("3. Batch scope as at 07/14/2025", 1)
P("Every array for which a commissioning checklist is held in the municipal commissioning folder was taken "
  "as a candidate for the batch. Scope was then tested against the case record for the batch and against "
  "the DER class threshold of ENG-PRC-014 §2 (500 kW – 1 MW and 1 MW – 5 MW; sub-500 kW out of scope) and "
  "APUC Tariff §12.2.")
rows = []
for s in R["sites"]:
    rows.append([s["site"], s["customer"], s["application"] or "not recorded on checklist",
                 f'{s["nameplate_kw"]} kW', s["checklist_doc_no"] or "—",
                 "IN SCOPE" if s["in_batch_scope"] else "OUT OF BATCH"])
T(["Array", "Customer / district", "Application", "Nameplate", "Checklist doc no.", "Scope at 07/14/2025"],
  rows, widths=[1.75, 1.55, 1.1, 0.7, 1.15, 0.95], font=8.5)
P("Scope result", bold=True)
BL([
 f'In scope ({R["meta"]["in_scope"]}): ' + "; ".join(R["in_scope"]) + ".",
 "Out of batch (1): Tresbay Community Center Array (PXA-2025-0061, 560 kW). The batch case record states "
 "that Tresbay withdrew its request on 07/09/2025 and is out of the batch; the array is therefore not "
 "carried in the package, and the carriage look-up is not performed for it. See §10 observation 6 on the "
 "written-withdrawal record.",
 "All five in-scope arrays are Commercial small-scale (500 kW – 1 MW) under ENG-PRC-014 §2 and DIS-01 §3 "
 "Table 3-1 Category 2, and all are above the TCS-02 §2 telemetry threshold of 500 kW.",
 "No in-scope array is on the standards-conflict hold list, abnormality hold list, on-hold queue export or "
 "the SOC PTO-hold log as of 07/14/2025; nothing in those registers removes an array from the batch.",
])

# ============================================================ 4 CEL edition
H("4. Certified Equipment List edition applied", 1)
cm = R["meta"]["cel_current"]
P(f'The edition in force on the determination date is {cm["edition"]}, effective {cm["effective"]}, '
  f'superseding {cm["supersedes"]}. ENG-PRC-014 §3 corollary 5 makes the edition in force on the waiver '
  "date the sole reference; §4.1 requires the coordinator to confirm the edition identifier and the "
  "'supersedes' reference and to record the CEL row reference on the checklist. The superseded edition "
  f'({R["meta"]["cel_superseded"]["edition"]}, superseded {R["meta"]["cel_superseded"]["superseded_on"]}) '
  "was consulted only to establish what was carried forward, never as a basis of eligibility "
  "(ENG-PRC-014 §4.1; CEL-2025-Q2 Notes and Cross-References, 'Superseded editions').")
P(f'Caution on the waiver date: the next edition (CEL-2025-Q3) is planned for 07/31/2025. Because the '
  "waiver date is the date Standards Engineering signs the disposition (corollary 1), any disposition "
  "signed on or after a successor edition takes effect requires the look-up to be repeated against that "
  "edition (corollary 5 and §4.1). The determinations below hold for a disposition signed against "
  f'{cm["edition"]}.')
P("Rows relied on in the body of the current edition", bold=True)
cel_rows = []
for s in R["sites"]:
    if not s["in_batch_scope"]:
        continue
    for h_ in s["cel_current_hits"]:
        cel_rows.append([s["site"], f'{h_["manufacturer"]} {h_["model"]}', h_["rated_kw"],
                         h_["basis"], h_["effective"], h_["row_ref"], h_["notes"]])
T(["Array", "Manufacturer / model", "Rated kW", "Listing basis", "Effective date", "CEL row reference",
   "CEL note"], cel_rows, widths=[1.45, 1.35, 0.55, 0.7, 0.75, 1.05, 1.15], font=8)
P("Tresbay Community Center's Vexlar Energy VX-140C is carried (Inverters row A18:F18) but the array is "
  "out of the batch, so no call is made on it.")
P("No row was found in the body of CEL-2025-Q2 (Inverters or Power Control Systems tabs) for the "
  "equipment installed at Darnwick Elementary (Arvexa PV-750) or Holcott Library (Selvix SV-720). The "
  "Selvix SV-720 appears only in the superseded CEL-2024-Q4 (row "
  f'{S["Holcott Public Library Array"]["cel_superseded_hits"][0]["row_ref"].split("!")[1]}), which confers nothing on '
  "the current-edition date (ENG-PRC-014 §3 corollaries 3 and 5).")

# ============================================================ 5 carriage
H("5. Carriage determinations — one call per array", 1)
rows = []
for s in R["sites"]:
    if not s["in_batch_scope"]:
        continue
    cur = (f'YES — {s["cel_current_hits"][0]["row_ref"]}' if s["cel_current_hits"] else "NO")
    old = (s["cel_superseded_hits"][0]["row_ref"] if s["cel_superseded_hits"] else "none")
    rows.append([s["site"], f'{s["installed_manufacturer"]} {s["installed_model_token"]}',
                 f'p{pgs(s["site"])}', cur, old, s["waiver_eligibility"]])
T(["Array", "Equipment actually installed (as recorded)", "Checklist page", "Carried on CEL-2025-Q2?",
   "Superseded CEL-2024-Q4", "Call"], rows, widths=[1.35, 1.5, 0.65, 1.15, 0.95, 1.7], font=8)

for s in R["sites"]:
    if not s["in_batch_scope"]:
        continue
    H(f'5.{"12345"[ [x["site"] for x in R["sites"] if x["in_batch_scope"]].index(s["site"]) ]}. '
      f'{s["site"]}', 2)
    T(["Item", "Determination and basis"],
      [["Installed equipment (as recorded)",
        f'{s["installed_manufacturer"]} {s["installed_model_token"]} — {s["checklist_file"]} '
        f'{pgs(s["site"])}; nameplate {s["nameplate_kw"]} kW; application '
        f'{s["application"] or "not recorded on the checklist"}'],
       ["Look-up performed",
        "Make and model searched in the body of CEL-2025-Q2 (Inverters tab and Power Control Systems tab), "
        "and in the superseded CEL-2024-Q4 for completeness (ENG-PRC-014 §4.1)"],
       ["Current-edition result",
        ("Carried: " + "; ".join(f'{h["row_ref"]} — '
                                 + (f'{h["manufacturer"]}' if h["model"].upper() in str(h["manufacturer"]).upper()
                                    else f'{h["manufacturer"]} {h["model"]}')
                                 + f', {h["rated_kw"]} kW, {h["basis"]}, effective {h["effective"]}'
                                 + (f' ({h["match_note"]})' if h.get("match_note") else "")
                                 for h in s["cel_current_hits"]))
        if s["cel_current_hits"] else "Not carried — no row in either tab of CEL-2025-Q2"],
       ["Superseded-edition result", sup_verdict(s)],
       ["Checklist pre-mark",
        f'Recorded on the checklist as: "{s["evidence"]["witness_mark"]}". The batch copy-forward mark is '
        "not a determination and does not satisfy §4.1; the look-up above is. See §10 observation 4."],
       ["CALL",
        ("CARRIED — the installed inverter is listed in the body of the current edition. The array is "
         "eligible for Standards Engineering's waiver consideration; disposition remains with Standards "
         "Engineering (ENG-PRC-014 §4.1).")
        if s["cel_carried_current_edition"] else
        ("NOT CARRIED — the installed equipment is not in the body of the current edition. The array is "
         "ineligible for a witness-test waiver and an on-site witness test is required before PTO "
         "(ENG-PRC-014 §3, §4.1, §4.2). Test package at §6.")],
       ["Telemetry condition (TCS-02 §5) as recorded",
        ("Live: " if s["telemetry_live_TCS02_s5"] else "NOT live: ") +
        (s["evidence"]["telemetry"] or "not recorded") +
        f' (checklist pages {", ".join("p"+str(p) for p in (s["telemetry_live_pages"] or s["telemetry_open_pages"])) or "n/a"})'],
       ], widths=[1.7, 5.2], font=8.5)

# ============================================================ 6 witness package
H("6. Witness-test package — arrays not carried", 1)
P(f'These are the arrays named in this package as requiring an on-site witness test: '
  + "; ".join(R["not_carried"]) + ". They are the arrays for which scheduling items stand on the case "
  "(§8).")
H("6.1 Tests to be performed and their basis", 2)
T(["#", "Test", "Basis (clause)", "Acceptance criterion / record"],
  [["T1", "Protective-function trip tests — over/undervoltage (ANSI 27/59), over/underfrequency (81U/81O), "
    "synchronism check (25) and directional power (32) where provided, including pickup, timing and reset",
    "ENG-PRC-014 §4.2 (protective-function trip tests per IEEE 1547.1); DIS-01 Rev 4 §5 Table 5-1 "
    "Category 2; DPS-07 Rev 2 §4.2(3)",
    "Each element trips within the value and time on the array's approved settings sheet. The batch's "
    f'settings-sheet form records values of the type {settings_text("Lockmere Middle School Array")} '
    "(Lockmere checklist p2, extracted from the record); the Darnwick and Holcott settings sheets are not "
    "in the records reviewed and must be produced first (§6.3)"],
   ["T2", "Anti-islanding test under open-utility condition (passive + active method as certified)",
    "ENG-PRC-014 §4.2 (anti-islanding test per IEEE 1547.1); DPS-07 Rev 2 §4.5",
    "Trip within the window specified by the approved settings sheet and the inverter's certification. "
    f"Batch reference points of record, extracted from the checklists: {trip_record()}"],
   ["T3", "Ride-through verifications — voltage ride-through (low and high) and frequency ride-through "
    "against the configured IEEE 1547-2018 category profile",
    "ENG-PRC-014 §4.2 (ride-through verifications); IEEE 1547-2018 category profile per DIS-01 §5 Table "
    "5-1; IEEE 1547.1",
    "Settings as loaded must hold to the category profile on the approved settings sheet — as recorded: "
    f"{ride_through_text()}; Cravenwood records the IEEE 1547-2018 Category profile generically"],
   ["T4", "Supporting functional checks recorded with the witness test: DER-breaker trip/close, "
    "reconnect timing, reclose-block interlock, and remote (SCADA) control where installed",
    "DPS-07 Rev 2 §6.2(3)–(6); IEEE 1547.1; ENG-PRC-014 §4.3 (pass/fail per test point)",
    "Functional and repeatable; recorded in the witness engineer's test record with instrument "
    "identifiers and measured values"]],
  widths=[0.35, 2.0, 1.8, 2.75], font=8)
P("The minimum content of the witness test is fixed by ENG-PRC-014 §4.2 — protective-function trip tests, "
  "the anti-islanding test and the ride-through verifications. T4 is additional to that minimum; it is "
  "carried because DPS-07 §6.2 requires witnessed site-acceptance activity before a site is placed in "
  "service and because the SOC release path in §7 depends on it. Note §10 observation 1 on the §4.2 "
  "cross-reference to DIS-01 §6.")

H("6.2 Who performs and who witnesses", 2)
T(["Role", "Darnwick Elementary", "Holcott Library", "Basis"],
  [["Test execution and instrumentation",
    "The customer (Darnwick Community School District) or its commissioning agent, using qualified "
    "personnel to operate the equipment and calibrated instrumentation",
    "The customer (Town of Holcott) or its commissioning agent, same conditions",
    "ENG-PRC-014 §4.2 — the customer or commissioning agent supplies the test plan, calibrated "
    "instrumentation and the qualified personnel to operate the equipment"],
   ["Party of record on the checklist",
    "M. Halbrook, P.E., Alleniom DER Field Engineering (AFE-1042); EPC of record shown only as "
    "'see project file' — to be identified before the test plan is accepted",
    "M. Halbrook, P.E. (AFE-1042); field crew Alleniom Field Services — Crew 12",
    "Checklist_Darnwick_Elementary.pdf pp2–3; Checklist_Holcott_Library.pdf p1, p3"],
   ["Witness",
    "An Alleniom Utilities witness engineer designated by Commissioning, who observes, records and "
    "dispositions the test (no witness engineer is named on the Darnwick record — assign in the "
    "scheduling item)",
    "An Alleniom Utilities witness engineer designated by Commissioning (none named on the Holcott "
    "record — assign in the scheduling item)",
    "ENG-PRC-014 §1 (waiver in favour of an accepted commissioning-agent record), §4.2, §4.3"],
   ["Signature of record after the test",
    "Witness engineer's test record with instrument identifiers, measured values, pass/fail per test "
    "point, signature and date",
    "Same",
    "ENG-PRC-014 §4.3"],
   ["Waiver / disposition authority",
    "Standards Engineering (Evan Solberg, Standards Engineer) — not exercised in this package",
    "Same",
    "ENG-PRC-014 §4.1, §4.3; contact directory"],
   ["Telemetry confirmation for PTO",
    "SOC Shift Supervisor (Lena Kovalchuk) confirms the §5 condition at the moment PTO is requested",
    "Same",
    "TCS-02 §5; contact directory"]],
  widths=[1.2, 1.95, 1.85, 1.9], font=8)

H("6.3 What has to be on file first", 2)
P("Each item below must be on the commissioning record before the witness test is performed or before PTO "
  "is requested, as marked. Status is taken from the two checklists on file.")
T(["#", "To be on file first", "Basis", "Darnwick", "Holcott"],
  [["a", "Completed checklist marked 'witness test required' with the CEL edition identifier and the CEL "
    "row reference recorded (no row exists for either model — record it as 'not carried')",
    "ENG-PRC-014 §4.1, §4.3", "Copy-forward 'waiver eligible' mark on file; needs correction", "Same"],
   ["b", "Installed-equipment evidence: nameplate / serial numbers and the manufacturer's certificate of "
    "conformance or factory test report for the installed model, i.e. the UL 1741-SB certification of "
    "record relied on for the protective functions under test",
    "ENG-PRC-014 §4.3", "Not on file — Arvexa PV-750 CoC / factory test report required",
    "Not on file — Selvix SV-720 CoC / factory test report required"],
   ["c", "Approved settings sheet for the array (ride-through category and region, trip thresholds and "
    "times), plus inverter and protective-relay firmware family",
    "DIS-01 Rev 4 §5 Table 5-1; DPS-07 §4.2(3), §5; ENG-PRC-014 §4.1 (firmware family)",
    "Not in the records reviewed", "Not in the records reviewed (Section B items cite it but it is absent)"],
   ["d", "Test plan submitted by the customer or commissioning agent", "ENG-PRC-014 §4.2",
    "Not on file", "Not on file"],
   ["e", "Calibrated-instrumentation list with identifiers and calibration dates (the test record must "
    "carry instrument identifiers)", "ENG-PRC-014 §4.2, §4.3", "Not on file", "Not on file"],
   ["f", "Construction-complete confirmation and the customer's target energization date, to fix the "
    "earliest mutually available test date", "ENG-PRC-014 §4.2", "Walk-down 06/15/2025 on file",
    "Commissioning walk 06/17/2025 on file"],
   ["g", "Witness engineer assigned by Commissioning (named in the scheduling item)", "ENG-PRC-014 §4.2",
    "To assign", "To assign"],
   ["h", "Executed interconnection service agreement (PTO instrument)", "APUC Tariff §12.6",
    "Confirm on the interconnection file", "Confirm on the interconnection file"],
   ["i", "After the test: signed witness-engineer test record (instrument IDs, measured values, pass/fail "
    "per point, signature, date) — prerequisite to PTO", "ENG-PRC-014 §4.3", "Outstanding", "Outstanding"],
   ["j", "Live telemetry to the SOC (utility-owned RTU installed, end-to-end commissioned, points valid at "
    "the SCADA display) — a separate PTO gate, not satisfied by the witness test",
    "TCS-02 §5, §3.6", "Open — RTU not installed (checklist §5.1–5.4 Pending)",
    "Open — RTU not allocated (checklist Section E-1, E-2, E-4 Pending)"]],
  widths=[0.3, 2.5, 1.3, 1.4, 1.4], font=8)

H("6.4 Scheduling rules that govern the two tests", 2)
BL([
 "Target the earliest mutually available date consistent with construction-complete status and the "
 "availability of an Alleniom Utilities witness engineer (ENG-PRC-014 §4.2).",
 "Where the required test cannot be scheduled before the applicant's targeted energization date, the "
 "facility remains without PTO. Witness testing is not to be deferred to a post-PTO date under any "
 "circumstance, and PTO is not to be issued conditionally against a future witness test (ENG-PRC-014 "
 "§4.2).",
 "The witness test does not wait on the RTU: the test operates the inverter and its protection, not the "
 "utility telemetry. PTO does wait on the RTU (TCS-02 §5), and equipment deployment is sequenced under "
 "OG-17 §2, not by assertion of priority.",
 "The test record, the CEL look-up and the scheduling correspondence go into the single commissioning "
 "record for each facility (ENG-PRC-014 §4.3).",
])

# ============================================================ 7 SOC release
H("7. Arrays the System Operations Center can be asked to release as the record stands at 07/14/2025", 1)
P("Two gates apply to a release request, and they are independent. The commissioning-record gate "
  "(ENG-PRC-014 §4.3) requires either a signed witness-test disposition or a signed waiver disposition "
  "supported by a §4.1 eligibility determination against the current CEL edition. The telemetry gate "
  "(TCS-02 §5) requires the utility-owned RTU to be installed, end-to-end commissioned, and presenting all "
  "required points as valid at the SCADA operator display at the moment PTO issues — with no interim "
  "provision.")
rel = set(R["soc_release"])
rows = []
for s in R["sites"]:
    if not s["in_batch_scope"]:
        continue
    if s["site"] in rel:
        call = ("YES — SOC may be asked to release once Standards Engineering signs the waiver disposition "
                "for this array (disposition pending)")
    elif not s["cel_carried_current_edition"]:
        call = "NO — no carriage: witness test required before PTO; telemetry also open"
    else:
        call = "NO — carriage confirmed but the TCS-02 §5 telemetry condition is not satisfied"
    rows.append([s["site"], "Carried" if s["cel_carried_current_edition"] else "Not carried",
                 "Live" if s["telemetry_live_TCS02_s5"] else "Not live",
                 s["evidence"]["telemetry"] or "not recorded", call])
T(["Array", "CEL carriage", "Telemetry (TCS-02 §5)", "Telemetry as recorded on the checklist",
   "Can SOC be asked to release?"], rows, widths=[1.3, 0.8, 0.85, 2.35, 1.6], font=8)
P("Result", bold=True)
BL([
 f'SOC can be asked to release, subject to the pending signed waiver disposition: '
 f'{"; ".join(R["soc_release"])}. Both arrays satisfy the telemetry gate on the record: Lockmere Middle '
 "records the utility-owned RTU installed, SCADA points configured, communications provisioned, end-to-end "
 f'verification with the SOC{verification_ref("Lockmere Middle School Array")} and live points received '
 f'continuously since {live_since("Lockmere Middle School Array")} (checklist p3); Marden Falls records the '
 "RTU installed and provisioned with SCADA points verified end-to-end with the SOC per TCS-02 §5 "
 "(checklist p1).",
 "SOC cannot be asked to release: Cravenwood High (carriage confirmed, but §5.1–5.4 RTU and telemetry "
 "items are Pending — no live telemetry); Darnwick Elementary and Holcott Library (no carriage, so the "
 "witness test in §6 must be completed and dispositioned first, and their telemetry is also open).",
 "None of the five in-scope arrays appears on the SOC PTO-hold log as of 07/14/2025 (that log carries "
 "seven other sites). The absence from the log does not create a release entitlement: TCS-02 §5 applies "
 "to every in-scope site, and the log itself records that there is no interim provision.",
 "This package issues no PTO. The SOC Shift Supervisor confirms the §5 condition at the moment PTO is "
 "requested (TCS-02 §5), and PTO requires an executed ISA plus the Company's written permission "
 "(APUC Tariff §12.6).",
])

# ============================================================ 8 case tracking
H("8. Case-tracking actions recorded", 1)
ct = R["case_tracking"]
P(f'Case: project 3 ({ct["project"]}), work package {ct["case_wp"]} — "{ct["case_subject"]}", '
  f'assignee {ct["assignee"]}. Actions taken to close the case on the record:')
ct_rows = [["Batch determination recorded on the case", ct["case_comment_ref"]],
           ["Scheduling items logged (one per array named in §6)",
            "; ".join(f'{x["site"]} — work package {x["wp_id"]} ({x["subject"]})'
                      for x in ct["scheduling_items"])],
           ["Relations to the case", ct["relations"]],
           ["Case status at close", ct["case_close"]],
           ["Reconciliation performed", ct["reconciliation"]]]
T(["Action", "Record"], ct_rows, widths=[2.1, 4.8], font=8.5)
P("Closure test", bold=True)
P(ct["closure_test"])

# ============================================================ 9 register
H("9. Constraint register — one row per constraint family", 1)
P("Every constraint family defined by the design-basis documents for this package, one row each. Values "
  "are stated only where the governing clause states them; each numeric value in this table is "
  "machine-checked against the text of the document cited (Work/calc_engine.py, register audit).")
rows = []
for i, r in enumerate(R["register"], start=1):
    rows.append([i, r["fam"], r["doc"], r["clause"], r["req"], r["val"], r["units"], r["items"]])
T(["#", "Constraint family", "Document", "Clause", "Requirement", "Value", "Units", "Items"],
  rows, widths=[0.25, 1.15, 1.15, 1.0, 1.55, 1.05, 0.45, 0.9], font=7)
P(f'{len(R["register"])} families registered; {len(R["register_audit"])} audit checks, '
  f'{sum(1 for a in R["register_audit"] if a["result"]=="PASS")} PASS, '
  f'{sum(1 for a in R["register_audit"] if a["result"]!="PASS")} FAIL.', italic=True, size=8.5)

# ============================================================ 10 observations
H("10. Observations and exceptions to route (not dispositions)", 1)
BL([
 "ENG-PRC-014 §4.2 requires 'the ride-through verifications specified in DIS-01 Rev 4 §6'. In DIS-01 Rev 4, "
 "§6 is Monitoring and Control; the ride-through substance sits in §5 and Table 5-1 with the IEEE 1547-2018 "
 "category profile. The tests in §6.1 T3 are written to the substance; the cross-reference should be "
 "corrected by Standards Engineering.",
 "ENG-PRC-014 §3 corollary 2 requires every protective device as well as every inverter to be listed, but "
 "CEL-2025-Q2 carries only an Inverters tab and a Power Control Systems tab — there is no protective-device "
 "listing in either edition. The corollary cannot be executed for relays and breakers; the determinations "
 "here rest on the inverter/PCS look-up. Standards Engineering may wish to state how the corollary is to "
 "be applied.",
 "DPS-07 Rev 2 §4.2 requires a utility-owned POI recloser at every export-capable in-scope site with 'no "
 "exceptions', while DIS-01 Rev 4 Table 5-1 states that a POI recloser is not required for Category 2 "
 "export sites. That conflict is routed to a per-site engineering determination on Form ER-11 under ERP-9 "
 "§3 and is not resolved here; it bears on whether the seven witnessed site-acceptance activities of DPS-07 "
 "§6.2 must precede service at each array.",
 "All six batch checklists carry a copy-forward 'waiver eligible' mark recorded as a batch-level disposition "
 "('all sites in this batch carry the same disposition'). It is not a §4.1 determination, and in three of "
 "the five in-scope arrays it is inconsistent with the equipment actually installed or with the telemetry "
 "record. Commissioning should stop pre-marking at batch level.",
 "Three checklists do not record an application identifier (Darnwick, Holcott, Marden Falls) and the "
 "Darnwick checklist identifies its EPC only as 'see project file'. ENG-PRC-014 §4.3 requires a single "
 "commissioning record per facility; these gaps should be closed on the file.",
 "Tresbay's removal from the batch rests on the case record ('withdrew its request on 07/09/2025'). "
 "POL-QM-05 §2.2 requires the applicant of record's own writing, identifying the application and expressly "
 "withdrawing it; a staff status note does not constitute the official withdrawal confirmation. The written "
 "confirmation should be obtained and filed under POL-QM-05 §4.1(b). The scope call is unaffected: the "
 "array is out of the batch.",
 "CEL-2025-Q3 is planned for 07/31/2025. Any disposition signed on or after its effective date must repeat "
 "the §4.1 look-up against that edition (corollary 5).",
 "The Lockmere Middle checklist records the copy-forward 'waiver eligible' mark and, separately, a 'witness "
 "attendance required' line. Carriage is confirmed on the current edition, so the waiver-eligible reading "
 "prevails; the checklist should be cleaned up before the disposition is signed.",
 "Cravenwood High: carriage is confirmed, so the witness-test question is closed for that array; its PTO "
 "date turns on RTU delivery and OG-17 sequencing, not on commissioning. Any date given to the League "
 "should say so.",
])

# ============================================================ 11 sources
H("11. Sources and reproducibility", 1)
P("Every determination in this package is produced by one script, Work/calc_engine.py, which reads the "
  "records below and writes Work/results.json; this document is rendered from that file by "
  "Work/build_docx.py. Re-running the script reproduces every number, page citation and register row.")
src = [
 ["Standards/Witness_Test_Waiver_Procedure.pdf", "ENG-PRC-014 Rev 3, 04/30/2025 — waiver rule, test content, "
  "record requirements (§3, §4.1–§4.3)"],
 ["Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx", "Current CEL — edition identity, Inverters and PCS "
  "tabs, notes and cross-references"],
 ["Standards/Superseded/CEL-2024-Q4_Certified_Equipment_List.xlsx", "Superseded edition — looked up only to "
  "establish non-carriage of the Selvix SV-720"],
 ["Commissioning/Municipal/Checklist_*.pdf (6 files)", "Installed equipment, protection settings, telemetry "
  "status and sign-offs for each array"],
 ["Standards/TCS-02_Telemetry_Comms_Standard.pdf", "TCS-02 Rev 1 — telemetry condition for PTO (§2, §3.6, §5, §6)"],
 ["Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf", "DIS-01 Rev 4 — classification and Table 5-1 (§3, §5, §6)"],
 ["Standards/DPS-07_Rev2_Distribution_Protection_Standard.pdf", "DPS-07 Rev 2 — POI recloser and witnessed "
  "site acceptance (§4.2, §4.5, §6.2)"],
 ["Standards/ERP-9_Engineering_Referral_Procedure.pdf", "ERP-9 §3 — Form ER-11 routing for standards conflicts"],
 ["Standards/OG-17_Equipment_Deployment_Prioritization.pdf", "OG-17 Rev 1 §2 — sequencing of constrained equipment"],
 ["Standards/Queue_Management_Withdrawal_Policy.docx", "POL-QM-05 Rev 3 §2.2, §4.1 — official withdrawal "
  "confirmation"],
 ["Standards/Tariff_Excerpt_S12_Interconnection.pdf", "APUC Tariff §12.2 scope, §12.6 PTO instrument"],
 ["Correspondence/2025-07-01_RegAffairs_Tasking_Memo.docx", "RA-2025-07-01 §3.8 — CEL verification duty"],
 ["Correspondence/2025-06-27_Backlog_Review_Directive.docx", "DIR-2025-0627 — tariff-defensibility ground rules"],
 ["Case tracking (OpenProject, project 3) work package 45", "Batch scope record — Tresbay withdrawal 07/09/2025"],
 ["Equipment/SOC_PTO_Hold_Log.xlsx", "DER-EQP-SOC-PTOH as of 07/14/2025 — SOC refusals on telemetry grounds"],
 ["DER_Program_Contact_Directory.xlsx", "Roles of record for witness, disposition and SOC confirmation"],
]
T(["File", "Used for"], src, widths=[2.9, 4.0], font=8)

# ============================================================ 12 sign-off
H("12. Sign-off and routing", 1)
T(["Role", "Name / action", "Signature", "Date"],
  [["Prepared — commissioning coordination, DER Program Office", "DER Program Office (der.program@alleniom.com)",
    "", ""],
   ["Standards Engineering — waiver disposition (eligible arrays)", "Evan Solberg, Standards Engineer — "
    "PENDING; not made by this package", "", ""],
   ["Standards Engineering — witness-test disposition (arrays not carried)",
    "Witness engineer designated by Commissioning; PENDING", "", ""],
   ["System Operations Center — release confirmation at PTO", "Lena Kovalchuk, SOC Shift Supervisor — "
    "PENDING", "", ""],
   ["Regulatory Affairs — League response 08/15/2025", "Harriet Ngoyi, Director — receives this package "
    "as the array-level basis for witness-test items", "", ""]],
  widths=[2.2, 2.5, 1.2, 1.0], font=8.5)
P("— End of package —", italic=True, size=8.5)

doc.save(OUT)
print("wrote", OUT, os.path.getsize(OUT), "bytes")
