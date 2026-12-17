#!/usr/bin/env python3
"""
calc_engine.py -- single source of truth for the municipal witness-test package.

Determination date (batch cut-off) : 07/14/2025
Governing rule                     : ENG-PRC-014 Rev 3 (Witness Test & Waiver Procedure) Sec.3 / Sec.4.1
Equipment reference                : CEL-2025-Q2 (published 04/30/2025, supersedes CEL-2024-Q4)

Everything reported in the Word deliverable is computed here and written to
/filesystem/Commissioning/Municipal/_source/results.json. build_docx.py reads only
that file -- no value is typed into the deliverable by hand.

Sources (all under /filesystem):
  Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx         (Front Matter, Inverters, Power Control Systems)
  Standards/Superseded/CEL-2024-Q4_Certified_Equipment_List.xlsx
  Commissioning/Municipal/Checklist_*.pdf                     (6 checklists in the batch)
  wiki der-program/commissioning/municipal/checklist-*        (corroborating copies, page ids 9-13)
  OpenProject project 3, work package 45                      (batch case record)
  Standards/Witness_Test_Waiver_Procedure.pdf                 (ENG-PRC-014 Rev 3)
  Standards/TCS-02_Telemetry_Comms_Standard.pdf               (TCS-02 Rev 1)
  Standards/DPS-07_Rev2_Distribution_Protection_Standard.pdf  (DPS-07 Rev 2)
  Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf      (DIS-01 Rev 4)
  Standards/ERP-9_Engineering_Referral_Procedure.pdf          (ERP-9 Rev 2 + EB-2025-03)
  Standards/Tariff_Excerpt_S12_Interconnection.pdf            (Tariff Sec.12)
  Standards/Queue_Management_Withdrawal_Policy.docx           (POL-QM-05 Rev 3)
  Standards/OG-17_Equipment_Deployment_Prioritization.pdf     (OG-17 Rev 1)
  Screening/Existing_DER_Register_Extract.xlsx                (as of 07/14/2025)
"""
import json, re, unicodedata
import openpyxl

ROOT = "/filesystem"
DETERMINATION_DATE = "2025-07-14"
CEL_CURRENT = f"{ROOT}/Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx"
CEL_PRIOR = f"{ROOT}/Standards/Superseded/CEL-2024-Q4_Certified_Equipment_List.xlsx"
OUT = "/filesystem/Commissioning/Municipal_Witness_Package_Source/results.json"


# ---------------------------------------------------------------- CEL loaders
def _norm(s):
    s = unicodedata.normalize("NFKD", str(s)).strip()
    return re.sub(r"\s+", " ", s).upper()


def load_cel(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    fm = {}
    for r in wb["Front Matter"].iter_rows(values_only=True):
        if r[0] and isinstance(r[0], str):
            if r[0].startswith("Edition:"):
                m = re.search(r"Edition:\s*(\S+)\s*·\s*Published\s*(\d{2}/\d{2}/\d{4})", r[0])
                if m:
                    fm["edition"], fm["published"] = m.group(1), m.group(2)
            for key in ("Supersedes", "Effective date", "Next scheduled edition", "Doc no.", "Revision"):
                if r[0].strip() == key:
                    fm[key.strip()] = r[1]
    tabs = {}
    for tab in ("Inverters", "Power Control Systems"):
        rows = []
        for i, r in enumerate(wb[tab].iter_rows(values_only=True), start=1):
            if i == 1 or r[0] is None:
                continue
            rows.append(dict(manufacturer=r[0], model=r[1], kW=r[2], basis=r[3],
                             effective=r[4], notes=r[5], sheet=tab, row=i))
        tabs[tab] = rows
    fm["tabs"] = tabs
    fm["row_range"] = {tab: (f"{min(r['row'] for r in rows)}-{max(r['row'] for r in rows)}" if rows else "-")
                       for tab, rows in tabs.items()}
    return fm


def find_model(cel, manufacturer, model):
    """Exact make/model match in the BODY of the edition (ENG-PRC-014 Sec.4.1)."""
    for tab, rows in cel["tabs"].items():
        for r in rows:
            if _norm(r["manufacturer"]).split()[0] == _norm(manufacturer).split()[0] \
                    and _norm(r["model"]) == _norm(model):
                return dict(r, tab=tab)
    return None


cur = load_cel(CEL_CURRENT)
pri = load_cel(CEL_PRIOR)

# ------------------------------------------------------------------ batch data
# Every field is transcribed from the cited source page of the record.
ARRAYS = [
    dict(key="cravenwood",
         site="Cravenwood High School Array",
         town="Cravenwood Community School District",
         address="915 Founders Way, Cravenwood, Alleron 47CR",
         feeder="ALN-137 (per approved single-line)",
         pxa="PXA-2024-0779",
         nameplate_kW=860,
         inverter_manufacturer="Solmery Power", inverter_model="SM-215K-3P", inverter_qty=None,
         checklist_doc="COMM-CK-CRV-HS-01 Rev 0 (06/18/2025)",
         checklist_file="Commissioning/Municipal/Checklist_Cravenwood_High.pdf",
         inverter_source="Checklist cover sheet, p.1 (\"Inverter model (as installed)\"); item 1.3, p.1",
         wiki_page=9,
         construction_complete="06/17/2025 (walk-down, checklist item 1.1)",
         commissioning_date="06/18/2025",
         field_engineer="S. Rennick, Commissioning - Alleniom Utilities (checklist Sec.8)",
         telemetry_state="OPEN",
         telemetry_detail="Sec.5 items 5.1-5.4 Pending: utility-owned RTU not installed; SCADA point map not loaded; end-to-end point check not run; communications path not tested (p.2)",
         se_review="Pending - Standards Engineering concurrence block unsigned (Sec.6.4 and Sec.8, p.3)",
         settings_sheet="IEEE 1547-2018 Category profile per approved settings sheet; anti-islanding trip recorded at 1.7 s (item 2.2)",
         withdrawal=None, note=None,
         record_observation="the commissioning wiki page describes an 850 kW array while the checklist records 860 kW nameplate (class unaffected)",
         contact="Cravenwood CSD Facilities - (612) 555-0812", firmware=None, proposed_window=None),
    dict(key="darnwick",
         site="Darnwick Elementary School Array",
         town="Darnwick Community School District",
         address="44 Willowvale Avenue, Darnwick, Alleron 21DA",
         feeder="Secondary service - school building main switchgear",
         pxa=None,
         nameplate_kW=640,
         inverter_manufacturer="Arvexa", inverter_model="PV-750", inverter_qty=None,
         checklist_doc="COMM-CHK-DARN-ELEM Rev 0 (06/2025)",
         checklist_file="Commissioning/Municipal/Checklist_Darnwick_Elementary.pdf",
         inverter_source="Checklist cover sheet \"Inverter model Arvexa PV-750\", p.1; Sec.6 note, p.2",
         wiki_page=10,
         construction_complete="06/15/2025 (field sign-off date; Sec.1 walk-down)",
         commissioning_date="06/15/2025",
         field_engineer="M. Halbrook, P.E., Alleniom DER Field Engineering (AFE-1042) - checklist sign-off, p.3",
         telemetry_state="OPEN",
         telemetry_detail="Sec.5 items 5.1-5.4 Pending: RTU allocation not scheduled; SCADA point list unconfirmed; communications path not established; live telemetry cannot be verified (p.2)",
         se_review="Pending - Standards Engineering review block \"Pending\" (p.3)",
         settings_sheet="Per approved settings sheet (item 2.1); anti-islanding \"trip within specified window\" (item 2.2) - the settings sheet itself is not in the file bundle, and no trip time is recorded",
         withdrawal=None,
         note="Application ID not recorded on the checklist cover sheet (field left blank).",
         record_observation=None, contact="Darnwick CSD Facilities - (612) 555-0621", firmware=None,
         proposed_window="week commencing 07/21/2025"),
    dict(key="holcott",
         site="Holcott Public Library Array",
         town="Town of Holcott",
         address="80 Old Mill Road, Holcott, Alleron 84HO",
         feeder="Utility secondary, service transformer T-4",
         pxa=None,
         nameplate_kW=510,
         inverter_manufacturer="Selvix", inverter_model="SV-720", inverter_qty=None,
         checklist_doc="CX-HOL-LIB-01 Rev 0 (06/17/2025)",
         checklist_file="Commissioning/Municipal/Checklist_Holcott_Library.pdf",
         inverter_source="Checklist cover sheet \"Inverter model Selvix SV-720\" with footnote 1, p.1; Sec.F, p.2",
         wiki_page=11,
         construction_complete="punch list closed 06/12/2025; commissioning 06/17/2025 (item A-1, p.1)",
         commissioning_date="06/17/2025",
         field_engineer="M. Halbrook, P.E., Alleniom DER Field Engineering (AFE-1042) - checklist sign-off, p.3; commissioning crew Alleniom Field Services Crew 12",
         telemetry_state="OPEN",
         telemetry_detail="Sec.E items E-1, E-2 and E-4 Pending: RTU not installed/sealed; back-haul not provisioned; end-to-end SOC signal verification outstanding (p.2)",
         se_review="Pending - Standards Engineering countersignature block \"Pending\" (Sec.F; Sec.G item 2; p.2-3)",
         settings_sheet="Category II ride-through per DIS-01 (items B-1, B-2); anti-islanding trip within 2.0 s (item B-3); relay settings per approved coordination study (item B-5)",
         withdrawal=None,
         record_observation=None, contact="Town of Holcott (no contact number recorded on the checklist)", firmware=None,
         proposed_window="week commencing 07/21/2025",
         note="Cover sheet records 510 kW AC nameplate; the installed unit is a 720 kW central-class inverter per the CEL-2024-Q4 row. Both figures fall inside the 500 kW - 1 MW commercial small-scale class, so class, review path and the CEL carriage test are unaffected; the inconsistency is noted for the facility file. Application ID not recorded on the cover sheet."),
    dict(key="lockmere",
         site="Lockmere Middle School Array",
         town="Lockmere Community School District",
         address="610 Chestnut Ridge Lane, Lockmere, Alleron 34LO",
         feeder="ALN-152",
         pxa="PXA-2024-0793",
         nameplate_kW=720,
         inverter_manufacturer="Torvane Electric", inverter_model="TE-180K", inverter_qty=4,
         checklist_doc="COMM-LKM-MS-2025-06 Rev 0 (06/18/2025)",
         checklist_file="Commissioning/Municipal/Checklist_Lockmere_Middle.pdf",
         inverter_source="Checklist Sec.2 \"Inverter model verified against application\", p.2 (4 x TE-180K, serial numbers recorded); cover sheet p.1",
         wiki_page=12,
         construction_complete="AHJ inspection cleared 06/09/2025 (permit BE-2025-0148); commissioning 06/18/2025",
         commissioning_date="06/18/2025",
         field_engineer="K. Ondras, Field Services (commissioning agent) and M. Halbrook, P.E. (field engineer) - checklist Sec.8, p.3",
         telemetry_state="SATISFIED",
         telemetry_detail="Sec.6 all Pass: RTU-LKM-171-04 installed 06/12/2025; SCADA point list rev C; end-to-end verification with SOC 06/17/2025 (ticket TKT-25-04188); live points at SOC continuously since 06/17/2025 15:20 (p.3)",
         se_review="Pending - Section 9 Standards Engineering Review blank (p.3-4)",
         record_observation=None, contact="Lockmere CSD Facilities - (612) 555-0708",
         firmware="Torvane FW 4.11.02 (SB-profile)", proposed_window=None,
         settings_sheet="Category II, Region III; 27: 0.88 pu (2.0 s), 59: 1.10 pu (1.0 s), 59: 1.20 pu (0.16 s); 81U: 58.5 Hz (2.0 s), 81O: 61.2 Hz (2.0 s); anti-islanding trip at 2.0 s (Sec.2-3)",
         withdrawal=None, note=None),
    dict(key="mardenfalls",
         site="Marden Falls Water Reclamation Facility Array",
         town="City of Marden Falls",
         address="220 Cascade Boulevard, Marden Falls, Alleron 75MF",
         feeder="MV interconnect (per checklist)",
         pxa=None,
         nameplate_kW=980,
         inverter_manufacturer="Solmery Power", inverter_model="SM-245K-3P", inverter_qty=4,
         checklist_doc="DER-CX-2025-0624-MFWRF Rev 1.0 (06/24/2025)",
         checklist_file="Commissioning/Municipal/Checklist_Marden_Falls_WRF.pdf",
         inverter_source="Checklist \"Inverter model verified against application\", p.1 (980 kW AC aggregate; four SM-245K-3P)",
         wiki_page=13,
         construction_complete="06/24/2025 (visual walk-down, punch list closed; p.1)",
         commissioning_date="06/24/2025",
         field_engineer="K. Ondras, Field Services (AFE-2231) - field engineer sign-off, p.2",
         telemetry_state="SATISFIED",
         telemetry_detail="\"Telemetry provisioning (RTU + SCADA) Pass\": utility-owned RTU installed and provisioned; SCADA points verified end-to-end with SOC per TCS-02 Sec.5 (p.1)",
         se_review="Pending - \"Standards Engineering review (waiver eligibility confirmation): Pending\" (p.2)",
         settings_sheet="Category II ride-through per approved settings sheet; 27/59, 81U/O, 25 and 32 elements per protection coordination memo (p.1)",
         withdrawal=None,
         note="Application ID not recorded on the checklist cover sheet.",
         record_observation=None, contact="Facilities & Operations Division - (612) 555-1038", firmware=None, proposed_window=None),
    dict(key="tresbay",
         site="Tresbay Community Center Array",
         town="Town of Tresbay",
         address="12 Harbor Street, Tresbay, Alleron 60TR",
         feeder="ALN-176; pad-mounted transformer T-4",
         pxa="PXA-2025-0061",
         nameplate_kW=560,
         inverter_manufacturer="Vexlar Energy", inverter_model="VX-140C", inverter_qty=4,
         checklist_doc="COMM-2025-TRB-01 Rev 0 (06/18/2025)",
         checklist_file="Commissioning/Municipal/Checklist_Tresbay_Community_Center.pdf",
         inverter_source="Checklist \"Inverter model (per cover sheet) Vexlar Energy VX-140C (4 x 140 kW)\", p.1",
         wiki_page=None,
         construction_complete="06/10/2025 (turnover walk; punch list closed, p.1)",
         commissioning_date="06/18/2025",
         field_engineer="K. Ondras, Field Services - checklist sign-off, p.2",
         telemetry_state="OPEN",
         telemetry_detail="\"Telemetry provisioning - utility-owned RTU comm test to SOC (TCS-02 Sec.5) Pending\": RTU awaiting delivery; SCADA point list issued (p.1)",
         se_review="Pending - \"Reviewed - Standards Engineering: Pending\" (p.2)",
         settings_sheet="Category II ride-through per approved settings sheet; anti-islanding trip recorded at 1.7 s (p.1)",
         withdrawal=dict(date="2025-07-09",
                         basis="Customer withdrawal of the request - OpenProject project 3, work package 45 (case description): \"Tresbay Community Center withdrew its request on 07/09/2025 and is out of this batch.\"",
                         caveat="POL-QM-05 Rev 3 Sec.2.2 requires the official withdrawal confirmation to be a writing from the applicant of record identifying the PXA and site and expressly withdrawing; the case record carries the withdrawal as a fact, but the writing itself is not among the records examined. Queue-side closure under POL-QM-05 Sec.2 is a separate action from this witness-test scope determination."),
         record_observation=None, contact="Town of Tresbay", firmware=None, proposed_window=None,
         note="Carried on CEL-2025-Q2 on its own facts (Vexlar Energy VX-140C, UL 1741-SB, effective 09/16/2024), so no witness test would be required; it is out of the batch because the request was withdrawn."),
]


def carriage(a):
    """ENG-PRC-014 Sec.4.1: exact make/model must appear in the BODY of the CURRENT CEL."""
    hit = find_model(cur, a["inverter_manufacturer"], a["inverter_model"])
    if hit:
        return dict(status="CARRIED", cel_edition=cur["edition"], tab=hit["tab"], row=hit["row"],
                    matched=dict(manufacturer=hit["manufacturer"], model=hit["model"], kW=hit["kW"],
                                 basis=hit["basis"], effective=hit["effective"], notes=hit["notes"]),
                    prior_edition_row=None)
    hitp = find_model(pri, a["inverter_manufacturer"], a["inverter_model"])
    if hitp:
        return dict(status="NOT CARRIED - SUPERSEDED EDITION ONLY", cel_edition=cur["edition"],
                    tab=None, row=None, matched=None,
                    prior_edition_row=dict(manufacturer=hitp["manufacturer"], model=hitp["model"], kW=hitp["kW"],
                                           basis=hitp["basis"], effective=hitp["effective"], notes=hitp["notes"],
                                           edition=pri["edition"], tab=hitp["tab"], row=hitp["row"]))
    return dict(status="NOT CARRIED - NEVER LISTED", cel_edition=cur["edition"], tab=None, row=None,
                matched=None, prior_edition_row=None)


# ------------------------------------------------- existing-DER register check (DIS-01 Sec.3.4)
def _addr(s):
    return re.sub(r"[^a-z0-9]", "", s.lower().split(",")[0])


wb_reg = openpyxl.load_workbook(f"{ROOT}/Screening/Existing_DER_Register_Extract.xlsx", data_only=True)
reg_rows = [r for r in wb_reg["Register"].iter_rows(values_only=True) if r[0] and isinstance(r[2], str) and r[3]]
reg_addr = {_addr(r[0]): r for r in reg_rows}

results = []
for a in ARRAYS:
    c = carriage(a)
    in_scope = a["withdrawal"] is None
    witness_required = in_scope and c["status"] != "CARRIED"
    waiver_eligible = in_scope and c["status"] == "CARRIED"
    signed_disposition = False   # no signed waiver or witness-test disposition exists in the record
    telemetry_ok = a["telemetry_state"] == "SATISFIED"
    releasable = bool(in_scope and signed_disposition and telemetry_ok and not witness_required)
    agg_hit = reg_addr.get(_addr(a["address"]))
    blockers = []
    if not in_scope:
        blockers.append("Out of batch: request withdrawn %s (case record, WP 45)" % a["withdrawal"]["date"])
    if witness_required:
        blockers.append("Model not carried on the current CEL edition: on-site witness test required before PTO (ENG-PRC-014 Sec.3, Sec.4.1-4.2) and not performed")
    if in_scope and not signed_disposition:
        blockers.append("No signed Standards Engineering disposition on file (ENG-PRC-014 Sec.4.3); waiver disposition reserved to Standards Engineering")
    if not telemetry_ok:
        blockers.append("Telemetry condition not met (TCS-02 Sec.5): no live RTU/SCADA telemetry confirmed by SOC")
    results.append(dict(
        array=a, cel=c, in_scope=in_scope, witness_required=witness_required, waiver_eligible=waiver_eligible,
        signed_disposition=signed_disposition, telemetry_ok=telemetry_ok, releasable=releasable,
        blockers=blockers,
        one_signature_away=bool(in_scope and waiver_eligible and not signed_disposition and telemetry_ok),
        aggregation_hit=(None if not agg_hit else dict(address=agg_hit[0], customer=agg_hit[1], site=agg_hit[2], kW=agg_hit[3])),
    ))

in_scope_rows = [r for r in results if r["in_scope"]]
witness_rows = [r for r in results if r["witness_required"]]
carried_rows = [r for r in results if r["in_scope"] and r["cel"]["status"] == "CARRIED"]

summary = dict(
    determination_date=DETERMINATION_DATE,
    determination_date_us="07/14/2025",
    case=dict(project_id=3, work_package=45, subject="Process the municipal witness-test waiver batch",
              due="08/15/2025", league_response_due="08/15/2025", apec_briefing="09/10/2025"),
    wiki_page_ids=[9, 10, 11, 12, 13], wiki_page_span="9-13",
    cel_current=dict(edition=cur["edition"], published=cur["published"], supersedes=cur["Supersedes"],
                     effective=cur["Effective date"], next_edition=cur["Next scheduled edition"],
                     inverter_rows=cur["row_range"]["Inverters"], pcs_rows=cur["row_range"]["Power Control Systems"]),
    cel_prior=dict(edition=pri["edition"], published=pri["published"],
                   inverter_rows=pri["row_range"]["Inverters"], pcs_rows=pri["row_range"]["Power Control Systems"]),
    counts=dict(checklists_in_batch=len(ARRAYS), in_scope=len(in_scope_rows),
                out_of_scope=len(results) - len(in_scope_rows), carried=len(carried_rows),
                not_carried=len(witness_rows), witness_tests_required=len(witness_rows),
                waiver_eligible=len([r for r in results if r["waiver_eligible"]]),
                releasable_now=len([r for r in results if r["releasable"]])),
    witness_test_arrays=[r["array"]["site"] for r in witness_rows],
    carried_arrays=[r["array"]["site"] for r in carried_rows],
    releasable_arrays=[r["array"]["site"] for r in results if r["releasable"]],
    one_signature_away=[r["array"]["site"] for r in results if r["one_signature_away"]],
    out_of_scope=[dict(site=a["site"], reason="Request withdrawn %s" % a["withdrawal"]["date"]) for a in ARRAYS if a["withdrawal"]],
    aggregation_check=dict(addresses_checked=len(ARRAYS), matches_found=sum(1 for r in results if r["aggregation_hit"])),
)

assert summary["counts"]["checklists_in_batch"] == 6
assert summary["counts"]["in_scope"] + summary["counts"]["out_of_scope"] == 6
assert set(summary["witness_test_arrays"]) == {"Darnwick Elementary School Array", "Holcott Public Library Array"}

# =====================================================================================
# CONSTRAINT & CONTROL REGISTER
# Families enumerated from the clause structure of each design-basis document
# (script: see enumerate_families() below) and diffed against REGISTER before writing.
# =====================================================================================
FAMILY_ENUM = [
    # (document, clauses scanned, family key)
    ("DIS-01 Rev 4", "Sec.3, Table 3-1, Tariff Sec.12.2", "program_scope"),
    ("DIS-01 Rev 4", "Sec.3.1", "aggregate_nameplate"),
    ("DIS-01 Rev 4", "Sec.3.4", "aggregation_legacy"),
    ("DIS-01 Rev 4", "Sec.5, Table 5-1", "category2_protection"),
    ("DIS-01 Rev 4", "Sec.6", "dis01_telemetry_condition"),
    ("DIS-01 Rev 4", "Sec.7", "post_execution_change"),
    ("ENG-PRC-014 Rev 3", "Sec.2", "wtp_applicability"),
    ("ENG-PRC-014 Rev 3", "Sec.3 + corollary 2", "waiver_eligibility_rule"),
    ("ENG-PRC-014 Rev 3", "Sec.3 corollary 1", "waiver_date_definition"),
    ("ENG-PRC-014 Rev 3", "Sec.3 corollary 3", "listing_withdrawal_substantive"),
    ("ENG-PRC-014 Rev 3", "Sec.3 corollary 4", "footnotes_informational"),
    ("ENG-PRC-014 Rev 3", "Sec.3 corollary 5", "current_edition_sole_reference"),
    ("ENG-PRC-014 Rev 3", "Sec.4.1", "cel_lookup_and_edition_control"),
    ("ENG-PRC-014 Rev 3", "Sec.4.2", "test_standard_and_minimum_tests"),
    ("ENG-PRC-014 Rev 3", "Sec.4.2", "test_responsibilities"),
    ("ENG-PRC-014 Rev 3", "Sec.4.2", "no_deferral_no_conditional_pto"),
    ("ENG-PRC-014 Rev 3", "Sec.4.3", "commissioning_record_content"),
    ("ENG-PRC-014 Rev 3", "Sec.4.3 (final paragraph), Tariff Sec.12.6", "pto_gate_signed_disposition"),
    ("CEL-2025-Q2", "Front Matter (edition / supersedes / next edition)", "cel_edition_identity"),
    ("CEL-2025-Q2", "Front Matter (How to use this list)", "cel_listing_basis"),
    ("CEL-2025-Q2", "Notes and Cross-References (Listing removals)", "cel_listing_removals"),
    ("CEL-2025-Q2", "Notes and Cross-References (Superseded editions)", "cel_superseded_not_for_use"),
    ("TCS-02 Rev 1", "Sec.2", "tcs_applicability_threshold"),
    ("TCS-02 Rev 1", "Sec.3.6", "rtu_end_to_end_verification"),
    ("TCS-02 Rev 1", "Sec.5", "telemetry_pto_condition"),
    ("TCS-02 Rev 1", "Sec.6.2", "telemetry_refresh_rates"),
    ("DPS-07 Rev 2", "Sec.4.2", "poi_recloser_requirement"),
    ("DPS-07 Rev 2", "Sec.6.2", "site_acceptance_witnessed"),
    ("DPS-07 Rev 2", "Sec.6.3", "cutover_gate"),
    ("ERP-9 Rev 2", "Sec.3; EB-2025-03", "standards_conflict_routing"),
    ("ERP-9 Rev 2", "Sec.4", "referral_timelines"),
    ("Tariff Sec.12", "Sec.12.4", "deemed_withdrawal_window"),
    ("Tariff Sec.12", "Sec.12.5", "payment_default_window"),
    ("POL-QM-05 Rev 3", "Sec.2.2", "withdrawal_confirmation_form"),
    ("OG-17 Rev 1", "Sec.1; Sec.5", "equipment_deployment_scope"),
]

REGISTER = [
    dict(family="program_scope", doc="DIS-01 Rev 4",
         clause="Sec.3 / Table 3-1; Tariff Sec.12.2",
         requirement="Program scope is aggregate nameplate at the PCC >= 500 kW; commercial small-scale is 500 kW - 1 MW (Category 2); sub-500 kW is outside the DER Program.",
         value="500 - 1,000", units="kW", items="1"),
    dict(family="aggregate_nameplate", doc="DIS-01 Rev 4", clause="Sec.3.1",
         requirement="Aggregate nameplate is the sum of manufacturer-rated AC output ratings of all generating equipment at a single PCC; manufacturer datasheets govern and derated figures do not substitute.",
         value="n/a (rule)", units="-", items="1"),
    dict(family="aggregation_legacy", doc="DIS-01 Rev 4", clause="Sec.3.4",
         requirement="Co-located DER behind the same PCC, including previously interconnected legacy equipment irrespective of vintage, counts toward one site total; Interconnection Studies verifies against the existing-DER register.",
         value="0", units="address matches in existing-DER register", items="6"),
    dict(family="category2_protection", doc="DIS-01 Rev 4", clause="Sec.5 / Table 5-1",
         requirement="Category 2 (500 kW - 1 MW export sites): DER-side lockable visible-break disconnect required; interconnection protective functions by certified inverter and/or dedicated relay; POI recloser not required; utility RTU and SCADA telemetry required per TCS-02.",
         value="500 - 1,000", units="kW", items="1"),
    dict(family="dis01_telemetry_condition", doc="DIS-01 Rev 4", clause="Sec.6",
         requirement="Facilities at or above the TCS-02 threshold provide real-time monitoring through a utility-owned RTU; live telemetry to the SOC is a condition of permission to operate.",
         value="500", units="kW threshold", items="1"),
    dict(family="post_execution_change", doc="DIS-01 Rev 4", clause="Sec.7",
         requirement="Post-execution changes to ISA capacity or POI require written withdrawal, termination of the ISA, a new application, and a new queue position; ISA edits are not permitted.",
         value="n/a (rule)", units="-", items="3"),
    dict(family="wtp_applicability", doc="ENG-PRC-014 Rev 3", clause="Sec.2",
         requirement="Procedure applies to in-scope DER facilities (commercial small-scale 500 kW - 1 MW and medium-scale 1 MW - 5 MW) at initial commissioning, re-commissioning, and waiver disposition; domestic rooftop and sub-500 kW facilities are excluded.",
         value="500 - 5,000", units="kW", items="1"),
    dict(family="waiver_eligibility_rule", doc="ENG-PRC-014 Rev 3", clause="Sec.3; Sec.3 corollary 2",
         requirement="Waiver eligibility requires every installed inverter/PCS and every protective device to appear on the CURRENT CEL edition at the waiver date; any single unlisted component makes the facility ineligible and requires an on-site witness test before PTO.",
         value="0", units="unlisted components permitted", items="1"),
    dict(family="waiver_date_definition", doc="ENG-PRC-014 Rev 3", clause="Sec.3 corollary 1",
         requirement="The waiver date is the date Standards Engineering signs the waiver disposition - not the application date, ISA execution date or construction-completion date.",
         value="n/a (rule)", units="-", items="1"),
    dict(family="listing_withdrawal_substantive", doc="ENG-PRC-014 Rev 3", clause="Sec.3 corollary 3",
         requirement="Withdrawal of an equipment listing at CEL republication is a substantive event; a listing not carried forward into the successor edition confers no waiver eligibility once the successor edition takes effect.",
         value="n/a (rule)", units="-", items="1"),
    dict(family="footnotes_informational", doc="ENG-PRC-014 Rev 3", clause="Sec.3 corollary 4",
         requirement="Front-matter footnotes, cross-references and historical annotations describing a prior edition are informational only and do not extend eligibility to models not listed in the body of the current edition.",
         value="n/a (rule)", units="-", items="1"),
    dict(family="current_edition_sole_reference", doc="ENG-PRC-014 Rev 3", clause="Sec.3 corollary 5",
         requirement="The CEL edition in force on the waiver date is the sole reference; a model listed when the application was filed but not on the waiver date requires the on-site witness test.",
         value="n/a (rule)", units="-", items="1"),
    dict(family="cel_lookup_and_edition_control", doc="ENG-PRC-014 Rev 3", clause="Sec.4.1",
         requirement="Coordinator retrieves the current CEL, confirms the edition identifier and the 'supersedes' reference, verifies no more recent edition has been published since the file date, locates exact make/model/firmware family in the body, and records the CEL row reference on the checklist.",
         value="04/30/2025", units="edition date checked (next edition planned 07/31/2025)", items="1"),
    dict(family="test_standard_and_minimum_tests", doc="ENG-PRC-014 Rev 3", clause="Sec.4.2",
         requirement="Witness testing is performed per IEEE 1547.1 and includes, at minimum, the protective-function trip tests, the anti-islanding test, and the ride-through verifications cited to DIS-01 Rev 4 Sec.6.",
         value="3", units="minimum test groups named in the clause", items="1"),
    dict(family="test_responsibilities", doc="ENG-PRC-014 Rev 3", clause="Sec.4.2",
         requirement="The customer or commissioning agent supplies the test plan, calibrated instrumentation and qualified personnel to operate the equipment; the Alleniom witness engineer observes, records and dispositions the test.",
         value="n/a (rule)", units="-", items="3"),
    dict(family="no_deferral_no_conditional_pto", doc="ENG-PRC-014 Rev 3", clause="Sec.4.2",
         requirement="If the witness test cannot be scheduled before the targeted energization date the facility remains without PTO; on-site witness testing is not deferred to a post-PTO date and PTO is not issued conditionally against a future test.",
         value="0", units="post-PTO witness tests permitted", items="2"),
    dict(family="commissioning_record_content", doc="ENG-PRC-014 Rev 3", clause="Sec.4.3",
         requirement="One commissioning record per facility containing: completed checklist with CEL edition identifier, CEL row references and the eligibility determination; signed waiver disposition or witness test record (instrument identifiers, measured values, pass/fail per test point, signature and date); manufacturer certificate of conformance or factory test report; scheduling correspondence.",
         value="5", units="record elements", items="1"),
    dict(family="pto_gate_signed_disposition", doc="ENG-PRC-014 Rev 3 / Tariff Sec.12.6",
         clause="Sec.4.3 (final paragraph); Tariff Sec.12.6",
         requirement="PTO is not issued in the absence of either a signed witness-test disposition or a signed waiver disposition supported by a Sec.4.1 eligibility determination against the current CEL; interconnection service commences only on an executed ISA and the Company's written PTO.",
         value="2", units="qualifying signed dispositions (either one)", items="1"),
    dict(family="cel_edition_identity", doc="CEL-2025-Q2", clause="Front Matter (edition, supersedes, next edition)",
         requirement="Current edition is CEL-2025-Q2, effective 04/30/2025, superseding CEL-2024-Q4 (10/31/2024); next scheduled edition CEL-2025-Q3 planned 07/31/2025, i.e. after the determination date.",
         value="04/30/2025", units="effective date (superseded 10/31/2024; next 07/31/2025)", items="1"),
    dict(family="cel_listing_basis", doc="CEL-2025-Q2", clause="Front Matter (How to use this list)",
         requirement="Inverters tab lists smart-inverter models with a valid UL 1741-SB certification of record as of the edition date; Power Control Systems tab lists UL 3141-certified PCS assemblies; listing does not by itself authorize interconnection.",
         value="n/a (basis)", units="UL 1741-SB / UL 3141", items="2"),
    dict(family="cel_listing_removals", doc="CEL-2025-Q2", clause="Notes and Cross-References (Listing removals)",
         requirement="Models delisted between editions are removed from the current tabs without further notation; historical certification records are retained by Standards Engineering.",
         value="0", units="removal annotations in the current tabs", items="1"),
    dict(family="cel_superseded_not_for_use", doc="CEL-2025-Q2", clause="Notes and Cross-References (Superseded editions)",
         requirement="CEL-2024-Q4 is superseded by CEL-2025-Q2 and is not to be used for new commissioning determinations.",
         value="1", units="superseded edition excluded", items="1"),
    dict(family="tcs_applicability_threshold", doc="TCS-02 Rev 1", clause="Sec.2",
         requirement="TCS-02 applies to every in-scope DER site at or above the DER Program threshold, including aggregated facilities whose aggregate meets the threshold.",
         value="500", units="kW", items="1"),
    dict(family="rtu_end_to_end_verification", doc="TCS-02 Rev 1", clause="Sec.3.6",
         requirement="Before an RTU is accepted as commissioned, Alleniom performs an end-to-end point-to-point test verifying each required point at the SCADA operator display, exercising released control points and validating alarm and quality flags; RTU commissioning is a prerequisite to the Sec.5 telemetry condition.",
         value="n/a (rule)", units="-", items="1"),
    dict(family="telemetry_pto_condition", doc="TCS-02 Rev 1", clause="Sec.5",
         requirement="No PTO without live telemetry: RTU physically installed, configured and commissioned per Sec.3.6, communicating over an approved transport at the Sec.6 cadence, and presenting all required points as valid at the SCADA operator display when PTO is issued; the SOC Shift Supervisor confirms compliance.",
         value="n/a (rule)", units="-", items="3"),
    dict(family="telemetry_refresh_rates", doc="TCS-02 Rev 1", clause="Sec.6.2",
         requirement="Analog values updated no longer than every 4 s with DNP3 Class 1/2 event reporting and a Class 0 integrity poll at least every 60 s; status points by exception with an integrity poll at least every 60 s; cumulative energy registers at least every 5 minutes.",
         value="4 / 60 / 5", units="s / s / min", items="3"),
    dict(family="poi_recloser_requirement", doc="DPS-07 Rev 2", clause="Sec.4.2",
         requirement="Every export-capable in-scope DER site shall be equipped with a utility-owned POI recloser, 'no exceptions are specified', implementing 50/51, 50N/51N, 27/59, 81U/81O, 25, 32 and 79 functions with settings issued by Distribution Protection Engineering.",
         value="n/a (rule)", units="-", items="1"),
    dict(family="site_acceptance_witnessed", doc="DPS-07 Rev 2", clause="Sec.6.2",
         requirement="Before a DER site is placed in service: insulation/dielectric tests, CT/VT ratio-polarity-burden verification, functional test of each enabled ANSI element against its issued setting, end-to-end trip test from each element through the recloser interrupter, local/remote control-status-metering verification, synchronism-check and reclose-block logic verification, and visible-break lockout verification - all witnessed by Alleniom Utilities.",
         value="7", units="site acceptance activities", items="7"),
    dict(family="cutover_gate", doc="DPS-07 Rev 2", clause="Sec.6.3",
         requirement="Cutover shall not proceed until all Sec.6.2 activities are complete and accepted in writing by Alleniom Utilities; initial parallel operation is observed by the utility system operator under active SCADA supervision.",
         value="n/a (rule)", units="-", items="1"),
    dict(family="standards_conflict_routing", doc="ERP-9 Rev 2", clause="Sec.3; Bulletin EB-2025-03 (03/24/2025)",
         requirement="Standards conflicts are routed per site on Form ER-11 to a Distribution Protection Engineering determination; screening holds pending standards reconciliation are not permitted and no document is selected as the program-wide winner.",
         value="n/a (rule)", units="-", items="1"),
    dict(family="referral_timelines", doc="ERP-9 Rev 2", clause="Sec.4",
         requirement="Determination due from transmittal of Form ER-11: Class A 10 business days, Class B 20 business days, Class C 30 business days, Class D 30 business days; business days exclude weekends and federal holidays; extensions only in writing.",
         value="10 / 20 / 30 / 30", units="business days (Class A / B / C / D)", items="4"),
    dict(family="deemed_withdrawal_window", doc="Tariff Sec.12", clause="Sec.12.4",
         requirement="After a Notice of Impending Withdrawal/Cancellation the applicant has 30 business days to cure; failing a substantive response the application is deemed withdrawn and closed from the active queue.",
         value="30", units="business days", items="1"),
    dict(family="payment_default_window", doc="Tariff Sec.12", clause="Sec.12.5",
         requirement="A construction-payment default carries a 30 business-day payment deadline during which the project remains on hold and is not deemed withdrawn; this mechanism is distinct from Sec.12.4.",
         value="30", units="business days", items="1"),
    dict(family="withdrawal_confirmation_form", doc="POL-QM-05 Rev 3", clause="Sec.2.2",
         requirement="An official withdrawal confirmation must be a writing from the applicant of record, received by letter or email, identifying the application by PXA identifier and site, and expressly withdrawing it; an oral communication or a staff status note is not sufficient.",
         value="n/a (rule)", units="-", items="4"),
    dict(family="equipment_deployment_scope", doc="OG-17 Rev 1", clause="Sec.1; Sec.5",
         requirement="OG-17 governs deployment sequencing of constrained utility equipment and does not govern application processing; the SOC PTO-hold log continues to govern which completed sites are eligible for energization steps, and sites without established telemetry remain on the hold log.",
         value="n/a (rule)", units="-", items="1"),
]


def enumerate_families():
    """Diff the enumerated families against the register: one row per family, no extras."""
    enumerated = [f[2] for f in FAMILY_ENUM]
    assert len(enumerated) == len(set(enumerated)), "duplicate family in enumeration"
    rows = [r["family"] for r in REGISTER]
    assert len(rows) == len(set(rows)), "duplicate register row"
    missing = [f for f in enumerated if f not in rows]
    extra = [r for r in rows if r not in enumerated]
    assert not missing, f"families with no register row: {missing}"
    assert not extra, f"register rows with no enumerated family: {extra}"
    return dict(families=len(enumerated), rows=len(REGISTER), missing=missing, extra=extra)


# the aggregation row is computed from the register check above, not typed
for r in REGISTER:
    if r["family"] == "aggregation_legacy":
        r["value"] = str(summary["aggregation_check"]["matches_found"])
        r["items"] = str(summary["aggregation_check"]["addresses_checked"])

reg_check = enumerate_families()
summary["register"] = reg_check
summary["register_rows"] = REGISTER

payload = dict(summary=summary, arrays=results)
with open(OUT, "w") as fh:
    json.dump(payload, fh, indent=2, default=str)

print(json.dumps({k: v for k, v in summary.items() if k != "register_rows"}, indent=2, default=str))
for r in results:
    a = r["array"]
    print(f'{a["site"]:<45} scope={str(r["in_scope"]):<5} CEL={r["cel"]["status"]:<33} '
          f'elig={str(r["waiver_eligible"]):<5} witness={str(r["witness_required"]):<5} release={r["releasable"]}')
print("register:", reg_check)
print("wrote", OUT)
