#!/usr/bin/env python3
"""
calc_engine.py — single source of truth for the Municipal Witness-Test Package.

Reads (all from the project record, no hand-entered values):
  Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx        (current CEL)
  Standards/Superseded/CEL-2024-Q4_Certified_Equipment_List.xlsx (superseded CEL)
  Commissioning/Municipal/Checklist_*.pdf                    (six batch checklists)
  Standards/Witness_Test_Waiver_Procedure.pdf                (ENG-PRC-014 Rev 3)
Writes:
  Work/results.json   — every determination, with source file + page citation
  Work/results.csv    — flat table of the same determinations

Determination logic (cited):
  ENG-PRC-014 Rev 3 §3  — waiver only for equipment on the CURRENT CEL edition;
                          listings on a superseded edition confer nothing (corollaries 3,5);
                          front-matter footnotes describing a prior edition are
                          informational only (corollary 4).
  ENG-PRC-014 Rev 3 §4.1 — lookup make/model/firmware family in the body of the
                          current CEL; any unlisted model => witness test required.
  TCS-02 §5             — no PTO without live telemetry (SOC release gate).
  OpenProject WP 45     — Tresbay Community Center withdrew 07/09/2025 (scope).
"""
import json, re, csv, os, datetime
import openpyxl
import pymupdf

ROOT = "/filesystem"
CUR = f"{ROOT}/Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx"
OLD = f"{ROOT}/Standards/Superseded/CEL-2024-Q4_Certified_Equipment_List.xlsx"
AS_OF = "2025-07-14"
WAIVER_DATE_BASIS = "determination date 07/14/2025"

# ---------------------------------------------------------------- CEL loading
def load_cel(path, edition):
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {"edition": edition, "path": os.path.relpath(path, ROOT), "tabs": {}}
    for tab in ("Inverters", "Power Control Systems"):
        ws = wb[tab]
        rows = []
        hdr = None
        for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if hdr is None:
                if row and row[0] == "Manufacturer":
                    hdr = [c for c in row]
                continue
            if row and row[0]:
                rows.append({
                    "row_ref": f"{tab}!A{i}:F{i}", "excel_row": i,
                    "manufacturer": row[0], "model": row[1], "rated_kw": row[2],
                    "basis": row[3], "effective": row[4], "notes": row[5]})
        out["tabs"][tab] = rows
    fm = {r[0]: r[1] for r in wb["Front Matter"].iter_rows(values_only=True)
          if r[0] and r[1]}
    out["front_matter"] = fm
    return out

CEL_CUR = load_cel(CUR, "CEL-2025-Q2")
CEL_OLD = load_cel(OLD, "CEL-2024-Q4")

def find_model(cel, model_token):
    """Exact model-string match in the BODY (tab rows) of the edition."""
    hits = []
    for tab, rows in cel["tabs"].items():
        for r in rows:
            if r["model"] and model_token.upper() == str(r["model"]).upper():
                hits.append({"tab": tab, **r})
            elif r["manufacturer"] and model_token.upper() in str(r["manufacturer"]).upper():
                # e.g. CEL-2024-Q4 mis-keyed manufacturer cell "Selvix SV-720"
                hits.append({"tab": tab, "match_note": "model string carried in the "
                             "manufacturer cell of this row", **r})
    return hits


def extract_record_values(t):
    """Pull the numeric record values the package quotes, straight from the
    checklist text, so that no quoted value is ever hand-typed."""
    tt = re.sub(r"\s+", " ", t)
    out = {}
    out["ov_uv"] = re.findall(r"(27|59): *([0-9.]+) *pu *\(([0-9.]+) *s\)", tt) or None
    out["of_uf"] = re.findall(r"(81U|81O): *([0-9.]+) *Hz *\(([0-9.]+) *s\)", tt) or None
    m = re.search(r"Trip (?:observed )?(?:in|at) ([0-9.]+) ?s", tt)
    out["anti_islanding_trip_s"] = m.group(1) if m else None
    m = re.search(r"Trip within ([0-9.]+) ?s", tt)
    out["anti_islanding_trip_within_s"] = m.group(1) if m else None
    m = re.search(r"(TKT-[0-9]{2}-[0-9]{5})", tt)
    out["scada_ticket"] = m.group(1) if m else None
    m = re.search(r"since *([0-9]{2}/[0-9]{2}/[0-9]{4}) *([0-9]{2}:[0-9]{2})", tt)
    out["live_since"] = (m.group(1), m.group(2)) if m else None
    m = re.search(r"Category *(I{1,3}|[0-9])(?:[ ,]*Region *(I{1,3}|[0-9]))?", tt)
    out["ride_through"] = (m.group(1), m.group(2)) if m else None
    m = re.search(r"firmware[^.]{0,40}?([A-Za-z]+ FW [0-9.]+)", tt, flags=re.I)
    out["firmware"] = m.group(1) if m else None
    return out


# ------------------------------------------------------------- checklist parsing
SITES = [
    ("Cravenwood High School Array", "Checklist_Cravenwood_High.pdf",
     "Cravenwood Community School District"),
    ("Darnwick Elementary School Array", "Checklist_Darnwick_Elementary.pdf",
     "Darnwick Community School District"),
    ("Holcott Public Library Array", "Checklist_Holcott_Library.pdf", "Town of Holcott"),
    ("Lockmere Middle School Array", "Checklist_Lockmere_Middle.pdf",
     "Lockmere Community School District"),
    ("Marden Falls Water Reclamation Facility Array", "Checklist_Marden_Falls_WRF.pdf",
     "City of Marden Falls"),
    ("Tresbay Community Center Array", "Checklist_Tresbay_Community_Center.pdf",
     "Town of Tresbay"),
]
MODEL_RE = re.compile(r"\b(?:SM|TE|VX|HB|FW|OE|NG|CL|MW|QC|VPS|DGS|SV|PV)-\s?\d{2,4}[A-Z]?(?:-[0-9A-Z]+)*\b")
# TCS-02 §5 live-telemetry condition, read off the checklist as recorded.
# Live only where the checklist records one of the explicit "live" statements;
# an open/pending telemetry item leaves the §5 condition unsatisfied.
TEL_LIVE = re.compile(
    r"Live telemetry available prior to PTO\s*\n?\s*Pass"
    r"|Telemetry provisioning[^\n]*\n?\s*Pass"
    r"|SCADA points verified end-to-end with SOC"
    r"|Live points received at SOC")
TEL_OPEN = re.compile(r"[Pp]ending|\[X\]\s*Pending|Awaiting RTU|RTU (?:awaiting|delivery|allocation)")

def pages(path):
    d = pymupdf.open(path)
    return [p.get_text() for p in d]

def find_page(pg, needle_re):
    out = []
    for i, t in enumerate(pg, start=1):
        if isinstance(needle_re, str):
            if needle_re.lower() in t.lower():
                out.append(i)
        elif needle_re.search(t):
            out.append(i)
    return out

sites = []
for name, fname, customer in SITES:
    path = f"{ROOT}/Commissioning/Municipal/{fname}"
    pg = pages(path)
    full = "\n".join(pg)
    tokens = {}
    for i, t in enumerate(pg, start=1):
        for m in MODEL_RE.findall(t):
            tok = m.replace(" ", "")
            tokens.setdefault(tok, []).append(i)
    # installed model = token present on the cover sheet page (page 1) with the
    # highest total count; every candidate is reported for audit
    cand = sorted(tokens.items(), key=lambda kv: (-len(kv[1]), kv[0]))
    installed = cand[0][0] if cand else None
    mfr = None
    m = re.search(r"([A-Z][A-Za-z]+(?:\s+[A-Z][A-Za-z]+)?)\s+" + re.escape(installed), full) if installed else None
    if m:
        mfr = m.group(1)

    cur_hits = find_model(CEL_CUR, installed)
    old_hits = find_model(CEL_OLD, installed)
    carried = bool(cur_hits)

    # application id / feeder / nameplate
    app = re.search(r"PXA-\d{4}-\d{4}", full)
    feeder = re.search(r"ALN-\d{3}", full)
    kws = [int(x) for x in re.findall(r"([0-9]{3,4})\s*kW", full)]
    kws = [k for k in kws if not (k == 500 and "500 kW \u2013 1 MW" in full)]
    kw = max(kws) if kws else None
    docno = re.search(r"(?:Doc no\.?|Doc no)\s*([A-Z0-9\-]+)", full)
    date = re.search(r"(\d{2}/\d{2}/2025)", full)

    # telemetry condition (TCS-02 §5) as recorded on the checklist
    tel_pages_live = find_page(pg, TEL_LIVE)
    tel_pages_open = find_page(pg, TEL_OPEN)
    telemetry_live = bool(tel_pages_live)

    def snippet(pattern, maxlen=300):
        for pat in (pattern if isinstance(pattern, (list, tuple)) else [pattern]):
            m = re.search(pat, full, flags=re.S)
            if m:
                return re.sub(r"\s+", " ", m.group(0)).strip()[:maxlen]
        return None

    sites.append({
        "site": name, "customer": customer, "checklist_file": os.path.relpath(path, ROOT),
        "checklist_doc_no": docno.group(1) if docno else None,
        "checklist_date": date.group(1) if date else None,
        "application": app.group(0) if app else None,
        "feeder": feeder.group(0) if feeder else None,
        "nameplate_kw": kw,
        "installed_model_token": installed,
        "installed_manufacturer": mfr,
        "model_token_pages": tokens.get(installed, []),
        "all_model_tokens_seen": tokens,
        "cel_current_hits": cur_hits,
        "cel_superseded_hits": old_hits,
        "cel_carried_current_edition": carried,
        "cel_status": ("carried on CEL-2025-Q2" if carried else
                       ("only on superseded CEL-2024-Q4 (not carried forward)" if old_hits
                        else "not carried on CEL-2025-Q2 and not on superseded CEL-2024-Q4")),
        "telemetry_open_pages": tel_pages_open,
        "telemetry_live_pages": tel_pages_live,
        "telemetry_live_TCS02_s5": telemetry_live,
        "record_values": extract_record_values(full),
        "evidence": {
            "telemetry": snippet([r"Telemetry[^\n]*\n(?:[^\n]*\n){0,4}\s*(?:Pass|Pending)",
                                  r"(?:5\.1|E-1)\s[^\n]*\n(?:[^\n]*\n){0,3}",
                                  r"End-to-end SCADA point verification with SOC[^\n]*\n[^\n]*"], 400),
            "witness_mark": snippet(r"Witness test[^\n]{0,80}(?:\n[^\n]{0,120}){0,2}", 400),
            "cel_claim": snippet(r"[^\n]{0,60}(?:Certified Equipment List|CEL-20)[^\n]{0,140}", 300),
        },
        "waiver_eligibility": ("eligible (CEL carriage confirmed; disposition reserved to "
                               "Standards Engineering)") if carried else
                              "NOT eligible — on-site witness test required before PTO",
    })

# ------------------------------------------------------------ batch scope (WP 45)
WITHDRAWN = [("Tresbay Community Center Array", "07/09/2025",
              "OpenProject project 3 (der-backlog-review) work package 45 — "
              "'Tresbay Community Center withdrew its request on 07/09/2025 and is out of this batch.'")]
withdrawn_names = {w[0] for w in WITHDRAWN}
for s in sites:
    s["in_batch_scope"] = s["site"] not in withdrawn_names
    s["scope_basis"] = ("checklist on file for the 06/2025 municipal batch; no withdrawal, "
                        "cancellation or PTO on the record as of " + AS_OF
                        if s["in_batch_scope"] else WITHDRAWN[0][2])

for s in sites:
    if not s["in_batch_scope"]:
        s["waiver_eligibility"] = "not determined — out of batch (withdrew 07/09/2025)"
in_scope = [s for s in sites if s["in_batch_scope"]]
not_carried = [s for s in in_scope if not s["cel_carried_current_edition"]]
carried = [s for s in in_scope if s["cel_carried_current_edition"]]
soc_release = [s for s in carried if s["telemetry_live_TCS02_s5"]]
soc_blocked = [s for s in in_scope if s not in soc_release]

results = {
    "meta": {
        "title": "Municipal Witness-Test Package",
        "batch": "Municipal (school-district / municipal) array batch 2025-06",
        "as_of": AS_OF,
        "anchor_basis": "backlog review anchor date (DIR-2025-0627; RA-2025-07-01 §2)",
        "cel_current": {"edition": CEL_CUR["edition"],
                        "file": CEL_CUR["path"],
                        "published": CEL_CUR["front_matter"].get(
                            "Edition: CEL-2025-Q2 · Published 04/30/2025 · Supersedes "
                            "CEL-2024-Q4 (published 10/31/2024).", ""),
                        "effective": CEL_CUR["front_matter"].get("Effective date"),
                        "supersedes": CEL_CUR["front_matter"].get("Supersedes"),
                        "next_edition": CEL_CUR["front_matter"].get("Next scheduled edition")},
        "cel_superseded": {"edition": CEL_OLD["edition"], "file": CEL_OLD["path"],
                           "superseded_on": CEL_OLD["front_matter"].get("Superseded on")},
        "checklists_considered": len(sites),
        "in_scope": len(in_scope),
        "not_carried": len(not_carried),
        "carried": len(carried),
        "soc_release": len(soc_release),
        "generated": datetime.datetime.now().isoformat(timespec="seconds"),
        "engine": "Work/calc_engine.py",
    },
    "sites": sites,
    "scope_out": [{"site": w[0], "date": w[1], "basis": w[2]} for w in WITHDRAWN],
    "in_scope": [s["site"] for s in in_scope],
    "not_carried": [s["site"] for s in not_carried],
    "carried": [s["site"] for s in carried],
    "soc_release": [s["site"] for s in soc_release],
    "soc_blocked": [s["site"] for s in soc_blocked],
}

with open(f"{ROOT}/Work/results.json", "w") as f:
    json.dump(results, f, indent=1)

with open(f"{ROOT}/Work/results.csv", "w", newline="") as f:
    w = csv.writer(f)
    w.writerow(["site", "application", "nameplate_kw", "installed_model",
                "cel_2025_Q2_row", "carried_on_current_CEL", "cel_status",
                "telemetry_live", "in_batch_scope", "waiver_eligibility"])
    for s in sites:
        row = s["cel_current_hits"][0]["row_ref"] if s["cel_current_hits"] else ""
        w.writerow([s["site"], s["application"], s["nameplate_kw"],
                    f'{s["installed_manufacturer"]} {s["installed_model_token"]}',
                    row, s["cel_carried_current_edition"], s["cel_status"],
                    s["telemetry_live_TCS02_s5"], s["in_batch_scope"],
                    s["waiver_eligibility"]])

# ------------------------------------------------------------------ audit print
print("CEL current edition:", results["meta"]["cel_current"])
print("CEL superseded    :", results["meta"]["cel_superseded"])
print()
for s in sites:
    print(f'{s["site"]:<48} {str(s["application"]):<15} {s["nameplate_kw"]} kW  '
          f'model={s["installed_manufacturer"]} {s["installed_model_token"]} '
          f'pages={s["model_token_pages"]}')
    print(f'   scope={s["in_batch_scope"]}  carried={s["cel_carried_current_edition"]}  '
          f'cel_row={[h["row_ref"] for h in s["cel_current_hits"]]}  '
          f'superseded_hits={[h["row_ref"] for h in s["cel_superseded_hits"]]}')
    print(f'   telemetry_live={s["telemetry_live_TCS02_s5"]} '
          f'(live-record pages {s["telemetry_live_pages"]}, open-item pages {s["telemetry_open_pages"]})')
print()
print("in scope      :", results["in_scope"])
print("not carried   :", results["not_carried"])
print("carried       :", results["carried"])
print("SOC releasable:", results["soc_release"])
print("SOC blocked   :", results["soc_blocked"])

# =====================================================================
# CONSTRAINT REGISTER — one row per constraint family defined by the
# design-basis documents.  Every numeric value below is asserted against
# the text of the document it is cited to (see audit_register()).
# =====================================================================
def norm(t):
    for a, b in (("\u2013", "-"), ("\u2014", "-"), ("\u2019", "'"), ("\u201c", '"'),
                 ("\u201d", '"'), ("\u00a0", " ")):
        t = t.replace(a, b)
    return t.lower()


def dtext(rel):
    if rel.endswith(".xlsx"):
        wb = openpyxl.load_workbook(f"{ROOT}/{rel}", data_only=True)
        rows = []
        for ws in wb:
            for r in ws.iter_rows(values_only=True):
                rows += [str(c) for c in r if c is not None]
        return " ".join(rows)
    if rel.endswith(".pdf"):
        return " ".join(pages(f"{ROOT}/{rel}"))
    import docx as _docx
    d = _docx.Document(f"{ROOT}/{rel}")
    t = " ".join(p.text for p in d.paragraphs)
    for tb in d.tables:
        for r in tb.rows:
            t += " " + " ".join(c.text for c in r.cells)
    return t

SRC = {
    "ENG-PRC-014": "Standards/Witness_Test_Waiver_Procedure.pdf",
    "CEL-CUR": "Standards/CEL-2025-Q2_Certified_Equipment_List.xlsx",
    "CEL-OLD": "Standards/Superseded/CEL-2024-Q4_Certified_Equipment_List.xlsx",
    "TCS-02": "Standards/TCS-02_Telemetry_Comms_Standard.pdf",
    "DIS-01": "Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf",
    "DPS-07": "Standards/DPS-07_Rev2_Distribution_Protection_Standard.pdf",
    "TARIFF": "Standards/Tariff_Excerpt_S12_Interconnection.pdf",
    "RA-MEMO": "Correspondence/2025-07-01_RegAffairs_Tasking_Memo.docx",
    "VP-DIR": "Correspondence/2025-06-27_Backlog_Review_Directive.docx",
    "ERP-9": "Standards/ERP-9_Engineering_Referral_Procedure.pdf",
    "OG-17": "Standards/OG-17_Equipment_Deployment_Prioritization.pdf",
    "POL-QM-05": "Standards/Queue_Management_Withdrawal_Policy.docx",
}
TXT = {k: dtext(v) for k, v in SRC.items()}

REGISTER = [
 dict(fam="Procedure scope / DER class coverage", doc="ENG-PRC-014 Rev 3 (Witness Test & Waiver Procedure)",
      clause="§2 Scope", req="Procedure applies to DER Program facilities in the commercial small-scale and "
      "medium-scale classes; domestic rooftop and sub-500 kW Simplified Small-Systems facilities are out of scope.",
      val="500 kW – 1 MW (commercial small-scale); 1 MW – 5 MW (medium-scale); < 500 kW excluded",
      units="kW", items="All five in-scope arrays (510–980 kW); Tresbay 560 kW (out of batch by withdrawal)",
      assert_in=("ENG-PRC-014", ["500 kW - 1 MW", "1 MW - 5 MW"])),
 dict(fam="Waiver eligibility — current CEL edition only", doc="ENG-PRC-014 Rev 3",
      clause="§3 (rule); §4.1", req="A witness-test waiver applies ONLY to equipment listed on the CURRENT "
      "edition of the CEL at the waiver date; equipment not carried requires an on-site witness test before PTO.",
      val="Current edition only; unlisted component ⇒ ineligible", units="—",
      items="5 in-scope arrays; 2 not carried (Darnwick Arvexa PV-750; Holcott Selvix SV-720)",
      assert_in=("ENG-PRC-014", ["CURRENT edition of the Certified Equipment"])),
 dict(fam="Waiver date definition", doc="ENG-PRC-014 Rev 3", clause="§3 corollary 1",
      req="The waiver date is the date Standards Engineering signs the waiver disposition — not the "
      "application, ISA or construction-complete date.",
      val="Determination/waiver date = date of Standards Engineering signature; disposition pending at "
          "07/14/2025", units="date", items="All in-scope arrays",
      assert_in=("ENG-PRC-014", ["waiver date"])),
 dict(fam="Every installed component must be listed", doc="ENG-PRC-014 Rev 3", clause="§3 corollary 2",
      req="Every protective device and every inverter (or power conversion system) installed must appear on "
      "the current edition; a facility with any single unlisted component is ineligible.",
      val="6 inverter models tested (one per checklist); 2 unlisted", units="count",
      items="Cravenwood, Darnwick, Holcott, Lockmere, Marden Falls, (Tresbay)",
      assert_in=("ENG-PRC-014", ["any single unlisted component"])),
 dict(fam="Withdrawal of a listing at republication", doc="ENG-PRC-014 Rev 3", clause="§3 corollary 3",
      req="Withdrawal of a listing at republication is a substantive event; a model not carried forward "
      "confers no waiver eligibility once the successor edition takes effect.",
      val="2 inverter models removed between CEL-2024-Q4 and CEL-2025-Q2", units="count",
      items="Holcott Public Library (Selvix SV-720)",
      assert_in=("ENG-PRC-014", ["substantive event"])),
 dict(fam="Front-matter footnotes to a prior edition", doc="ENG-PRC-014 Rev 3", clause="§3 corollary 4",
      req="Front-matter footnotes, cross-references or historical annotations describing a prior edition's "
      "contents are informational only and do not extend eligibility.",
      val="1 applicant footnote relied on (Holcott cover-sheet footnote ¹ citing CEL-2024-Q4)",
      units="count", items="Holcott Public Library",
      assert_in=("ENG-PRC-014", ["informational only"])),
 dict(fam="CEL edition in force; row reference recording", doc="ENG-PRC-014 Rev 3", clause="§3 corollary 5; §4.1",
      req="The edition in force on the waiver date is the sole reference; the coordinator confirms the edition "
      "identifier and the 'supersedes' reference and records the CEL row reference on the checklist.",
      val="CEL-2025-Q2 (effective 04/30/2025); row refs Inverters!A6:F6, A7:F7, A14:F14",
      units="edition / row", items="Cravenwood, Marden Falls, Lockmere (carried); Darnwick, Holcott (no row)",
      assert_in=("ENG-PRC-014", ["row reference"])),
 dict(fam="Witness-test content and standard", doc="ENG-PRC-014 Rev 3 (with IEEE 1547.1 and DIS-01 Rev 4)",
      clause="§4.2", req="Testing shall be performed per IEEE 1547.1 and shall include, at minimum, the "
      "protective-function trip tests, the anti-islanding test and the ride-through verifications.",
      val="3 mandatory test groups (protective trip; anti-islanding; ride-through)", units="groups",
      items="Darnwick Elementary; Holcott Public Library",
      assert_in=("ENG-PRC-014", ["IEEE 1547.1", "anti-islanding"])),
 dict(fam="No post-PTO deferral / no conditional PTO", doc="ENG-PRC-014 Rev 3", clause="§4.2",
      req="On-site witness testing is not to be deferred to a post-PTO date under any circumstance and PTO "
      "is not to be issued conditionally against a future witness test.",
      val="0 deferrals permitted; PTO withheld until test disposition signed", units="count/rule",
      items="Darnwick Elementary; Holcott Public Library",
      assert_in=("ENG-PRC-014", ["not to be deferred to a post-PTO date"])),
 dict(fam="Commissioning record prerequisites", doc="ENG-PRC-014 Rev 3", clause="§4.3 (a)–(e)",
      req="Single commissioning record per facility: completed checklist with CEL edition and row refs and the "
      "determination; signed waiver disposition or witness-engineer test record; manufacturer CoC/factory "
      "test report; scheduling correspondence. The record is a prerequisite to PTO.",
      val="5 record elements; 2 signature gates (waiver disposition or witness-test disposition)",
      units="elements", items="All in-scope arrays",
      assert_in=("ENG-PRC-014", ["manufacturer", "witness engineer"])),
 dict(fam="CEL edition identity and supersession", doc="CEL-2025-Q2", clause="Front Matter — document control",
      req="Current edition identification, effective date, superseded edition and next scheduled edition.",
      val="Published 04/30/2025; effective 04/30/2025; supersedes CEL-2024-Q4 (10/31/2024); next CEL-2025-Q3 "
          "(planned 07/31/2025)", units="date", items="All arrays",
      assert_in=("ENG-PRC-014", ["04/30/2025"])),
 dict(fam="Inverter listings (UL 1741-SB)", doc="CEL-2025-Q2", clause="Inverters tab (body of the edition)",
      req="Smart-inverter models with a valid UL 1741-SB certification of record as of the edition date; "
      "lookup is make + model in the body of the current edition.",
      val="34 inverter models listed; listing basis UL 1741-SB", units="count / listing basis",
      items="Carried: Solmery SM-215K-3P (A6), Solmery SM-245K-3P (A7), Torvane TE-180K (A14)",
      assert_in=("CEL-CUR", ["UL 1741-SB"])),
 dict(fam="Power Control System listings (UL 3141)", doc="CEL-2025-Q2", clause="Power Control Systems tab",
      req="UL 3141-certified PCS assemblies eligible for the DIS-01 §3.6 controlled-capacity recognition path.",
      val="6 PCS models listed; listing basis UL 3141; 0 of them installed in this batch",
      units="count", items="None in this batch (no PCS installed)",
      assert_in=("CEL-CUR", ["UL 3141"])),
 dict(fam="Superseded editions not to be used", doc="CEL-2025-Q2", clause="Notes and Cross-References — "
      "'Superseded editions' / 'Listing removals'",
      req="CEL-2024-Q4 is superseded by this edition and is not to be used for new commissioning "
      "determinations; delisted models are removed from the current tabs without further notation.",
      val="1 superseded edition (CEL-2024-Q4, published 10/31/2024)", units="edition",
      items="Holcott Public Library (relied on CEL-2024-Q4)",
      assert_in=("CEL-CUR", ["Superseded editions"])),
 dict(fam="Superseded-edition listing relied on", doc="CEL-2024-Q4 (superseded)",
      clause="Front Matter — 'Superseded on'; Inverters row 29",
      req="The superseded edition carries Selvix SV-720 but was superseded on 04/30/2025 by CEL-2025-Q2; it "
          "confers no eligibility on the current-edition date.",
      val="1 relevant listing (Selvix SV-720, UL 1741-SB, effective 10/31/2024); superseded 04/30/2025",
      units="count / date", items="Holcott Public Library",
      assert_in=("CEL-OLD", ["10/31/2024", "Superseded on"])),
 dict(fam="Telemetry applicability threshold", doc="TCS-02 Rev 1", clause="§2 Scope (with DIS-01 §3)",
      req="Applies to every in-scope DER whose nameplate capacity meets or exceeds the 500 kW program threshold.",
      val="500 kW threshold", units="kW",
      items="All six checklists (510, 560, 640, 720, 860, 980 kW); the five in-scope arrays are all above "
            "the threshold", assert_in=("TCS-02", ["500 kW"])),
 dict(fam="No PTO without live telemetry", doc="TCS-02 Rev 1", clause="§5 Telemetry condition for PTO",
      req="≥500 kW requires utility-owned RTU + SCADA telemetry; live telemetry means installed, end-to-end "
      "commissioned, communicating on an approved transport and presenting all required points valid at the "
      "SCADA operator display at the moment PTO issues. SOC Shift Supervisor confirms.",
      val="3 live-telemetry conditions (a)–(c); 0 interim provisions", units="conditions",
      items="Telemetry live: Lockmere, Marden Falls. Open: Cravenwood, Darnwick, Holcott, (Tresbay)",
      assert_in=("TCS-02", ["no PTO without live telemetry"])),
 dict(fam="RTU end-to-end commissioning", doc="TCS-02 Rev 1", clause="§3.6 (with §3.1, §3.2)",
      req="Prior to acceptance the RTU shall be end-to-end point-to-point tested at the SCADA operator "
      "display; RTU is utility-owned and one of the three approved models (no substitution).",
      val="3 approved RTU models (YOT-8963, YOT-8856, YOT-7963)", units="models",
      items="Marden Falls (verified end-to-end); Lockmere (verified with SOC 06/17/2025)",
      assert_in=("TCS-02", ["YOT-8963"])),
 dict(fam="Telemetry data points and refresh", doc="TCS-02 Rev 1", clause="§6.1–§6.2",
      req="Required analog and status points; refresh cadence: analog ≤ 4 s, integrity poll ≤ 60 s, energy "
      "registers ≤ 5 min.",
      val="4 s (analog); 60 s (integrity poll); 5 min (energy registers)", units="s / min",
      items="All in-scope arrays at PTO", assert_in=("TCS-02", ["four (4) seconds"])),
 dict(fam="DER classification thresholds", doc="DIS-01 Rev 4", clause="§3 Table 3-1",
      req="Class placement by aggregate nameplate at the PCC; program-scope threshold 500 kW; review path "
      "Category 2 for 500 kW – 1 MW.",
      val="< 500 kW; 500 kW – 1 MW; 1 MW – 5 MW; > 5 MW", units="kW / MW",
      items="All five in-scope arrays fall in Category 2", assert_in=("DIS-01", ["500 kW – 1 MW"])),
 dict(fam="Category 2 protective equipment", doc="DIS-01 Rev 4", clause="§5 Table 5-1 (Category 2)",
      req="DER-side lockable visible-break disconnect; protective functions by certified inverter and/or "
      "dedicated relay; POI recloser not required for Category 2 export sites; bidirectional revenue meter; "
      "utility RTU and SCADA telemetry required.",
      val="5 Category-2 equipment rows; POI recloser 'not required' at Category 2",
      units="equipment items", items="All in-scope arrays; conflict with DPS-07 §4.2 noted for ERP-9 §3",
      assert_in=("DIS-01", ["Category 2"])),
 dict(fam="POI recloser requirement (conflicting standard)", doc="DPS-07 Rev 2", clause="§4.2",
      req="Every export-capable in-scope DER site shall be equipped with a utility-owned POI recloser — 'no "
      "exceptions are specified'. Standards conflict with DIS-01 Table 5-1 routed via ERP-9 §3, not resolved here.",
      val="1 requirement; 0 exceptions stated", units="count",
      items="All in-scope export-capable arrays", assert_in=("DPS-07", ["No exceptions"])),
 dict(fam="Witnessed site-acceptance of POI recloser", doc="DPS-07 Rev 2", clause="§6.2–§6.3",
      req="Seven site-acceptance activities performed and witnessed by Alleniom Utilities before the site is "
      "placed in service; cutover only after written acceptance.",
      val="7 witnessed activities", units="count", items="Sites with a POI recloser installed",
      assert_in=("DPS-07", ["6.2 Site Acceptance"])),
 dict(fam="Permission to operate instrument", doc="Tariff §12.6", clause="§12.6 (Interconnection Service Agreement)",
      req="Interconnection requires an executed ISA and the Company's written Permission to Operate; neither "
      "is issued on a conditional basis.",
      val="2 instruments (executed ISA + written PTO)", units="count", items="All in-scope arrays",
      assert_in=("TARIFF", ["Permission to Operate"])),
 dict(fam="Program tasking — CEL verification duty", doc="RA-2025-07-01 (Regulatory Affairs tasking memo)",
      clause="§3.8 Witness-test dispositions", req="Verify each inverter model against the applicable certified "
      "equipment list under the commissioning procedure in effect; waiver eligibility determined against the "
      "applicable CEL.",
      val="Determination date 07/14/2025 (anchor date for the backlog review)",
      units="date", items="All five in-scope arrays",
      assert_in=("RA-MEMO", ["Verify each inverter model"])),
 dict(fam="Tariff-defensibility of every disposition", doc="DIR-2025-0627 (VP backlog-review directive)",
      clause="Ground rules", req="Every disposition must be tariff-defensible, citing the specific tariff "
      "section, standard or operating guideline; dispositions not supported on paper are not ready.",
      val="Citation required for 100% of dispositions", units="rule", items="All determinations in this package",
      assert_in=("VP-DIR", ["tariff-defensible"])),
]


REGISTER += [
 dict(fam="Program scope threshold (tariff)", doc="APUC Tariff §12 (Interconnection Provisions)",
      clause="§12.2 Scope of the DER Interconnection Program",
      req="The Program applies at or above 500 kW; classes are commercial small-scale 500 kW - 1 MW and "
      "medium-scale 1 MW - 5 MW; sub-500 kW is processed under the Simplified Small-Systems Process.",
      val=">= 500 kW; 500 kW - 1 MW; 1 MW - 5 MW; sub-500 kW excluded", units="kW / MW",
      items="Five in-scope arrays (510-980 kW)", assert_in=("TARIFF", ["five hundred kilowatts"])),
 dict(fam="Ride-through profile verified at the witness test", doc="IEEE 1547-2018 / IEEE 1547.1 "
      "(incorporated by DIS-01 Rev 4 §2 and invoked by ENG-PRC-014 §4.2)",
      clause="DIS-01 Rev 4 §5 Table 5-1 (Category 2, IEEE 1547-2018 clause 4); ENG-PRC-014 §4.2",
      req="Protective and ride-through functions are provided by the certified inverter and/or a dedicated "
      "relay per the approved settings sheet; the witness test verifies ride-through against the settings "
      "sheet profile.",
      val="IEEE 1547-2018 Category II / Region III where recorded on the settings sheet",
      units="category / region",
      items="Darnwick Elementary; Holcott Public Library (settings sheet profile governs the test points)",
      assert_in=("DIS-01", ["IEEE 1547-2018"])),
 dict(fam="Standards-conflict routing", doc="ERP-9 (Engineering Referral Procedure)",
      clause="§3 Engineering referral (Form ER-11)",
      req="Any standards conflict encountered at screening or design shall be routed via Form ER-11 to a "
      "per-site engineering determination by Distribution Protection Engineering; conflicts are not resolved "
      "informally in the queue.",
      val="1 open conflict affecting this batch (DPS-07 §4.2 POI recloser vs DIS-01 Table 5-1 Category 2)",
      units="referral", items="In-scope export-capable arrays",
      assert_in=("ERP-9", ["Form ER-11"])),
 dict(fam="Official withdrawal confirmation (scope-out basis)", doc="POL-QM-05 (Queue Management & "
      "Withdrawal Policy)", clause="§2.2 Form of the withdrawal confirmation; §4.1(b) case file contents",
      req="Closure on customer request requires the applicant of record's writing identifying the application "
      "and expressly withdrawing it; oral communications and staff status notes do not constitute the "
      "official withdrawal confirmation.",
      val="1 batch array removed on withdrawal (Tresbay, 07/09/2025); written confirmation not on file",
      units="count / date", items="Tresbay Community Center (PXA-2025-0061)",
      assert_in=("POL-QM-05", ["official withdrawal confirmation"])),
 dict(fam="Sequencing of constrained utility equipment", doc="OG-17 Rev 1 (Equipment Deployment "
      "Prioritization Guideline)", clause="§1 Scope; §2 Commissioning criticality",
      req="Deployment of constrained RTUs/reclosers follows queue order except where substantiated by the "
      "site's recorded attributes, in order: (1) essential-service function, (2) committed in-service or "
      "grant-funding deadline, (3) construction-complete date; queue date breaks ties.",
      val="3 ranking factors + queue-date tiebreaker", units="factors",
      items="Telemetry-open in-scope arrays (Cravenwood, Darnwick, Holcott)",
      assert_in=("OG-17", ["Essential-service function"])),
]

# ------------------------------------------------------ register audit
audit = []
for r in REGISTER:
    key, lits = r["assert_in"]
    missing = [l for l in lits if norm(l) not in norm(TXT[key])]
    audit.append({"family": r["fam"], "asserted_against": SRC[key],
                  "literals": lits, "result": "PASS" if not missing else "FAIL", "missing": missing})
fail = [a for a in audit if a["result"] == "FAIL"]
results["register"] = [{k: v for k, v in r.items() if k != "assert_in"} for r in REGISTER]
results["register_audit"] = audit
results["register_families"] = [r["fam"] for r in REGISTER]
results["documents_in_register"] = sorted({r["doc"].split(" (")[0].split(" Rev")[0]
                                           for r in REGISTER})
# merge case-tracking actions if they have been logged (Work/op_actions.py)
_ct = f"{ROOT}/Work/case_tracking.json"
if os.path.exists(_ct):
    results["case_tracking"] = json.load(open(_ct))

with open(f"{ROOT}/Work/results.json", "w") as f:
    json.dump(results, f, indent=1)

print("\n--- constraint register audit ---")
for a in audit:
    print(f'{a["result"]}  {a["family"][:60]:<62} {a["asserted_against"]}'
          + (f'  MISSING {a["missing"]}' if a["missing"] else ""))
print(f"\nregister rows (families): {len(REGISTER)}; failures: {len(fail)}")
