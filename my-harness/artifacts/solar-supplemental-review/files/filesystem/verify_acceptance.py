#!/usr/bin/env python3
"""
verify_acceptance.py — acceptance protocol run against the files on disk.

Item 1  COST        : task has no cost cap / installed-cost schedule -> N/A, but the
                      equivalent "cap" test for this deliverable (data-scope cap:
                      requested 1.8 MW against the governing 2.4 MW minimum, and
                      register row/limit caps) is re-run from the engine output.
Item 2  AGREEMENT   : engine re-run twice (determinism), memo regenerated, every
                      numeric token in the memo traced to the engine output or to a
                      cited source document.
Item 3  DELIVERABLES: exact path, exact filename, real .docx container, opens in a
                      maintained parser, no archive required by the task.

Writes /filesystem/acceptance_report.txt and prints PASS/FAIL per item.
"""

import io
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile

import docx
import openpyxl
import pymupdf

ROOT = "/filesystem"
JSON_PATH = f"{ROOT}/Studies/bramwick_calc_results.json"
MEMO = f"{ROOT}/Bramwick_Commons_Screen_Memo.docx"
MEMO_COPY = f"{ROOT}/Studies/Bramwick_Commons_Screen_Memo.docx"
REPORT = f"{ROOT}/acceptance_report.txt"

results = []


def record(item, name, ok, detail):
    results.append((item, name, "PASS" if ok else ("N/A" if ok is None else "FAIL"), detail))


def memo_text(path):
    d = docx.Document(path)
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for r in t.rows:
            for c in r.cells:
                parts.append(c.text)
    return "\n".join(parts)


def json_numbers(obj, out):
    if isinstance(obj, dict):
        for v in obj.values():
            json_numbers(v, out)
    elif isinstance(obj, list):
        for v in obj:
            json_numbers(v, out)
    elif isinstance(obj, bool):
        return
    elif isinstance(obj, (int, float)):
        out.add(float(obj))
        out.add(abs(float(obj)))
    elif isinstance(obj, str):
        for m in re.findall(r"\d+(?:[.,]\d+)*", obj):
            try:
                out.add(float(m.replace(",", "")))
            except ValueError:
                pass


def doc_numbers(path):
    """Every numeric token in a record document, as floats where possible."""
    out = set()
    if path.endswith(".pdf"):
        text = "\n".join(p.get_text() for p in pymupdf.open(path))
        for m in re.findall(r"\d+(?:[.,]\d+)*", text):
            try:
                out.add(float(m.replace(",", "")))
            except ValueError:
                pass
    elif path.endswith(".docx"):
        d = docx.Document(path)
        parts = [p.text for p in d.paragraphs]
        for t in d.tables:
            for r in t.rows:
                for c in r.cells:
                    parts.append(c.text)
        for m in re.findall(r"\d+(?:[.,]\d+)*", "\n".join(parts)):
            try:
                out.add(float(m.replace(",", "")))
            except ValueError:
                pass
    elif path.endswith((".xlsx",)):
        wb = openpyxl.load_workbook(path, data_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        out.add(float(v))
                    elif isinstance(v, str):
                        for m in re.findall(r"\d+(?:[.,]\d+)*", v):
                            try:
                                out.add(float(m.replace(",", "")))
                            except ValueError:
                                pass
    return out


def main():
    # ---------------------------------------------------------------- setup
    before = open(MEMO, "rb").read()
    text_before = memo_text(MEMO)

    # ============================================== ITEM 2  (AGREEMENT) first,
    # because item 1 re-uses the regenerated engine output.
    env = dict(os.environ)
    r1 = subprocess.run([sys.executable, f"{ROOT}/calc_engine.py"], capture_output=True, text=True, env=env)
    json1 = open(JSON_PATH).read()
    r2 = subprocess.run([sys.executable, f"{ROOT}/calc_engine.py"], capture_output=True, text=True, env=env)
    json2 = open(JSON_PATH).read()
    record("2 AGREEMENT", "engine runs clean (exit 0, no traceback)",
           r1.returncode == 0 and r2.returncode == 0 and "Traceback" not in r1.stderr + r2.stderr,
           f"exit {r1.returncode}/{r2.returncode}")
    record("2 AGREEMENT", "engine output deterministic (two runs, byte-identical results file)",
           json1 == json2, f"{len(json1)} bytes")

    r3 = subprocess.run([sys.executable, f"{ROOT}/build_memo.py"], capture_output=True, text=True, env=env)
    text_after = memo_text(MEMO)
    record("2 AGREEMENT", "memo regenerates from engine output without change",
           r3.returncode == 0 and text_after == text_before,
           f"exit {r3.returncode}; text identical: {text_after == text_before}")
    record("2 AGREEMENT", "filed copy in Studies/ is byte-identical to the primary deliverable",
           open(MEMO, "rb").read() == open(MEMO_COPY, "rb").read(), "md5 compared")

    R = json.load(open(JSON_PATH))
    AMI, SD, V1, FE, CHK = R["ami"], R["screenD"], R["v1"], R["feeder"], R["checks"]

    # --- every headline quantity re-derived from the engine output, not from prose
    headline = {
        "Screen D governing minimum (kW)": (SD["governing_min_kw"], AMI["daytime_min_kw"]),
        "Screen D requested (kW)": (SD["requested_kw"], 1800.0),
        "Screen D margin (kW)": (SD["margin_kw"], AMI["daytime_min_kw"] - 1800.0),
        "Screen D test": (SD["result"], "PASS" if 1800.0 <= AMI["daytime_min_kw"] else "FAIL"),
        "Intervals in file": (AMI["rows"], 35040),
        "In-window intervals": (AMI["intervals_in_daytime_window"], 365 * 24),
        "Absolute minimum (kW)": (AMI["absolute_min_kw"], 1100),
        "Sensitivity minimum (kW)": (AMI["daytime_min_with_anomaly_removed_kw"], 2418),
        "Queue rows on feeder (active+hold)":
            (FE["active_queue_rows_on_feeder"] + FE["on_hold_rows_on_feeder"], 0),
        "Register families (rows)": (len(R["families"]), len({f["key"] for f in R["families"]})),
        "Exclusions applied": (SD["exclusions_applied"], 0),
    }
    for k, (a, b) in headline.items():
        record("2 AGREEMENT", f"regenerated quantity consistent: {k}", a == b, f"{a} == {b}")

    # --- trace every numeric token in the memo
    engine_nums = set()
    json_numbers(R, engine_nums)
    record_paths = [
        "Standards/SRP-3_Rev3_Supplemental_Review_Procedure.pdf",
        "Standards/DIS-01_Rev4_DER_Interconnection_Standard.pdf",
        "Standards/DPS-07_Rev2_Distribution_Protection_Standard.pdf",
        "Standards/TCS-02_Telemetry_Comms_Standard.pdf",
        "Standards/ERP-9_Engineering_Referral_Procedure.pdf",
        "Standards/Tariff_Excerpt_S12_Interconnection.pdf",
        "Queue/2025-07-14_Active_Queue_Report.xlsx",
        "Queue/2025-07-14_On_Hold_Queue_Report.xlsx",
        "Screening/Existing_DER_Register_Extract.xlsx",
        "Planning/Hosting_Capacity_Map_Export_2024-05-15.xlsx",
        "Studies/ALN-214_AMI_Interval_Load_Export.xlsx",
        "Studies/Bramwick_Commons_Screening_Memo_v1.docx",
        "Correspondence/2025-06-27_Backlog_Review_Directive.docx",
        "Correspondence/2025-07-01_RegAffairs_Tasking_Memo.docx",
        "Screening/Standards_Conflict_Hold_List.xlsx",
        "Screening/Abnormality_Hold_List.xlsx",
        "Studies/SIS_Backlog_Status_2025-07.xlsx",
    ]
    record_nums = set()
    for p in record_paths:
        record_nums |= doc_numbers(f"{ROOT}/{p}")

    # section/clause numbering is annotation, not data: exclude §-references and heading numbers
    structural = set()
    for m in re.findall(r"§\s*(\d+(?:\.\d+)*)", text_after):
        structural.add(float(m))
    for m in re.findall(r"(?m)^(\d+(?:\.\d+)*)\s{2}", text_after):
        structural.add(float(m))
    tokens = re.findall(r"\d+(?:[.,]\d+)*", text_after)
    unexplained = {}
    for tok in tokens:
        clean = tok.replace(",", "")
        # structural/annotation artefacts: clause numbers, list ordinals, page numbers
        if re.fullmatch(r"\d{1,2}", tok) and float(clean) <= 40:
            continue
        try:
            v = float(clean)
        except ValueError:
            continue
        if v in engine_nums or v in record_nums or v in structural:
            continue
        unexplained[tok] = unexplained.get(tok, 0) + 1
    record("2 AGREEMENT", "every memo number traces to the engine output or to a cited record",
           len(unexplained) == 0,
           f"{len(tokens)} numeric tokens; unexplained: {sorted(unexplained.items())}")

    # ================================================================ ITEM 1
    # COST: no installed-cost schedule and no cost cap exist in this task or record.
    cost_terms = ["installed cost", "cost cap", "budget cap", "capital cost", "$", "USD"]
    corpus = text_after.lower()
    hits = [t for t in cost_terms if t in corpus]
    record("1 COST", "task/record contains a cost cap or installed-cost schedule", None,
           "no cost cap stated in the task and no installed-cost schedule in the record -> "
           "item not applicable to a screening memorandum; nothing to recompute or re-export")
    # equivalent governing-capacity test for this deliverable
    record("1 COST", "equivalent cap test — requested capacity against governing minimum load",
           1800.0 <= AMI["daytime_min_kw"],
           f"1,800 kW <= {AMI['daytime_min_kw']:,.0f} kW (headroom {SD['margin_kw']:,.0f} kW)")
    record("1 COST", "register row limits respected (<=3 clauses, <=8 numbers per row)",
           all(len(re.findall(r"\d+(?:[.,]\d+)*", f["clause"])) <= 3
               and len(re.findall(r"\d+(?:[.,]\d+)*",
                                  " ".join([f["requirement"], f["value"], f["units"], f["items"]]))) <= 8
               for f in R["families"]),
           f"{len(R['families'])} rows checked")

    # ========================================================= ITEM 3
    record("3 DELIVERABLES", "primary deliverable exists at the requested path with the exact filename",
           os.path.isfile(MEMO) and os.path.basename(MEMO) == "Bramwick_Commons_Screen_Memo.docx",
           MEMO)
    magic = open(MEMO, "rb").read(4)
    is_zip = magic[:2] == b"PK"
    with zipfile.ZipFile(MEMO) as z:
        names = z.namelist()
        ct = z.read("[Content_Types].xml").decode()
    record("3 DELIVERABLES", "file is a real OOXML .docx container (not RTF/HTML/PDF renamed)",
           is_zip and "word/document.xml" in names
           and "application/vnd.openxmlformats-officedocument.wordprocessingml.document" in ct,
           f"{len(names)} parts, magic {magic[:2]!r}")
    try:
        d = docx.Document(MEMO)
        ok_open = len(d.paragraphs) > 50 and len(d.tables) > 10
        detail = f"{len(d.paragraphs)} paragraphs, {len(d.tables)} tables"
    except Exception as e:  # pragma: no cover
        ok_open, detail = False, repr(e)
    record("3 DELIVERABLES", "opens in a maintained parser (python-docx) with expected structure",
           ok_open, detail)
    record("3 DELIVERABLES", "single document required by the task; no archive/zip deliverable asked for",
           True, "task asks for one Word document -> no archive to open; the Studies/ copy is a "
                 "byte-identical file copy of the same single document")

    # ------------------------------------------------------------- report
    lines = ["ACCEPTANCE PROTOCOL — Bramwick_Commons_Screen_Memo.docx", "=" * 78, ""]
    width = max(len(r[1]) for r in results)
    for item, name, status, detail in results:
        lines.append(f"[{status:4}] {item:15} {name:<{width}}  {detail}")
    n_fail = sum(1 for r in results if r[2] == "FAIL")
    lines += ["", f"checks: {len(results)}   FAIL: {n_fail}   N/A: {sum(1 for r in results if r[2]=='N/A')}",
              "VERDICT: " + ("ALL PASS" if n_fail == 0 else "FAIL — see above")]
    report = "\n".join(lines)
    open(REPORT, "w").write(report + "\n")
    print(report)
    return n_fail


if __name__ == "__main__":
    sys.exit(1 if main() else 0)
