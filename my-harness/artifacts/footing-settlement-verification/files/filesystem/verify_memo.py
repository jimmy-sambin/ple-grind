#!/usr/bin/env python3
"""verify_memo.py -- self-check of the delivered memorandum against results.json."""
import json, re, docx
from docx.table import Table
from docx.text.paragraph import Paragraph

MEMO = "/filesystem/Thelbridge_Verification_Memo_Item051_BlockC.docx"
R = json.load(open("/filesystem/work/results.json"))
d = docx.Document(MEMO)

paras, tables = [], []
for child in d.element.body.iterchildren():
    tag = child.tag.split("}")[1]
    if tag == "p":
        paras.append(Paragraph(child, d).text)
    elif tag == "tbl":
        tb = Table(child, d)
        tables.append([[c.text for c in r.cells] for r in tb.rows])
text = "\n".join(paras) + "\n" + "\n".join("\n".join(" | ".join(r) for r in t) for t in tables)

fails = []
# 1. template sections retained
for h in ["1.  PURPOSE", "2.  DOCUMENTS REVIEWED", "3.  BASIS OF REVIEW", "4.  FINDINGS",
          "5.  CONCLUSION AND RECOMMENDATION"]:
    if h not in paras:
        fails.append(f"section heading missing: {h}")
# 2. template placeholder sentences gone
for ph in ["State the verification register item", "List each document relied on by title",
           "Cite the governing requirements by number", "Number each finding",
           "State the determination, the disposition"]:
    if ph in text:
        fails.append(f"template placeholder retained: {ph}")
# 3. addressing
for need in ["To:\tAdrian Vance", "From:\tRahul Nimkar", "Cc:\tRachel Marlbeck", "Date:\tJuly 20, 2026"]:
    if not any(need in p for p in paras):
        fails.append(f"addressing missing: {need}")
if "Geotechnical Reviewer" not in text:
    fails.append("signature title missing")
# 4. key numbers from results.json present
checks = {
    "Sc = 5.42 in": R["A_governing"]["Sc_in_gir"], "total 6.32 in": R["A_governing"]["S_total_in"],
    "two-stage 5.12": R["A_governing"]["Sc_in_twostage"], "profile 4.47": R["B_sigma_v0_check"]["Sc_in_at_recomputed_sigma"],
    "sigma'0 1,685": R["B_sigma_v0_check"]["sigma_v0_recomputed"], "q threshold 140": R["A_governing"]["q_allow_consol_only"],
    "dS 1.84": R["D_boussinesq"]["calc_basis"]["dS_adjacent_max_in"],
    "dS 1.43": R["D_boussinesq"]["issued_dwg"]["dS_adjacent_max_in"],
    "mon max 0.61": abs(R["F_monitoring"]["max_settlement_in"]),
    "mon min 0.31": abs(R["F_monitoring"]["min_settlement_in"]),
    "rate ratio 2.1": R["F_monitoring"]["rate_ratio_late_over_early"],
    "t90 1,636": R["E_timerate"]["t90_days"], "t50 379": R["E_timerate"]["t50_days"],
    "days to tol 78": R["F_monitoring"]["days_to_total_tol_at_last_rate"],
}
for lab, v in checks.items():
    cands = {f"{v:,.2f}", f"{v:,.1f}", f"{v:,.0f}", f"{int(v)}", f"{v:,.3f}"}
    cands |= {c.replace(",", "") for c in list(cands)}
    if not any(c in text for c in cands):
        fails.append(f"value not found in memo: {lab} ({v})")
# 5. disposition and party names
for need in ["NOT VERIFIED", "Gregory Nash", "Rowan Bay Constructors", "Kelbrook Geotechnical",
             "Rachel Marlbeck", "Adrian Vance", "Spec 31 20 00", "Article 3.6.B", "GIR Rev.2 §8.1"]:
    if need not in text:
        fails.append(f"required content missing: {need}")
# 6. register table row count
reg_rows = [t for t in tables if t[0][0] == "Ref."]
if not reg_rows or len(reg_rows[0]) != 19:
    fails.append(f"constraint register table wrong size: {len(reg_rows[0]) if reg_rows else 0}")

print("paragraphs:", len(paras), "tables:", len(tables))
print("chars:", len(text))
print("FAILURES:", fails if fails else "none")
print("SELF-CHECK:", "PASS" if not fails else "FAIL")
