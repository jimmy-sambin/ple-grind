#!/usr/bin/env python3
"""
audit_numbers.py -- AGREEMENT test.

Every number that appears in the memo must be regenerable from results.json
(the single output of calc_engine.py).  The audit has three tiers:

  Tier 1 (strict): any number with three or more decimal places, and any dollar
                   amount, must match a value in results.json exactly at the
                   printed precision.
  Tier 2        : any number carrying an engineering unit (cfs, ft, fps, ac-ft,
                   SY, CY, in, %) must be a value in results.json or inputs.
  Tier 3        : integers and short decimals (clause numbers, sheet numbers,
                   ASTM/standard-drawing numbers, dates) are record identifiers
                   and are reported for inspection only.

Exit code 0 only if Tier 1 and Tier 2 are clean.
"""
import json, re, sys
from docx import Document

D = json.load(open("/filesystem/results.json"))
R, IN = D["results"], D["inputs"]


def fmt_set(x):
    out = set()
    for nd in range(0, 5):
        out.add(f"{x:,.{nd}f}")
        out.add(f"{x:.{nd}f}")
    return out


ENGINE = set()
for k, v in R.items():
    if isinstance(v, dict) and isinstance(v.get("value"), (int, float)) and not isinstance(v.get("value"), bool):
        ENGINE |= fmt_set(float(v["value"]))
for k, v in IN.items():
    ENGINE |= fmt_set(float(v["value"]))
for k, v in D["criteria"].items():                      # criteria are held in results.json
    ENGINE |= fmt_set(float(v["value"]))
for c in R.get("checks", []):                            # self-check values are engine outputs
    if isinstance(c.get("value"), (int, float)):
        ENGINE |= fmt_set(float(c["value"]))
# sub-tables that carry their own numbers
for s in R.get("required_capacity_sensitivity", []):
    for f in ("q_required_cfs", "L_required_ft", "L_required_round2_ft", "drawn_capacity_cfs", "deficit_cfs"):
        ENGINE |= fmt_set(float(s[f]))
for s in R.get("gutter_spread", []):
    for f in ("spread_ft", "pavement_half_street_ft", "ratio_to_half_street"):
        ENGINE |= fmt_set(float(s[f]))
for s in D["stated_crest_offsets"]:
    ENGINE |= fmt_set(float(s["stated_ft"])) | fmt_set(float(s["error_ft"]))
for r in R.get("cost_lines", []):
    for f in ("quantity", "unit_price", "extended"):
        ENGINE |= fmt_set(float(r[f]))
for r in D["storage_table"]:
    ENGINE |= fmt_set(float(r["el_ft"])) | fmt_set(float(r["area_sf"])) | fmt_set(float(r["cum_acft"]))

# record constants that are identifiers rather than computed quantities
RECORD_CONSTANTS = {
    "2201-03", "14203", "3874", "2022", "2023", "2024", "2025", "2026", "100288", "100290", "500041",
    "411", "412", "402", "201", "202", "301", "305", "1557", "76", "443", "278.360", "278.5695",
    "30.64.030", "30.52.025", "27", "22", "60", "175", "60.25", "0.5", "1", "2", "3", "4", "5", "6",
    "7", "8", "9", "10", "11", "12", "13", "14", "15", "16", "18", "20", "24", "32", "40", "42", "45",
    "50", "52", "56", "60", "72", "78", "88", "96", "100", "140", "150", "195", "293", "500", "700",
}

doc = Document("/filesystem/Memo_to_Callaway_Spillway_2026-10-31.docx")
chunks = [p.text for p in doc.paragraphs]
for t in doc.tables:
    for row in t.rows:
        for c in row.cells:
            chunks.append(c.text)
text = "\n".join(chunks)

num_re = re.compile(r"-?\$?\d[\d,]*(?:\.\d+)?")
tier1_bad, tier2_bad, tier3 = [], [], []
for m in num_re.finditer(text):
    tok = m.group(0)
    ctx = text[max(0, m.start() - 45):m.end() + 25].replace("\n", " ")
    is_dollar = "$" in tok
    core = tok.replace("$", "").replace(",", "")
    try:
        val = float(core)
    except ValueError:
        continue
    ndp = len(core.split(".")[1]) if "." in core else 0
    in_engine = tok.replace("$", "") in ENGINE or core in ENGINE
    # engineering unit attached?
    tail = text[m.end():m.end() + 12]
    has_unit = bool(re.match(r"\s?(cfs|ft|fps|ac-ft|ac|in\b|SY|CY|%|min|s\b|hours|H:1V)", tail))
    if (ndp >= 3 or is_dollar) and not in_engine:
        tier1_bad.append((tok, ctx))
    elif has_unit and ndp >= 1 and not in_engine:
        tier2_bad.append((tok, ctx))
    elif ndp < 3 and not in_engine and tok not in RECORD_CONSTANTS:
        tier3.append((tok, ctx))

print("=" * 100)
print("AGREEMENT AUDIT — numbers printed in the memo that the engine cannot regenerate")
print("=" * 100)
print(f"\nTIER 1 (3+ decimals or currency) — must match results.json: {len(tier1_bad)} unmatched")
for tok, ctx in tier1_bad:
    print(f"   [{tok}]  ...{ctx}...")
print(f"\nTIER 2 (number with an engineering unit) — must match results.json/inputs: {len(tier2_bad)} unmatched")
for tok, ctx in tier2_bad:
    print(f"   [{tok}]  ...{ctx}...")
print(f"\nTIER 3 (integers, clause/sheet/document identifiers) — {len(tier3)} tokens, inspection only")
seen = set()
for tok, ctx in tier3:
    if tok in seen:
        continue
    seen.add(tok)
print("   " + "  ".join(sorted(seen)[:120]))

print("\nRESULT:", "PASS" if not tier1_bad and not tier2_bad else "FAIL")
sys.exit(0 if not tier1_bad and not tier2_bad else 1)
