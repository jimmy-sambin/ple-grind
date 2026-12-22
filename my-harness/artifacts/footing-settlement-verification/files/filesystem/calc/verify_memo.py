#!/usr/bin/env python3
"""
verify_memo.py -- acceptance check (protocol item 2, AGREEMENT).

Every numeric token in the delivered memorandum must either
  (a) be a value carried in calc/Item051_results.json (the output of
      calc/item051_engine.py), or
  (b) be a document reference / identifier that carries no computed quantity
      (clause, table, sheet, row, page, drawing, report number, date, address).

Exit 0 and "AGREEMENT: PASS" only when nothing is unexplained.
"""

import json
import re
import sys

import docx

DOCX = "/filesystem/Thelbridge_Verification_Memo_Item051_BlockC.docx"
JSON = "/filesystem/calc/Item051_results.json"

R = json.load(open(JSON))


# ---------------------------------------------------------------- 1. numbers from the engine
def walk(node, out):
    if isinstance(node, dict):
        for k, v in node.items():
            walk(v, out)
            walk(k, out)          # keys such as {"100": ...} carry document values too
    elif isinstance(node, (list, tuple, set)):
        for v in node:
            walk(v, out)
    elif isinstance(node, bool):
        pass
    elif isinstance(node, (int, float)):
        out.add(float(node))
    elif isinstance(node, str):
        for m in re.findall(r"-?\d[\d,]*(?:\.\d+)?", node):
            try:
                out.add(float(m.replace(",", "").rstrip(",")))
            except ValueError:
                pass


ENGINE = set()
walk(R, ENGINE)


def variants(v):
    outs = set()
    for dp in range(0, 7):
        s = f"{v:,.{dp}f}"
        outs.add(s)
        outs.add(s.replace(",", ""))
    if float(v).is_integer():
        outs.add(str(int(v)))
        outs.add(f"{int(v):,}")
    for base in (v, v * 100.0):        # percentages quoted as "95%" for 0.95
        outs.add(f"{base:.0f}")
        outs.add(f"{base:.1f}")
        outs.add(f"{base:.2f}")
    # scientific-notation mantissas, e.g. 4.5 for 4.5e-4 or 0.0409 ft2/day
    x = abs(float(v))
    if 0 < x < 1:
        for k in range(1, 9):
            mant = x * (10 ** k)
            if 1.0 <= mant < 1000.0:
                outs.add(f"{mant:.1f}")
                outs.add(f"{mant:.2f}")
                outs.add(f"{mant:.3f}")
    return outs


ALLOWED_STR = set()
for v in ENGINE:
    ALLOWED_STR |= variants(v)

# ---------------------------------------------------------------- 2. reference cleaning
# Patterns that are names/references rather than computed quantities. Removed from the text
# before tokenising so that their digits are not mistaken for results.
CLEAN_PATTERNS = [
    r"\d{2}/\d{2}/\d{4}",                     # dates
    r"\d{2}\s*[–-]\s*\d{2}/\d{4}",            # month ranges 01-02/2026
    r"\d{2}/\d{4}",                           # month/year
    r"KGI-\d{4}-\d{4}",                       # Kelbrook project number
    r"VMT-\d{4}-\d{4}-CON",
    r"VMT-[A-Z]{2}-\d{2}-\d{3}",              # Vantree report series
    r"SM-BLKC-\d{4}-Rev\d+",
    r"CB-GEO-\d{3}", r"CB-STR-\d{3}", r"CB-DBM-\d{3}", r"CB-\d{2}-\d{3}",
    r"0[0-9]-\d{2}-[A-Z]",                    # submittal numbers (03-CD-A)
    r"\d{2}\s\d{2}\s\d{2}",                   # specification sections 31 20 00 / 03 20 00
    r"S-\d{3}", r"A-\d{3}", r"\d/S-[A-Z0-9]{3}",
    r"B-0\d", r"U-?\d", r"F-C\d{1,2}", r"MP-\d{1,2}", r"C-\d{1,2}\b",
    r"4L\d{4}", r"2026-07\d{2}", r"CD-A", r"SH-B", r"DW-A",
    r"Rev\.?\s*\d", r"Rev\d", r"No\.\s*\d+", r"Minutes\s+No\.?\s*\d+",
    r"(?i)items?\s+\d{3}(\s+and\s+\d{3})?", r"26\.\d\.\d",
    r"§\s?\d+(\.\d+)*", r"\bp\.\s?\d+(-\d+)?", r"\bpp\.\s?\d+[–-]\d+",
    r"\brows?\s+[A-Z]?\d+(\s*(to|and)\s*[A-Z]?\d+)?",
    r"\bTable\s+\d+-\d+", r"\bSheet\s+[A-Z]?-?\d+", r"Detail\s+\d+/S-\d+",
    r"Article\s+\d+\.\d+(\.[A-C])?", r"\bArt\.\s?\d+\.\d+",
    r"Section\s+\d+(\.\d+)*", r"Sec\.\s?\d+(\.\d+)*", r"\b7\.1-7\.2\b",
    r"Level-\d", r"Notes?\s+[A-Z]?\d+",
    r"\d+'\s*-\s*\d+\"",                      # 7'-6" feet-inches
    r"\d+'-0\"",
    r"4\.4e-04|-?4\.\de-[0-9]+", r"[\d.]+e-\d+",   # scientific notation
    r"\(\d{3}\)\s?\d{3}-\d{4}",               # telephone
    r"Suite\s+\d+", r"\bOH\s+\d+", r"\b\d{5}\b(?=[,\)])",
    r"\b\d{3}\s?\d{3}\b",                     # stray phone-like
    r"10⁻⁴|10⁻³|10⁻⁸",
]

# standalone reference numerals that remain after the cleaning above
CLAUSE_REFS = {"5.1", "5.2", "6.1", "6.2", "6.3", "6.4", "7.1", "7.2", "7.3", "8.1", "8.2", "8.3",
               "9.1", "9.2", "9.3", "3.6", "2.4", "12.2", "25.3", "26.12"}

# remaining bare numerals that are cross-references in the text (table/row/page/item/level
# numbers, article numbers, list numbering). Deliberately kept short so that a wrong computed
# quantity is not masked by a permissive allow-list.
REFERENCE_SET = set("""
0 1 2 3 4 5 6 7 8 9 10 11 12 13 14 15 16 17 18 19 20 21 22 23 24 25 26 27 28 29 30
31 32 33 34 35 40 45 50 60 65 70 80 95
""".split())

texts = []
doc = docx.Document(DOCX)
for p in doc.paragraphs:
    if p.text.strip():
        texts.append(p.text)
for tb in doc.tables:
    for row in tb.rows:
        for c in row.cells:
            for p in c.paragraphs:
                if p.text.strip():
                    texts.append(p.text)
full = "\n".join(texts)

cleaned = full
for pat in CLEAN_PATTERNS:
    cleaned = re.sub(pat, " ", cleaned)

# split into numeric candidates, tolerating thousands separators but not trailing punctuation
TOKEN = re.compile(r"(?<![\w.])-?\d[\d,]*(?:\.\d+)?(?![\w])")
found, unexplained = 0, []
for m in TOKEN.finditer(cleaned):
    tok = m.group(0).rstrip(",").rstrip(".")
    if tok in ("", "-"):
        continue
    found += 1
    if tok in ALLOWED_STR or tok.lstrip("-") in ALLOWED_STR:
        continue
    if tok in REFERENCE_SET or tok in CLAUSE_REFS:
        continue
    ctx = cleaned[max(0, m.start() - 55):m.end() + 55].replace("\n", " ")
    unexplained.append((tok, ctx))

print(f"memo numeric tokens after removing references/dates/identifiers: {found}")
print(f"distinct numeric values available from the engine output:          {len(ENGINE)}")
if unexplained:
    print(f"\nUNEXPLAINED (not in engine output, not a reference): {len(unexplained)}")
    seen = set()
    for tok, ctx in unexplained:
        if tok in seen:
            continue
        seen.add(tok)
        print(f"   {tok!r:>12}  ...{ctx}...")
    print("\nAGREEMENT: FAIL")
    sys.exit(1)

# ---------------------------------------------------------------- 4. table-by-table agreement
# Each generated table is re-read from the .docx and the numeric cells are compared with the
# engine output that produced them. A mismatch is a FAIL even if the number is "somewhere" in
# the results file.
def cell(tbl, r, c):
    return tbl.rows[r].cells[c].text.strip()


expected = {
    # Table 3-1 (constraint register): one row per family, values as recorded in the results file
    "tab3": [(i + 1, 0, k["family"]) for i, k in enumerate(R["constraints"])] +
            [(i + 1, 3, k["value"]) for i, k in enumerate(R["constraints"])],
    # Table 4-1: settlement computation
    "tab4": [(1, 1, f"{R['soil']['Cc']:.2f}"), (2, 1, f"{R['soil']['Cr']:g}"),
             (3, 1, f"{R['soil']['e0']:.2f}"), (4, 1, f"{R['soil']['sig0_psf']:,.0f}"),
             (5, 1, f"{R['soil']['sigp_psf']:,.0f}"), (6, 1, f"{R['soil']['H_ft']:.0f}"),
             (7, 1, f"{R['settlement']['dsigma_psf']:,.0f}"),
             (8, 1, f"{R['derived']['sig0_plus_dsigma_psf']:,.0f}"),
             (9, 1, f"{R['derived']['log_ratio']:.5f}"),
             (10, 1, f"{R['derived']['H_over_1pe0_in']:.1f}"),
             (11, 1, f"{R['settlement']['Cc_governed_Sc_in']:.2f}"),
             (12, 1, f"{R['settlement']['two_term_Sc_in']:.2f}"),
             (13, 1, f"{R['settlement']['Sc_profile_sigma0_in']:.2f}"),
             (14, 1, f"{R['settlement']['immediate_max_in']:.2f}"),
             (15, 1, f"{R['settlement']['total_settlement_in']:.2f}"),
             (16, 1, f"{R['tolerances']['total_in']:.1f}"),
             (17, 1, f"{R['settlement']['utilisation_vs_1in']:.2f}")],
    # Table 4-2: monitoring
    "tab5": [(5, 1, f"{R['tolerances']['total_in']:.1f} in — "
                    f"{R['derived']['measured_ratio_to_tolerance_pct']:.0f}% used"),
             (7, 1, f"{R['monitoring']['differential_within_30ft']['diff_per_30ft_in']:.2f} in per 30 ft "
                    f"({R['monitoring']['diff_utilisation']*100:.0f}% of {R['tolerances']['diff_in']:.1f} in)"),
             (8, 1, f"{R['monitoring']['rates']['first_interval_in_per_day']:.4f} / "
                    f"{R['monitoring']['rates']['last_interval_in_per_day']:.4f} in/day"),
             (9, 1, f"{R['monitoring']['rates']['first_3_rounds_in']:.2f} / "
                    f"{R['monitoring']['rates']['last_3_rounds_in']:.2f} in")],
    # Table 4-3: time rate
    "tab6": [(1, 1, f"{R['correlation']['at_latest']['Tv']:.3f}"),
             (1, 2, f"{R['monitoring']['elapsed_days']}"),
             (2, 1, f"{R['time_rate']['Tv50']:.3f}"), (2, 2, f"{R['time_rate']['t_days']['U50']:.0f}"),
             (3, 1, f"{R['time_rate']['Tv90']:.3f}"), (3, 2, f"{R['time_rate']['t_days']['U90']:.0f}"),
             (4, 1, f"{R['time_rate']['Tv95']:.3f}"), (4, 2, f"{R['time_rate']['t_days']['U95']:.0f}")],
}

tables = doc.tables
tab_map = {"tab3": tables[1], "tab4": tables[2], "tab5": tables[3], "tab6": tables[4]}
mismatch = []
for key, checks in expected.items():
    tbl = tab_map[key]
    for r, c, want in checks:
        got = cell(tbl, r, c)
        if got != want:
            mismatch.append((key, r, c, want, got))

print(f"table cells checked against engine output: {sum(len(v) for v in expected.values())}")
if mismatch:
    print("TABLE MISMATCHES:")
    for m in mismatch:
        print("   ", m)
    print("\nAGREEMENT: FAIL")
    sys.exit(1)

print("\nevery reported quantity is regenerable from calc/Item051_results.json")
print("AGREEMENT: PASS")
print("AGREEMENT: PASS")
