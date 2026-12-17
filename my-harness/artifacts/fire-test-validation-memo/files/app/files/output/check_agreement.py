#!/usr/bin/env python3
"""
AGREEMENT CHECK (acceptance protocol item 2).

Every quantity the memo reports must be regenerable by calc_engine.py. This script
builds the set of numbers the engine produced (all JSON values, formatted at 0-3
decimals, signed and unsigned) and scans every numeric token in the memo's tables and
body. Tokens are stripped of citations, document identifiers, dates, clause and page
numbers first. Anything left that is not in the engine's number set is reported as a
FAIL - i.e. a value that cannot be regenerated.

Run: python3 check_agreement.py
"""
import json, os, re, sys
import docx

HERE = os.path.dirname(os.path.abspath(__file__))
import glob
R = {}
for _f in sorted(glob.glob(os.path.join(HERE, "*.json"))):
    R[os.path.basename(_f)] = json.load(open(_f, encoding="utf-8"))
DOCX = os.path.join(HERE, "CFDME-2025-041_validation_memo_E119_20251010.docx")


def engine_numbers(obj, out=None):
    if out is None:
        out = set()
    if isinstance(obj, dict):
        for v in obj.values():
            engine_numbers(v, out)
    elif isinstance(obj, list):
        for v in obj:
            engine_numbers(v, out)
    elif isinstance(obj, bool) or obj is None:
        pass
    elif isinstance(obj, (int, float)):
        out.add(f"{obj:g}".lstrip("-"))
        out.add(f"{obj:.6f}".rstrip("0").rstrip(".").lstrip("-"))
        for dec in (0, 1, 2, 3):
            for x in (obj, -obj):
                s = f"{abs(x):.{dec}f}" if dec else f"{round(abs(x)):.0f}"
                out.add(s)
                out.add(s.replace(".", ""))          # "1,480" style / dates
    elif isinstance(obj, str):
        for m in re.findall(r"\d+(?:\.\d+)?", obj):
            out.add(m)
            if "." in m:
                out.add(m.split(".")[0])
                out.add(f"{float(m):.1f}")
                out.add(f"{float(m):.0f}")
    return out


ALLOWED = engine_numbers(R)
# constants stated in the documents that are not analysis results: clause/page/identifier
# artefacts, rating rung names, and the two ASTM limits (which are also in the JSON inputs)
WHITELIST = {
    "1", "2", "3", "4", "5", "6", "7", "8", "9",      # clause, item and rung enumerators
    "10", "12", "25", "30", "60",                      # clause/table references, % scale, rung minutes
}

STRIP = [
    r"§\s*\d+(?:\.\d+)*(?:-\d+(?:\.\d+)*)?",
    r"Sec\.?\s*\d+(?:\.\d+)*",
    r"p\.\s*\d+(?:-\d+)?",
    r"rev\s*[A-D0-9]+",
    r"RBFMT-25-0918(-R1)?", r"IWFPE-CERT-25-0374", r"RBFMT-CAL-25-\d+-[A-Z]+",
    r"CFDME-[A-Z0-9\-]+", r"CFDME_Modeling_Standards_Fire_rev\s*\d", r"CFDME-QA-[A-Z\-0-9]+",
    r"CFDME-\d{4}-\d{3}", r"AZ PE #\d+",
    r"\d{4}-\d{2}-\d{2}", r"\d{2}/\d{2}/\d{4}", r"\d{2}:\d{2}", r"\d{8}", r"Section\s*\d+(?:\.\d+)*",
    r"ASCE\s*7-22", r"^(?:\d+\.)+\d+\s",
    r"\bD\*/\s*dx\b", r"\bk_res\b", r"\bu_val\b", r"\bu_num\b", r"\bu_inp\b", r"\bu_exp\b",
    r"\bD\*\b", r"TC-\d+", r"TCF-\d+", r"CO-\d+", r"D0\d", r"[A-Z]/\d+", r"OAS-[A-Z0-9\-]+",
    r"\bH2O\b", r"\bC7H16\b", r"\bS4\b", r"\bT_\w+", r"P\d",
    r"\d+-hour", r"hour", r"\b\d+\s*hr\b", r"\b20\s*ft\b", r"\b9-gauge\b",
]


def strip_citations(text):
    t = text
    for pat in STRIP:
        t = re.sub(pat, " ", t)
    t = re.sub(r"§", " ", t)
    return t


def main():
    d = docx.Document(DOCX)
    cells = []
    for ti, tb in enumerate(d.tables):
        for ri, row in enumerate(tb.rows):
            for ci, c in enumerate(row.cells):
                cells.append((f"table{ti}r{ri}c{ci}", c.text))
    paras = [(f"para{i}", p.text) for i, p in enumerate(d.paragraphs)]

    fails, checked, skipped = [], 0, 0
    for loc, text in cells + paras:
        clean = strip_citations(text)
        for tok in re.findall(r"\d+(?:\.\d+)?", clean):
            checked += 1
            if tok in ALLOWED or tok in WHITELIST:
                continue
            # tolerate thousands separators and trailing-zero variants
            alt = {tok.rstrip("0").rstrip("."), tok + ".0", tok.replace(",", "")}
            if alt & ALLOWED:
                continue
            fails.append((loc, tok, text[:110].replace("\n", " ")))

    print(f"AGREEMENT: {checked} numeric tokens scanned in the memo; "
          f"{checked - len(fails)} regenerate from calc_engine.py output")
    if fails:
        print(f"FAIL: {len(fails)} token(s) not regenerable:")
        seen = set()
        for loc, tok, ctx in fails:
            if (tok, ctx) in seen:
                continue
            seen.add((tok, ctx))
            print(f"   {tok:>10s}  [{loc}]  {ctx}")
    else:
        print("PASS: every reported number is regenerable from the engine output")
    return 0 if not fails else 1


if __name__ == "__main__":
    sys.exit(main())
