#!/usr/bin/env python3
"""Robust text dump for .docx / .pdf / .eml / .xlsx, 5-item sanity print first."""
import sys, os

def dump_docx(p):
    import docx
    d = docx.Document(p)
    out = []
    for para in d.paragraphs:
        if para.text.strip():
            out.append("P: " + para.text)
    for ti, t in enumerate(d.tables):
        out.append(f"[TABLE {ti}]")
        for r in t.rows:
            out.append("   " + " | ".join(c.text.strip().replace("\n", " / ") for c in r.cells))
    return "\n".join(out)

def dump_pdf(p):
    import pymupdf
    d = pymupdf.open(p)
    out = []
    for i, pg in enumerate(d):
        out.append(f"--- page {i+1} ---")
        out.append(pg.get_text())
    return "\n".join(out)

def dump_eml(p):
    import email
    from email import policy
    m = email.message_from_binary_file(open(p, 'rb'), policy=policy.default)
    out = [f"From: {m['From']}", f"To: {m['To']}", f"Date: {m['Date']}", f"Subject: {m['Subject']}"]
    for part in m.walk():
        if part.get_content_type() == 'text/plain':
            out.append(part.get_content())
        elif part.get_content_type() == 'text/html':
            import re
            t = re.sub(r'<[^>]+>', '\n', part.get_content())
            out.append(t)
        elif part.get_filename():
            out.append(f"[attachment: {part.get_filename()}]")
    return "\n".join(out)

def dump_xlsx(p):
    import openpyxl
    wb = openpyxl.load_workbook(p, data_only=True)
    out = []
    for ws in wb.worksheets:
        out.append(f"[SHEET {ws.title}] dims={ws.dimensions}")
        for row in ws.iter_rows(values_only=True):
            if any(v is not None and str(v).strip() != '' for v in row):
                out.append(" | ".join('' if v is None else str(v) for v in row))
    return "\n".join(out)

def dump_csv(p):
    import csv
    rows = list(csv.reader(open(p, newline='', encoding='utf-8', errors='replace')))
    out = [f"[CSV {len(rows)} lines, {len(rows[0]) if rows else 0} cols]"]
    for r in rows:
        out.append(" | ".join(r))
    return "\n".join(out)

def dump_txt(p):
    return open(p, encoding='utf-8', errors='replace').read()

HANDLERS = {'.docx': dump_docx, '.pdf': dump_pdf, '.eml': dump_eml,
            '.xlsx': dump_xlsx, '.xlsm': dump_xlsx, '.csv': dump_csv,
            '.txt': dump_txt}

if __name__ == '__main__':
    for p in sys.argv[1:]:
        ext = os.path.splitext(p)[1].lower()
        fn = HANDLERS.get(ext)
        if fn is None:
            print(f"!! no handler for {ext}: {p}")
            continue
        print("=" * 78)
        print("#####", p)
        print("=" * 78)
        try:
            print(fn(p))
        except Exception as e:
            print(f"!! ERROR {type(e).__name__}: {e}")
