#!/usr/bin/env python3
"""
Enumerate every constraint family the design-basis documents define and diff it
against the register (constraint_register.csv).  Families are read from the
numbered-section structure of each governing document; administrative sections
(purpose boilerplate, references, definitions, worked examples, roles, licensing)
are listed separately as carrying no engineering constraint.

Run: python3 enumerate_families.py > families_check.txt
"""
import csv, os, re, sys
from pypdf import PdfReader

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = "/app/files/Projects/CFDME-2025-041_Ocotillo_WUI"

DOCS = {
    "VAL-002": dict(path="/app/files/Firm/QA/CFDME_Validation_Procedure_rev2.pdf",
                    pat=r"^(\d{1,2})\.\s+\S", regkeys=[r"CFDME-QA-VAL-002"]),
    "MSF-4":   dict(path="/app/files/Firm/Standards/CFDME_Modeling_Standards_Fire_rev4.pdf",
                    pat=r"^(\d{1,2})\.\s+\S", regkeys=[r"Modeling_Standards_Fire_rev4"]),
    "QAVS-3":  dict(path="/app/files/Firm/QA/CFDME_QA_Verification_Standard_rev3.pdf",
                    pat=r"^(\d{1,2})\.\s+\S", regkeys=[r"CFDME-QA-VS-MR"]),
    "USOP-2":  dict(path="/app/files/Firm/Standards/CFDME_Units_SOP_rev2.pdf",
                    pat=r"^(\d{1,2})\.\s+\S", regkeys=[r"CFDME_Units_SOP_rev"]),
    "DIG-1":   dict(path="/app/files/Firm/Standards/CFDME_Standards_Digest_rev1.pdf",
                    pat=r"^(\d{1,2})\.\s{1,3}\S", regkeys=[r"Standards Digest rev"]),
    "RBFMT":   dict(path=os.path.join(PROJ, "Validation", "RedButte_E119_test_report_20250924.pdf"),
                    pat=r"^(\d{1,2})\.\s+\S", regkeys=[r"RBFMT-25-0918"]),
    "IWFPE":   dict(path=os.path.join(PROJ, "Validation", "Ironwood_certification_memo_20250929.pdf"),
                    pat=r"^(\d{1,2})\.\s+\S", regkeys=[r"IWFPE-CERT-25-0374"]),
}

ADMIN = re.compile(r"(purpose|references|definitions|worked example|roles|license)",
                   re.I)  # administrative sections: no engineering constraint


def headings(path, pat):
    """Numbered top-level sections only: accept a heading only when its number is
    the next integer after the last accepted one. That drops numbered list items
    inside a section and reference-list restarts at 1."""
    txt = "\n".join((p.extract_text() or "") for p in PdfReader(path).pages)
    out, seen, last = [], set(), 0
    for line in txt.splitlines():
        line = line.strip()
        m = re.match(pat, line)
        if not m:
            continue
        num = int(m.group(1))
        title = re.sub(r"^\d{1,2}\.\s+", "", line)
        if len(title) < 3 or re.search(r"\(\d{4}\)", title):
            continue
        if num != last + 1:
            continue
        last = num
        key = (num, title[:22].lower())
        if key in seen:
            continue
        seen.add(key)
        out.append((str(num), title[:90]))
    return out


def main():
    rows = [r for r in csv.reader(open(os.path.join(HERE, "constraint_register.csv"), encoding="utf-8"))
            if r and not r[0].startswith("#")]
    rows = rows[1:]
    print("CONSTRAINT-FAMILY ENUMERATION  vs  REGISTER")
    print("register rows (one per family):", len(rows))
    for r in rows:
        print(f"   - {r[0]}   [{r[1]} {r[2]}]")
    print()
    gaps, admin, covered = [], [], []
    for key, spec in DOCS.items():
        print(f"--- {key}: {os.path.basename(spec['path'])}")
        for num, title in headings(spec["path"], spec["pat"]):
            token = f"{key}:{num}"
            hits = [r[0] for r in rows if token in r[7].split()]
            if hits:
                covered.append((key, num, title, hits[0]))
                print(f"   [covered ] {num}. {title}  ->  {hits[0]}")
            elif ADMIN.search(title):
                admin.append((key, num, title))
                print(f"   [n/a     ] {num}. {title}  (administrative, no engineering constraint)")
            else:
                gaps.append((key, num, title))
                print(f"   [GAP !!  ] {num}. {title}")
        print()
    import json as _json
    _json.dump({"register_rows": len(rows), "substantive_sections_covered": len(covered),
                "administrative_sections": len(admin), "gaps": len(gaps),
                "families": [r[0] for r in rows]},
               open(os.path.join(HERE, "families_check.json"), "w"), indent=1)
    print(f"substantive sections covered: {len(covered)}")
    print(f"administrative sections (no row needed): {len(admin)}")
    print(f"GAPS (substantive family with no register row): {len(gaps)}")
    for g in gaps:
        print("   GAP:", g)
    return 0 if not gaps else 1


if __name__ == "__main__":
    sys.exit(main())
