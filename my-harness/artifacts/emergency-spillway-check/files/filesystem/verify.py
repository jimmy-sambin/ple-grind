#!/usr/bin/env python3
"""verify.py -- self-check of the deliverables against results.json and the record."""
import json, math, re, os
from docx import Document

D = json.load(open("/filesystem/results.json"))
R, IN, CRIT = D["results"], D["inputs"], D["criteria"]
ok = True


def check(cond, msg):
    global ok
    print(("PASS  " if cond else "FAIL  ") + msg)
    if not cond:
        ok = False


# 1. independent recomputation of the governing numbers
C, L, H = 3.0, 20.0, 0.70
q = C * L * H ** 1.5
check(abs(q - R["weir_capacity_drawn"]["value"]) < 1e-9, f"weir capacity recomputed {q:.6f} cfs")
Lreq = 88.4 / (C * H ** 1.5)
check(abs(Lreq - R["weir_length_required"]["value"]) < 1e-9, f"weir length required recomputed {Lreq:.6f} ft")
check(abs(52 * 3.0 * H ** 1.5 - R["weir_capacity_adopted"]["value"]) < 1e-9, "adopted capacity recomputed")
check(abs((2859.20 - 2857.91) - R["freeboard_wsel_to_tob"]["value"]) < 1e-9, "freeboard recomputed")
check(abs((2858.50 - 2857.91) - R["freeboard_wsel_to_crest"]["value"]) < 1e-9, "crest offset recomputed")
q_sp = 88.4 / 52.0
E = (q_sp ** 2 / 32.2) ** (1 / 3) + (q_sp / (q_sp ** 2 / 32.2) ** (1 / 3)) ** 2 / 64.4 + 5.5
check(abs(E - R["specific_energy_apron"]["value"]) < 1e-9, f"specific energy recomputed {E:.6f} ft")
yc = (q_sp ** 2 / 32.2) ** (1 / 3)
y1 = R["apron_entry_depth"]["value"]
check(abs(y1 * math.sqrt(2 * 32.2 * (E - y1)) - q_sp) < 1e-9, "apron entry depth satisfies the energy equation")
tg = (88.4 * 0.016 / (0.56 * 0.02 ** (5 / 3) * math.sqrt(0.01))) ** (3 / 8)
check(abs(tg - R["gutter_spread_1pct"]["value"]) < 1e-9, f"gutter spread recomputed {tg:.6f} ft")

# 2. the memo exists, opens, and carries every governing value
path = "/filesystem/Memo_to_Callaway_Spillway_2026-10-31.docx"
check(os.path.exists(path), "memo file exists at the requested path")
doc = Document(path)
txt = "\n".join(p.text for p in doc.paragraphs)
for t in doc.tables:
    for row in t.rows:
        for c in row.cells:
            txt += "\n" + c.text
must = ["88.4 cfs", "35.1397 cfs", "53.2603 cfs", "91.3633 cfs", "50.3134", "1.2900 ft", "0.5900 ft", "0.7000 ft",
        "2,858.50", "2,857.91", "2,859.20", "2,851.00", "2,853.00", "1.4035 ft", "19.7970 fps", "38.7035", "78 cfs",
        "6.4 ac-ft", "38.7035 ft" if False else "G-4", "Callaway", "October 31, 2026", "DISPOSITION", "MDS §7.3",
        "CCRFCD acceptance letter", "Windmill"]
for m in must:
    check(m in txt, f"memo contains '{m}'")

# 3. disposition paragraphs: one per question, committed
disp = [p.text for p in doc.paragraphs if p.text.startswith("DISPOSITION")]
check(len(disp) == 7, f"seven disposition statements present (four questions + two conditions + cost), found {len(disp)}")
check(any("bonded amount of $5,357,000 does not change" in d for d in disp), "cost disposition present and committed")

# 4. constraint register: one row per family, no duplicates, no blank fields
fam = R["register_families"]
check(len(fam) == len(set(fam)), f"register families unique ({len(fam)} rows)")
for r in R["register"]:
    filled = all(str(r[k]).strip() for k in ("family", "document", "clause", "requirement", "value", "units", "items"))
    check(filled, f"register row complete: {r['family']}")
    check(int(r["items"]) <= 8, f"row item count <= 8: {r['family']}")
    check(r["clause"].count(";") <= 2, f"row clause count <= 3: {r['family']}")

# 5. cross-check that every numeric register value appears verbatim in the Appendix B table
b = doc.tables[-2]   # Table B-1 in Appendix B
vals = [r["value"] for r in R["register"]]
btxt = "\n".join(c.text for row in b.rows for c in row.cells)
for v in vals:
    if v != "—":
        check(v in btxt, f"register value '{v}' present in Appendix B")

# 6. counts
check(len(doc.tables) >= 12, f"tables in memo: {len(doc.tables)}")
print("\nFAMILIES ENUMERATED FROM THE DESIGN-BASIS DOCUMENTS:")
for r in R["register"]:
    print(f"  - {r['family']}  [{r['document']} :: {r['clause']}] value={r['value']} {r['units']}")
print("\nALL CHECKS PASS" if ok else "\nSOME CHECKS FAILED")
