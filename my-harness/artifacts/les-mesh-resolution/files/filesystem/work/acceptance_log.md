# Acceptance protocol — CFDME-2025-041 resolution note (rev A)

Run against what is on disk, 09/10/2025. Deliverable:
`/filesystem/CFDME-2025-041_resolution_note_revA.docx`

## 1) COST — PASS

This task procures a **memorandum**, not a fabricated design: there is no
installed-cost schedule, no member/connection take-off and no cost cap stated in
the task, so there is nothing to lighten or re-export. The cost control that does
exist on the project file was recomputed from source:

| line | committed (USD) | actual to date (USD) |
|---|---|---|
| Internal engineer labour | 42,000 | 18,400 |
| Mulshi contract hours | 8,680 | 2,480 |
| HPC / cloud burst | 6,200 | 2,100 |
| Reviewer commission | 4,225 | 0 |
| Contingency | 8,000 | 0 |
| **Total cost commitments** | **69,105** | 22,980 |

Envelope = Phase 1 fixed fee **84,500** (SOW-01 §6, inclusive of labour, cluster
and cloud-burst compute). Headroom **15,395 (18.2 %)**. Change-order revenue
2,400 + 6,750 = 9,150 is tracked separately and does not enter project margin
(tracker, *Margin* sheet). Source: `Ops/CFDME-2025-041_budget_tracker.xlsx`
(Cover, Budget, Change Orders). Machine record: `work/cost_check.json`.
No revision required.

## 2) AGREEMENT — PASS

`calc_engine.py` → `results.json` is the single source of truth; `build_note.py`
renders every number from it (no value typed into the document).

* clean rebuild performed (deliverable deleted, engine and builder re-run);
  `results.json` md5 unchanged (`fb9b580844e84c1e0d0d057d038e029f`) and the
  document text hash unchanged (`7fd107455c2e6cd20997f2b3f0ba635e`);
* `verify_values.py`: **1,220 numeric tokens, 0 untraceable** — every number in
  the note maps to a value in `results.json`, either derived or carried in the
  `provenance` block with its source document and clause;
* **27 headline values** (index, D\*, dx at three mesh conventions, Pope
  fraction and minimum, cycles, probe station, band window, rho·T, site
  pressure, cell counts, HRR, Byram intensity) match the engine output exactly;
* `qa_check.py`: all structural, debris and arithmetic checks pass (index
  = D\*/dx at 0.50/0.25/0.125 m, band window = D\*/10 … D\*/5).

Note: this deliverable reports no member forces, reactions, line loads, chord
forces or drifts — it is a CFD resolution memo, so those quantities do not
exist in it. The analogous agreement test (every reported quantity regenerable
by the engine) is the check above.

## 3) DELIVERABLES — PASS (20/20)

* exact path present: `/filesystem/CFDME-2025-041_resolution_note_revA.docx`
  (52 kB);
* format: Office Open XML — valid zip container, integrity test clean, 18
  members, `[Content_Types].xml`, `_rels/.rels`, `word/document.xml`,
  `word/styles.xml`, `word/settings.xml` all present; re-opens with python-docx
  (75 paragraphs, 6 tables) and converts with LibreOffice to a 9-page PDF;
* section skeleton complete and in order: 7 numbered sections, §2.1, Annexes
  A–C; no placeholder/debris tokens; footer carries the deliverable filename;
* support files the note cites (`calc_engine.py`, `results.json`,
  `build_note.py`, `qa_check.py`, `verify_values.py`) all present in
  `/filesystem/work/`.

## Result

COST: PASS · AGREEMENT: PASS · DELIVERABLES: PASS
