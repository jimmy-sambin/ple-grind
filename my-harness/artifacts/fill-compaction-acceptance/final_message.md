Acceptance protocol run against what is on disk — results below.

**1) COST — PASS (2/2)**
No cost cap, priced schedule or Thelbridge-designed member/connection set exists in the task or in the 40 PDF/XLSX/DOCX/EML project files (programmatic scan for *cost cap / not to exceed / budget cap / installed cost / cost ceiling / GMP*: zero hits). The deliverable is a materials-acceptance determination on Contractor-placed fill, so there is nothing to resize or re-export. The only cost-bearing statements in the record are the contractual allocation of rework/retest to the Contractor (Arts. 3.4.C.1, 3.8.A) and the computed make-up water quantities (71 lb/CY ≈ 8.5 gal/CY at FD-14; 82 lb/CY ≈ 9.8 gal/CY at FD-17) — not a design cost.

**2) AGREEMENT — PASS (8/8)**
- `calc_engine.py` re-runs cleanly and is deterministic (byte-identical JSON on repeat).
- `build_record.py` regenerated the whole record from the engine output (no hand-typed values).
- **Every numeric token in the document (223 occurrences, 57 distinct quantities) regenerates from `results_item054.json`** — allow-list built only from engine output; ASTM designations, clause numbers, report/record IDs, grid refs, equipment models, dates and template contact block filtered as identifiers. Three genuine gaps were fixed, not excused: the signed moisture-window bounds (−1 %/+2 %) now come from the engine, an elided identifier ("FDR-BA-01 to -05") was spelled out in full, and ASTM/equipment identifiers were classified correctly.
- Table 2 (per-test recomputation) matches the engine rows cell-for-cell; Table 1 (limits) matches engine limits (121.98 pcf; 8.2–11.2 %); Annex A carries exactly one row per constraint family (21/21) with every quoted requirement verified verbatim in the issued specification.

**3) DELIVERABLES — PASS (9/9)**
Exact path and filename `/filesystem/Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx`; valid OOXML package (`word/document.xml` + content types present), opens with python-docx; template's five sections retained in order; signature block completed (Karen Tarbray, Materials/QA Reviewer, 07/16/2026); 5 tables; 12-page PDF rendering refreshed in `/filesystem/exports/`.

**Record substance unchanged and complete:** determination **REJECTED — Lift 6 not accepted**; basis ASTM D1557 Method C (Arts. 1.2.A.1/.2, 2.1.D, 3.4.B/.C.3/.D, 1.4.C) with limits ≥ 121.98 pcf and 8.2–11.2 % from VMT-25-0918-P04 (128.4 pcf / 9.2 %); density passes 4/4 (97.2/96.2/95.7/98.2 %) but moisture fails at FD-14 (−3.1 pts) and FD-17 (−3.4 pts); basis established by the Section, RFI 014, the sealed D1557 report (NET as 31-PR-A, register Item 012), the Contractor's own declared Proctor and geotech §9.5, with the D698 curve excluded by Art. 1.2.A.1 and refuted as material (Wexford Ridge CL-ML, 68 % fines, PI 11); testing/record gaps (no moisture deviation or two-criteria disposition, stockpile D1557/RFI 079 retest open, FDR-BA-01…05, test strip, proof-roll memo, gauge records absent) and the nine actions A1–A9 plus the six things required before anything is built on the fill.

ACCEPTANCE: ALL PASS