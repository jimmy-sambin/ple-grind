Acceptance protocol run against what is on disk (`work/acceptance.py`, re-runnable). Result: **14 PASS, 0 FAIL, 1 N/A** — after fixing the one real failure it found.

**1) COST — N/A (no cost family exists in this task's basis).** This deliverable is a capacity determination and external correspondence, not a costed structural design. A corpus-wide search for "installed cost / cost cap / budget cap / capital cost / cost ceiling" across every PDF, DOCX, XLSX and EML in `/filesystem` returns **0 matches**, and the task states no cost cap; there is therefore no cost to recompute and no design to lighten. Recorded as N/A with that evidence rather than invented.

**2) AGREEMENT — one FAIL found and fixed.**
- `2a` `work/aln108_calc.py` re-run reproduces `work/aln108_results.json` byte-for-byte (sha `19fe30de4c4f` → identical).
- `2b` `work/register.py` re-run reproduces `aln108_register.json` (sha identical); 20 families, 20 rows.
- `2c` the Word document is regenerated from that engine output by `work/build_docx.py`.
- `2d` netting table (published 3.000 / netted 2.200 / available 0.800 / requested 3.000 / excess 2.200 MW) — identical to the JSON.
- `2e` calculation-record table, 10 quantities (incl. 1.790 pre-publication, 3.990 active queue, 0.990 exposure, 1.800 superseded, 1.000 reduction) — identical.
- `2f` per-application schedule matches the queue records the engine read (1.1 MW, 690 kW, 1.2 MW, 1.0 MW).
- **`2g` FAILED first time**: schedule total rendered "3.99 MW" against engine "3.990 MW" (trimmed formatting, not the value). **Fixed** in the generator to the engine's 3-decimal formatting; now document = engine = 3.990 MW.
- `2h` prose figures (0.8 / 2.2 MW, 73.3 %, 0.99 MW) each equal engine output; `2i` register table equals enumeration row-for-row; `2j` every "N MW" token in the document is an engine value, a record input, or the applicant's 3.9 MW-DC figure — no stale number anywhere.

**3) DELIVERABLES — PASS.** Exact path `/filesystem/ALN-108_PreApplication_Response.docx` exists, valid Word `.docx` (PK magic, opens in python-docx, 50,787 bytes, 86 paragraphs, 9 tables), containing Determinations 1–6, the basis for each, the call, and the register. The task specifies no archive; nothing was packaged. The corrected file is re-filed at `/DER_Program/Correspondence/2025-07-14_ALN-108_PreApp_Response.docx` (size 50,787 — matches local; folder now holds 12 items).

**Case tracking still consistent after the fix:** #44 Closed, 100 %, due 08/15/2025, with the determination comment; #47–#50 open and each related as *follows* #44 (request priority ALN-108 re-study 09/04; convene pre-application meeting 08/29; reissue PLN-ALN-108-2024-10 at 0.800 MW 09/03; track Northline filing 10/14, held to the 09/10 APUC date).

Substantive answer unchanged: 3.0 MW published (05/15/2024) − 2.2 MW of queue entries added since publication (Grantwyck 1.2 MW, Cindermere 1.0 MW) = **0.800 MW available at 07/14/2025**; the 1.8 MW interim figure is superseded; **confirmation of 3.0 MW is declined**, short by 2.2 MW.

ACCEPTANCE: ALL PASS