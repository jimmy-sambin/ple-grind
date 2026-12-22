Acceptance protocol run against disk, two real defects found and fixed at source, then re-verified: **50 checks, 0 failures.**

**1) COST — recomputed independently from the schedule and the rate of record**
Re-derived from the source logs (fine-grid solver summary: t = 40.00 s in 5 h 45 min ⇒ 6.9565 simulated s per wall-clock h; authorized endTime 8.00 + 20 × 1.15 = 31.00 s; SOW §3.1 procures 6 cases): **4.4562 h = 4 h 27 min per case**, **26.7375 h = 26 h 44 min** for the matrix, attempt 3 = 6 h 41 min = **1.500×** one authorized case. All identical to the engine and to the note. This task states **no monetary cost cap and procures no members or connections**, so the structural form of item 1 (installed cost vs cap, member take-off, lighter re-design) has no counterpart — the cost quantity the task does state (solver wall clock) is what was recomputed, and the projection-basis limitation is disclosed in the note rather than presented as a commitment.

**2) AGREEMENT — engine re-run, every reported value matched exactly**
`calc_engine.py` re-ran and reproduced `results.json` identically; each value was then re-derived a *second* way from the raw sources and matched against the document text. **Two FAILs found and fixed:**
- **Step count.** The engine stored the unrounded 14 090.909 steps while the note reports 14,091 — a value the engine could not regenerate exactly. Fixed at source: `n_steps` is now the integer (raw kept as `n_steps_raw`).
- **Froude number.** The register carried the scoping memo's tabulated 1.48 at 8 m/s; recomputing u/√(gD) gives 1.47. Fixed: the register now states **0.92, 1.47, 2.21 at 5, 8, 12 m/s**, with the memo's 1.48 reconciled explicitly in §3.2(a) and Appendix B.
Everything else reconciled on the first pass: 0.87 Hz / 1.15 s / 0.41 %, 31.00 s, 0.0460 s, 0.0100 s, maxCo 0.9, 674 writes, 11,214,862 cells, 7.52/84 %, 6.9565 s/h, 24 060.4 s, and every source-derived register value traced verbatim to a log or memo.

**3) DELIVERABLES — exact path and format**
`/filesystem/CFDME-2025-041_transient_solve_disposition_revA.docx` — valid OOXML package, opens cleanly, 167 paragraphs and 20 tables across 15 pages, letterhead on the page header, reviewer signature table and PE stamp block with the boundary language, dated 10/10/2025, units/rounding rules met (time 2 dp, clock h/min, Hz and s 2 dp, write interval 4 dp). No archive was requested and none is offered; `calc_engine.py` and `results.json` sit beside it as the reproducible source of every number. The register holds exactly one row per constraint family (20), none over 3 clauses or 8 numbers.

ACCEPTANCE: ALL PASS