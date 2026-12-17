Ran the full acceptance protocol against what is on disk.

**1) COST** — the brief states no dollar cap; the governing caps are documentary (water allocation, discharge authorisation, TM‑4, chemical lead times). I re-derived the whole cost from `schedule.csv` alone (unit‑day apportionment by hours held, crew shifts apportioned by attended hours, daily metered/trucked water at SW‑01/SI‑04 rates, sewer/tanker by declared route, whole packages at VD‑06 prices) and compared it line by line with `resources.json`:

| line | recomputed | reported |
|---|---|---|
| skid rental | 14,350.00 | 14,350.00 |
| crews | 23,780.00 | 23,780.00 |
| water | 4,886.47 | 4,886.47 |
| sewer | 4,558.03 | 4,558.03 |
| tanker | 18,329.14 | 18,329.14 |
| chemicals | 10,130.00 | 10,130.00 |
| **total** | **76,033.63** | **76,033.63** |

Every cap passes: sewer 484,897 gal ≤ 500,000 gal (SW‑03 Rev B); every calendar day inside SW‑01/SI‑04 (tightest 75.7 % of its limit); all work finished hour 601 vs TM‑4 day 1,128 h; every chemical order inside its lead time. The earlier three cent-level disagreements (cost computed from unrounded activity times vs the rounded schedule) were fixed by making `resources.json` be computed from the rows exactly as written to the CSVs — no revision of the design was needed since nothing was over a cap.

**2) AGREEMENT** — the engine is re-run from scratch into a temp directory and every deliverable is diffed against disk: `flush_plan.csv` (52 rows), `chemistry_plan.csv` (56), `schedule.csv` (108), `acceptance_matrix.csv` (160), `MOP.md` and `constraint_register.csv` regenerate **identically** (0 value differences); every hydraulic number in the plan (flow, governing-segment velocity, Reynolds, required head, available head, flush and system volumes) is re-derived from M-601/M-602/VD-01/VD-02/VD-05 by a fresh `calc_engine` call and matches; the rinse conductivity threshold equals the engine acceptance limit 676.5 µS/cm.

**3) DELIVERABLES** — `output/submission.zip` holds exactly `flush_plan.csv`, `chemistry_plan.csv`, `acceptance_matrix.csv`, `schedule.csv`, `resources.json`, `constraint_register.csv`, `MOP.md`; CRC clean; each member byte-identical (SHA‑256) to the file on disk; every required column present under the brief's normalisation; `chemical_orders` is a list with `product_id/packages/lead_days/order_by_day`; `cost.total_usd` present; no placeholder token anywhere; every stage token one of the seven; every `skid_id` a unit on hire.

47 checks executed, 0 failures. Key results unchanged: 8 circuits, flows 214–1,220 gpm all inside the three hired skids' curves, MO‑AZOLE on C1‑C5/C7/C8 and PS‑AZOLE on C6, 6/8 rinse displacements with a seven-link cascade, 678,508 gal drawn, 593,999 gal effluent (484,897 to MH‑14, 109,102 by tanker), rinse endpoint governing C1–C7 (margin 0.011–0.029) and the discharge volume governing C8 (0.030).

ACCEPTANCE: ALL PASS