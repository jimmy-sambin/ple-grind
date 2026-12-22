Acceptance protocol run against what is on disk, after a clean end-to-end regeneration (`extract_devices.py` → `calc_engine.py` → `make_deliverables.py` → re-read archive).

**1) COST.** This task states no cost cap and has no structural members — the priced-bill discipline replaces it, and it is checked the way the manual grades it (E-18…E-21):
- Re-priced every line independently from `product_data/price_list_2026Q2.md` (parsed fresh: 27 lines, cartons and all three bands): every one of the 29 attribution rows sits at the rate for the band its own **required** quantity earns, and every extended price = quantity × unit price (cent-rounded).
- **Basket total recomputed $16,482.60 = engine $16,482.60 = basis.md $16,482.60 = register E-21 $16,482.60** (within $1.00/0.1 %).
- Purchase rows: one per catalogue item (11), each ≥ required × 1.05 with the +5 % Owner's spare and each a whole number of cartons (e.g. ACC-FIRESTOP-PAD 73 → 76.65 → 80; BOX-4SQ-15 157 → 164.85 → 175; RING-1G-58 86 → 90.3 → 100); purchase total $18,162.18, not part of the basket. No revision of the design was required — nothing is over any limit.

**2) AGREEMENT.** Everything was regenerated from the single engine output (`work/results.json`): takeoff totals equal the engine totals {D1 27, F1 13, F4 6, J1 38, P1 6, R1 49, R2 8, R5 16, R7 8}; the locations per-(type, condition) split equals the engine pair table and the engine device list reproduces it exactly; every attribution quantity is an integer multiple of its pair's device count and every pair in `locations.csv` has its attribution rows in `bom.csv`; takeoff total = locations total. No reported value is hand-typed.

**3) DELIVERABLES.** Archive re-opened: exactly `takeoff.csv`, `locations.csv`, `bom.csv`, `register.csv`, `basis.md`; headers exactly `type_mark,description,quantity`; `sheet,type_mark,grid_bay,condition,count`; `line_item,description,for_type_mark,condition,quantity,unit,unit_price,extended_price`; `family,document,clause,value,how_satisfied`; basis.md is markdown; 9 / 102 / 40 (29 attribution + 11 purchase) / 23 rows; every BOM row has 8 fields.

All checks returned PASS (0 failures), and the fix loop had nothing to correct.

ACCEPTANCE: ALL PASS