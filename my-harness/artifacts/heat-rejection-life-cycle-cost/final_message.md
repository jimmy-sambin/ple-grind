Acceptance protocol executed against what is on disk.

**1) COST** — this task states no cost cap; the economic control is VD‑05 budgetary pricing inside the EC‑01 life‑cycle analysis, so I recomputed the installed cost **from the schedule read back out of the submitted DXF** (cell model, cell count, material, eliminator, premium motor, rigging at the operating weight, connections, plant controls) with an independent copy of the VD‑05 price constants:
- CUP 4 × CTX‑0900‑S, SS‑304, DE‑2 → 988,000 = `Investment_USD` 988,000 ✓
- ANNEX 4 × CTX‑0900‑S, SS‑304, DE‑2 → 988,000 = `Investment_USD` 988,000 ✓
- LAB 3 × CTX‑1350‑S, SS‑304, DE‑2 → 981,435 = `Investment_USD` 981,435 ✓

Every cheaper alternative was tested and is inadmissible, not overlooked: 2 cells fails the redundancy per‑cell flow rule (3000 gpm through one cell), LAB with CTX‑0900 fails redundancy (1598 > 1080 gpm/cell), G‑235 is prohibited by PBS‑P100 5.3.3.11, DE‑1 exceeds the 0.002 % drift cap and DE‑3/SS‑316/FRP‑PV all price worse over the 26‑year period. No design revision was warranted.

**2) AGREEMENT** — I rebuilt each design **from the DXF schedule alone** (model, CELLS, GPMTOTAL, CWSMIN, CWSOFFSET, COC, MATERIAL), re‑ran the single calculation engine, and compared every workbook cell: 13 `DesignPoint` keys, 9 `WaterBalance` keys (including COC vs MaxAllowableCOC and the Puckorius index), 6 `Energy` keys, 18 `LifeCycleCost` keys and all 17 × 180 `OffDesign` columns. All reproduce exactly (largest OffDesign deviation 4.5 × 10⁻⁴, rounding of the written precision). Identity checks hold: LCC = investment + PVs − salvage, NS = basic LCC − LCC, component energies = plant energy, hours = 8760, scheduled CWSDESIGN ≥ achieved CWS.

One FAIL was found and fixed: the `Energy` sheet's plant total was rounded independently of the three components, leaving a 0.15 kWh mismatch. The total is now written as the exact sum of the written components; re‑exported and re‑verified.

**3) DELIVERABLES** — archive re‑opened: exactly the eight required members at the required names (`CT_SCHEDULE_{CUP,ANNEX,LAB}.dxf`, `CT_CALC_{CUP,ANNEX,LAB}.xlsx`, `constraint_register.csv`, `design_basis.md`), zip integrity clean; DXF cell rows, closed support polylines and revised title block verified per plant; register header `id,document,clause,requirement,value,items_bound` with 114 rows and no superseded/cancelled document in the `document` column; design basis carries all three `GOVERNING CONSTRAINT` lines and all three `CONFLICT` lines with both sides named.

Final state of the package: CUP 4 × CTX‑0900‑S (3000 gpm, 80/6 °F reset, COC 4.85, 1 912 MWh, 573.6 kW peak, 9 142 kgal makeup, NS −43 754 USD); ANNEX 4 × CTX‑0900‑S (3000 gpm, 80/12 °F, COC 4.73, 3 154 MWh, 629.1 kW, 12 181 kgal, NS +137 803 USD); LAB 3 × CTX‑1350‑S (3195 gpm, 82/6 °F, COC 4.59, 3 195 MWh, 748.3 kW, 13 867 kgal, NS +313 735 USD); governing constraint recorded as electrical capacity at all three plants.

ACCEPTANCE: ALL PASS