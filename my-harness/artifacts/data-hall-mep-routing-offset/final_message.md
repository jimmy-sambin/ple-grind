Acceptance protocol run against the files on disk, with every FAIL fixed and re-verified.

## 1) COST / material
This task states **no monetary cost and no cost cap** — the seven sheets carry geometry/construction data (A-601 cabinet schedule, A-602 containment/pathway data), not prices, and the scoring is material efficiency `min(1, L_opt/L_yours)`. I therefore recomputed the quantity take-off from the model and compared it against the reported values: 

`tray 44.50 m · busway 54.10 m · CHW 80.62 m · total route 179.22 m · drop stubs 11.00 m · underfloor 0.00 m · 136 supports · 44 drops · 94 racks · 104 heads · 8 columns` — regenerated from the IFC and matching the reconciliation exactly (PASS). The design was already lightened: one service run **per rack-row pair** instead of per row (3 runs/service, not 6 → ≈101 m of route removed) and no tray run crosses a busway spine. The take-off and the optimisation note are now stored in `reconciliation.json → cost`.

## 2) AGREEMENT — engine is the single source of truth
`solution.py` is the one engine; every schedule value and every `Pset_DCM_*` property is computed from it (nothing typed by hand). Acceptance re-derived each reported quantity **independently from the IFC on disk** and compared: counts, route lengths, drop lengths, headroom, sprinkler clearance, tray/busway separation, PDU zone, CRAH distances, row coverage, support spans. Two genuine defects were found and fixed:
- **FAIL** reported service lengths included drop stubs → engine now reports `route_overhead / route_underfloor / drop_length / total` separately; IFC and JSON agree to 0.1 mm.
- **FAIL** CRAH distance used a centre-to-box metric → now a documented box-to-box metric over route + terminations, reproducible from the file (max 1580 mm ≤ 2500).
Re-running the engine twice gives an **identical IFC (md5 `a8cdf963…`)** and an identical `reconciliation.json`.

## 3) DELIVERABLES — re-opened
- `output/solution.py` — 51.7 kB, self-contained (ifcopenshell 0.8.4 + numpy), runs headless in 5.5 s, writes one IFC4 to `sys.argv[1]`, default `output/model.ifc`; creates missing directories and writes `reconciliation.json` beside the IFC.
- `output/model.ifc` — 1.02 MB, **IFC4**, 427 elements, `express_rules=True` → **0 errors**; mm units, metre placement translations, 2-D profile points, Project→Site→Building→Storey→elements, racks `IfcFurniture/USERDEFINED/"Rack"` with 180° facing rotations about the footprint centre.
- `output/reconciliation.json` — 11.4 kB, valid JSON with a 17-row constraint register (one row per family, each with sheet/clause/value/units/items/how applied), notes-not-applied list, cost take-off and all results.

Final gate status: 0 hard clashes (re-derived from the IFC), all three networks connected and reaching their entries, 100 % row coverage, headroom 2620 mm, 475 mm below deflectors, 400 mm tray/busway, no PDU-zone intrusion, supports ≤ 1400 mm. **34/34 acceptance checks pass.**

ACCEPTANCE: ALL PASS