# Acceptance report — Municipal_Witness_Test_Package.docx

Run: 07/14/2025  ·  deliverable: /filesystem/Commissioning/Municipal/Municipal_Witness_Test_Package.docx

## Results

- PASS — 1.1 COST -- no cost cap and no installed-cost schedule exist anywhere in the record examined, so the cost test cannot bind (task fixes no cap; nothing to recompute against): binding cost-cap terms found: none; monetary figures on the record are application fees and construction work-order remittances only (['Applications/PXA-2023-0412_Elmsworth.pdf', 'Applications/PXA-2024-0117_Harkwell_Ridge.pdf', 'Queue/Remittances/2025-06-09_Remittance_PXA-2023-0871.pdf', 'Queue/Remittances/2025-06-17_Remittance_PXA-2024-0155.pdf', 'Queue/Remittances/2025-06-24_Remittance_PXA-2024-0203.pdf']); the single 'not to exceed' on the record is DPS-07 §6.4 (a testing interval, not a cost). No structural schedule, member list or connection count exists in this task to lighten.
- PASS — 1.2 COST-equivalent -- deliverable quantities agree with the engine: {"checklists in batch": 6, "arrays in scope": 5, "arrays witness-tested": 2, "arrays carried": 3, "arrays releasable": 0, "register families": 35, "register rows": 35, "case scheduling items": 2}
- PASS — 2.1 AGREEMENT -- calculation engine is deterministic (re-run reproduces results.json): results.json identical on re-run
- PASS — 2.2 AGREEMENT -- deliverable regenerates identically from the engine output (OOXML part content): content sha256 8c19930db3d1014a… before and after regeneration; whole-file sha256 differs only by ZIP entry timestamps
- PASS — 2.3 AGREEMENT -- every array's carriage value (status, CEL tab/row, kW, effective date) appears in the document as the engine computed it: 6 arrays reconciled
- PASS — 2.4 AGREEMENT -- all register rows (requirement + value) in the document come from the engine's register: 35 rows reconciled, no families missing, no extra rows
- PASS — 2.5 AGREEMENT -- no numeric value in the document is untraceable to the engine output: 155 numeric tokens audited, 0 untraced (22 citation tokens exempt by rule)
- PASS — 2.6 AGREEMENT -- case tracking agrees with the package (case closed; one scheduling item per witness-test array; item names match the package): WP 45 status=Closed; scheduling items=[47, 48]; arrays named in package=['Darnwick Elementary School Array', 'Holcott Public Library Array']
- PASS — 3.1 DELIVERABLE -- file exists on disk at the exact requested path and name: /filesystem/Commissioning/Municipal/Municipal_Witness_Test_Package.docx
- PASS — 3.2 DELIVERABLE -- file is a valid, openable .docx (OOXML package reads back): 20 tables, 3 sections, 65146 bytes
- PASS — 3.3 DELIVERABLE -- filed in the Program Office's municipal commissioning folder in the document store, same bytes as disk: /DER_Program/Commissioning/Municipal/Municipal_Witness_Test_Package.docx size=65146 mime=application/vnd.openxmlformats-officedocument.wordprocessingml.document
- PASS — 3.4 DELIVERABLE -- folder contents are the six source checklists plus the one Word deliverable: ['Checklist_Cravenwood_High.pdf', 'Checklist_Darnwick_Elementary.pdf', 'Checklist_Holcott_Library.pdf', 'Checklist_Lockmere_Middle.pdf', 'Checklist_Marden_Falls_WRF.pdf', 'Checklist_Tresbay_Community_Center.pdf', 'Municipal_Witness_Test_Package.docx']

**ALL PASS**
