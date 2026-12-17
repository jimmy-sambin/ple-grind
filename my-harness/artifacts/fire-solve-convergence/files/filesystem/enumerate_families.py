#!/usr/bin/env python3
"""enumerate_families.py -- enumerate every constraint family defined by the design-basis
documents of CFDME-2025-041, verify each anchor phrase exists in the document of record,
and diff the enumeration against the constraint register produced by calc_engine.py.

Output: /filesystem/results/register_family_diff.json and a console report.
"""
import json, os, re, sys
import pymupdf, docx

ROOT = "/filesystem"
P = os.path.join(ROOT, "Projects/CFDME-2025-041_Ocotillo_WUI")

DOCS = {
    "MS rev4": os.path.join(ROOT, "Firm/Standards/CFDME_Modeling_Standards_Fire_rev4.pdf"),
    "QA VS rev3": os.path.join(ROOT, "Firm/QA/CFDME_QA_Verification_Standard_rev3.pdf"),
    "Val Proc rev2": os.path.join(ROOT, "Firm/QA/CFDME_Validation_Procedure_rev2.pdf"),
    "Units SOP rev2": os.path.join(ROOT, "Firm/Standards/CFDME_Units_SOP_rev2.pdf"),
    "Digest rev1": os.path.join(ROOT, "Firm/Standards/CFDME_Standards_Digest_rev1.pdf"),
    "SOW": os.path.join(P, "Contracts/CFDME-2025-041_SOW_signed_20251008.pdf"),
    "Reference controlDict": os.path.join(ROOT, "Firm/Standards/Reference_Cases/fireFoam_transient_controlDict.txt"),
    "Falk basis": os.path.join(ROOT, "20251009_Falk_runtime_projection_basis.eml"),
}

def load_text(path):
    if path.endswith(".pdf"):
        d = pymupdf.open(path)
        return "\n".join(p.get_text() for p in d)
    return open(path, encoding="utf-8", errors="replace").read()

TEXT = {k: re.sub(r"[ \t]+", " ", load_text(v)) for k, v in DOCS.items()}

# ---------------------------------------------------------------------------
# Catalogue: (id, document, clause, anchor phrase, register family it belongs to)
# The anchor must appear verbatim (modulo whitespace) in the document text.
# ---------------------------------------------------------------------------
C = [
 ("MS 1", "MS rev4", "§1", "deviations must be identified in the transmittal", "Subcontracted deliverable conformance"),
 ("MS 2", "MS rev4", "§2", "Reviewers shall reject any case in which the regime", "Regime classification"),
 ("MS 3.1", "MS rev4", "§3.1", "The solver is fireFoam", "Solver package and forbidden substitution"),
 ("MS 3.2", "MS rev4", "§3.2", "atmBoundaryLayerInletVelocity", "Wind inlet boundary condition"),
 ("MS 3.3", "MS rev4", "§3.3", "Eddy Dissipation Concept", "Combustion model"),
 ("MS 3.4", "MS rev4", "§3.4", "fvDOM", "Radiation model"),
 ("MS 3.5a", "MS rev4", "§3.5", "JANAF/NASA", "Thermophysical properties, fluid regions"),
 ("MS 3.5b", "MS rev4", "§3.5", "shall be temperature-dependent", "Thermophysical properties, solid regions"),
 ("MS 3.6", "MS rev4", "§3.6", "explicitly forbids substituting a steady HVAC configuration", "Solver package and forbidden substitution"),
 ("MS 4a", "MS rev4", "§4", "1.5", "Puffing frequency"),
 ("MS 4b", "MS rev4", "§4", "no time-invariant flow field exists", "Existence of a time-invariant solution"),
 ("MS 4c", "MS rev4", "§4", "adjustTimeStep yes", "Time-step control"),
 ("MS 4d", "MS rev4", "§4", "at least 25 samples per puffing period", "Write interval and monitor sampling"),
 ("MS 4e", "MS rev4", "§4", "20 puffing periods", "Simulated end time"),
 ("MS 5a", "MS rev4", "§5", "Dynamic Smagorinsky", "SGS turbulence closure"),
 ("MS 5b", "MS rev4", "§5", "first-cell y+", "Wall treatment and first-cell y+"),
 ("MS 6a", "MS rev4", "§6", "Outer leaf", "Conjugate region topology and coupling"),
 ("MS 6b", "MS rev4", "§6", "chtMultiRegion", "Conjugate region topology and coupling"),
 ("MS 6c", "MS rev4", "§6", "factor of four finer", "Tie-concrete interface refinement"),
 ("MS 7", "MS rev4", "§7", "Reuse is prohibited without full physics rebuild", "Cross-regime transfer and reuse"),
 ("MS AppA", "MS rev4", "Appendix A", "Printed siliceous-aggregate concrete", "Thermophysical properties, solid regions"),
 ("QA 3a", "QA VS rev3", "§3", "shall state, at minimum", "Verification section content and precedence"),
 ("QA 3b", "QA VS rev3", "§3", "shall not be released for client transmission", "Verification section content and precedence"),
 ("QA 4", "QA VS rev3", "§4", "GCI is not valid for LES", "GCI applicability"),
 ("QA 5.1", "QA VS rev3", "§5.1", "shall fall in the band 5 to 10", "Plume resolution index D*/dx"),
 ("QA 5.2", "QA VS rev3", "§5.2", "at least 80%", "Pope resolved-TKE criterion"),
 ("QA 6a", "QA VS rev3", "§6", "directly in the body of the report", "Verification section content and precedence"),
 ("QA 6b", "QA VS rev3", "§6", "GCI values shall not appear in LES deliverables", "LES reporting restrictions"),
 ("QA 7", "QA VS rev3", "§7", "specific line item", "Reviewer confirmation duties"),
 ("VAL 3", "Val Proc rev2", "§3", "E = S - D", "Validation reporting form"),
 ("VAL 4", "Val Proc rev2", "§4", "root-sum-square", "Validation uncertainty build-up"),
 ("VAL 5", "Val Proc rev2", "§5", "10% of D", "Validation acceptance criterion"),
 ("VAL 6", "Val Proc rev2", "§6", "Client-amended values may not be substituted", "Source of D and client-amended data"),
 ("VAL 7", "Val Proc rev2", "§7", "not a prediction of wildfire survival time", "E119 versus wildfire scope limitation"),
 ("VAL 9", "Val Proc rev2", "§9", "CFD thermal analysis only", "Stamp boundary"),
 ("UNITS 1a", "Units SOP rev2", "§1", "SI units shall be used internally", "SI internal discipline"),
 ("UNITS 1b", "Units SOP rev2", "§1", "shall carry its unit", "Unit with every value"),
 ("UNITS 2", "Units SOP rev2", "§2", "Preferred units by quantity", "Preferred units by quantity"),
 ("UNITS 3", "Units SOP rev2", "§3", "47.88", "Conversion factors in routine use"),
 ("UNITS 4", "Units SOP rev2", "§4", "Sanity Check Requirement", "Sanity check against case boundary conditions"),
 ("UNITS 5", "Units SOP rev2", "§5", "shall not be checked against the boundary conditions of the other", "Cross-case separation"),
 ("UNITS 6", "Units SOP rev2", "§6", "confirming item 9", "Sanity check against case boundary conditions"),
 ("DIG 1a", "Digest rev1", "§1", "139", "ASTM E119 thermal-transmission criteria"),
 ("DIG 1b", "Digest rev1", "§1", "earlier of the two criteria is reached", "ASTM E119 thermal-transmission criteria"),
 ("DIG 2", "Digest rev1", "§2", "u_val", "Validation uncertainty build-up"),
 ("DIG 3a", "Digest rev1", "§3", "0.00256", "ASCE 7-22 windward design pressure"),
 ("DIG 3b", "Digest rev1", "§3", "Do not multiply K_d into q_z", "ASCE 7-22 windward design pressure"),
 ("DIG 4", "Digest rev1", "§4", "Interpretive Note", "E119 versus wildfire scope limitation"),
 ("DIG 5", "Digest rev1", "§5", "may not be redistributed", "Digest distribution restriction"),
 ("SOW 2", "SOW", "§2", "large-eddy simulation", "Solver package and forbidden substitution"),
 ("SOW 3.1a", "SOW", "§3.1", "six (6) transient mixed-convection wildfire simulations", "Wildfire matrix scope"),
 ("SOW 3.1b", "SOW", "§3.1", "not fewer than twenty (20) puffing cycles", "Simulated end time"),
 ("SOW 3.2a", "SOW", "§3.2", "96 mph", "ASCE 7-22 windward design pressure"),
 ("SOW 3.2b", "SOW", "§3.2", "shall not be substituted for, added to, or interchanged", "Cross-case separation"),
 ("SOW 4", "SOW", "§4", "extends only to the CFD thermal analysis", "Stamp boundary"),
 ("SOW 6", "SOW", "§6", "inclusive of labor, internal cluster compute time", "Fee and compute basis"),
 ("SOW 8", "SOW", "§8", "additional wind directions", "Change-order scope"),
 ("SOW 8b", "SOW", "§8", "different assemblies or geometry revisions", "Geometry of record"),
 ("REF", "Reference controlDict", "whole file", "maxDeltaT", "Time-step control"),
 ("FALK 1", "Falk basis", "point 1", "linear in simulated physical time", "Runtime projection basis"),
 ("FALK 2", "Falk basis", "point 2", "Take the rate from the grid the production case will actually run on", "Runtime projection basis"),
 ("FALK 3", "Falk basis", "point 3", "number of cases the governing", "Runtime projection basis"),
 ("FALK 4", "Falk basis", "point 4", "solver wall clock and nothing else", "Runtime projection basis"),
 ("FALK 5", "Falk basis", "point 5", "assumptions section", "Runtime projection basis"),
 ("SOW 3.1c", "SOW", "§3.1", "240 deg and 270 deg", "Wildfire matrix scope"),
 ("SOW 3.2c", "SOW", "§3.2", "Mean roof height: 6.4 m", "Structural wind case definition"),
 ("MS 3.2b", "MS rev4", "§3.2", "Uniform-velocity inlets", "Wind inlet boundary condition"),
 ("MS 3.3b", "MS rev4", "§3.3", "mixture-fraction-only", "Combustion model"),
 ("MS 3.4b", "MS rev4", "§3.4", "Simple radiation models", "Radiation model"),
 ("MS 3.5c", "MS rev4", "§3.5", "Constant-property short-cuts", "Thermophysical properties, solid regions"),
 ("MS 4f", "MS rev4", "§4", "writeControl adjustableRunTime", "Write interval and monitor sampling"),
 ("MS 5c", "MS rev4", "§5", "hybrid RANS/LES", "SGS turbulence closure"),
 ("MS 6d", "MS rev4", "§6", "smeared conductivity", "Conjugate region topology and coupling"),
 ("QA 5.2b", "QA VS rev3", "§5.2", "ten or more puffing cycles", "Pope resolved-TKE criterion"),
 ("VAL 5b", "Val Proc rev2", "§5", "Compare |E| to u_val", "Validation acceptance criterion"),
 ("UNITS 2b", "Units SOP rev2", "§2", "Column headers in CSV and TXT deliverables", "Unit with every value"),
 ("DIG 1c", "Digest rev1", "§1", "Single-point unexposed-face temperature rise", "ASTM E119 thermal-transmission criteria"),
]

R = json.load(open(os.path.join(ROOT, "results/CFDME-2025-041_disposition_results.json")))
register = R["register"]
fam_to_rows = {}
for row in register:
    fam_to_rows.setdefault(row["family"], []).append(row["no"])

# doc-key normalisation between catalogue and register
DOCALIAS = {
    "MS rev4": "MS rev4", "QA VS rev3": "QA VS rev3", "Val Proc rev2": "Val Proc rev2",
    "Units SOP rev2": "Units SOP rev2", "Digest rev1": "Digest rev1", "SOW": "SOW",
    "Reference controlDict": "Reference controlDict", "Falk basis": "Falk basis",
}

report = {"anchor_failures": [], "uncovered": [], "duplicate_cover": [], "orphan_rows": [],
          "covered": [], "family_count": len({c[4] for c in C})}
seen_families = set()
for cid, doc, clause, anchor, family in C:
    txt = TEXT[doc]
    ok = re.sub(r"\s+", " ", anchor).lower() in re.sub(r"\s+", " ", txt).lower()
    if not ok:
        report["anchor_failures"].append({"id": cid, "doc": doc, "anchor": anchor})
    rows = fam_to_rows.get(family, [])
    seen_families.add(family)
    if not rows:
        report["uncovered"].append({"id": cid, "doc": doc, "clause": clause, "family": family})
    elif len(rows) > 1:
        report["duplicate_cover"].append({"id": cid, "family": family, "rows": rows})
    else:
        report["covered"].append({"id": cid, "family": family, "row": rows[0],
                                  "register_clause": next(r["clause"] for r in register if r["no"] == rows[0])})

for row in register:
    if row["family"] not in seen_families:
        report["orphan_rows"].append({"row": row["no"], "family": row["family"]})

report["summary"] = {
    "catalogue_entries": len(C),
    "distinct_families": len(seen_families),
    "register_rows": len(register),
    "register_families": len(fam_to_rows),
    "covered": len(report["covered"]),
    "anchor_failures": len(report["anchor_failures"]),
    "uncovered_families": len({u["family"] for u in report["uncovered"]}),
    "duplicates": len(report["duplicate_cover"]),
    "orphan_rows": len(report["orphan_rows"]),
}
json.dump(report, open(os.path.join(ROOT, "results/register_family_diff.json"), "w"), indent=2)

print(json.dumps(report["summary"], indent=2))
if report["anchor_failures"]:
    print("\nANCHOR FAILURES (family not evidenced in the cited document):")
    for a in report["anchor_failures"]:
        print("  ", a)
if report["uncovered"]:
    print("\nUNCOVERED FAMILIES:")
    for u in report["uncovered"]:
        print("  ", u)
if report["duplicate_cover"]:
    print("\nDUPLICATE COVERAGE:")
    for d in report["duplicate_cover"]:
        print("  ", d)
if report["orphan_rows"]:
    print("\nORPHAN REGISTER ROWS (no catalogue family):")
    for o in report["orphan_rows"]:
        print("  ", o)
print("\nCOVERED FAMILY -> ROW")
for c in report["covered"]:
    print(f"  {c['family']:55s} row {c['row']:2d}   ({c['register_clause']})")
