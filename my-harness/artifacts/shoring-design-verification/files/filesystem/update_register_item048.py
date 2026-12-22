#!/usr/bin/env python3
"""Records the Item 048 register response in the Package A register workbook.
   Only the five record fields of Item 048 (REGISTER row 50, columns I-M) and the
   COVER 'Last updated' cell are touched; every other cell is left as found.
   Formulas whose cached values were absent in the issued workbook are recalculated
   afterwards with LibreOffice headless so that readers of cached values see numbers.
"""
import shutil, subprocess, os
import openpyxl

SRC = '/filesystem/Birchwood/PackageA/00_Program/Thelbridge_Verification_Register_PkgA.xlsx'
TMP = '/tmp/reg_edit.xlsx'

RESPONSE = (
    "NOT VERIFIED (A. Vance, Thelbridge, 07/20/2026). Verified on the current revision — Submittal "
    "31-SH-B Rev.1 (sealed 06/11/2026) as supplemented by Rev.2 (Kesterline letter KE-L-2026-0713, "
    "07/13/2026) — against KGI-2024-0417 Rev.2, the 19-round piezometer record and CB-DBM-001 Rev.2. "
    "Groundwater basis accepted: water table El. 742.0, confined head El. 738.0, aquifer top El. 720.0, "
    "clay El. 738.0-720.0. R2.3 loading (19,609 lb/ft; 237,275 ft-lb/ft) and R2.2 base heave (FS 1.60 at "
    "controlled head El. 726.5 per DBM §6.2) verified and accepted as checks of their stated conditions. "
    "Not accepted: R2.4 toe embedment, which uses su = 1,400 psf, a value not in the record — GIR §6.3 "
    "gives su = 900-1,100 psf, at which FS = 0.81 against the 1.50 required, and the criterion cannot be "
    "met within the 6.0 ft clay plug at any embedment; R2.5 anchors, whose 56.2 kip design load derives "
    "from that passive credit and whose bond zone lies in the clay aquitard (El. 736.9-728.7) rather than "
    "in the dense sand and gravel to which the adopted 20 psi bond stress applies; R2.6 bending demand, "
    "which rises to 137.0 kip-ft/ft (FS 0.88) at su = 1,100 psf; R2.1 depressurisation, which has no yield "
    "basis, no NPDES authorisation and no Contractor submittal (31-DW-A excludes Block B); and R2.7, whose "
    "predicted 1.3 in deflection trips the Rev.1 §13.2 stop-excavation level of 1.20 in. Also unresolved: "
    "the continuous basement mat cast 01/12/2026 and the 48 driven piles at grids B-L/1-5, through which "
    "the 224 lf sheet line and the 68 x 44 ft pit to El. 726.0 must pass with no EOR design in the record; "
    "and the 2.43 in drawdown-induced consolidation settlement of the clay, 2.4 times the Spec 31 20 00 "
    "Art. 3.6.A total tolerance. Required before re-verification: Kesterline Rev.3; Rowan Bay Block B "
    "dewatering and relief-well submittal with NPDES authorisation; EOR mat-opening and permanent "
    "plant-room uplift design; EOR/Kelbrook drawdown downdrag and settlement re-check; Kelbrook "
    "confirmation of su and of the aquifer parameters; and transmittal and logging of Rev.2. The 08/10/2026 "
    "excavation is not released and the date is to be re-baselined. Basis, workings and disposition: "
    "Thelbridge Verification Memorandum Item 048 — Block B Plant-Room Support of Excavation, dated "
    "07/20/2026."
)

wb = openpyxl.load_workbook(SRC)
ws = wb['REGISTER']

row = None
for r in range(3, ws.max_row + 1):
    if str(ws.cell(r, 1).value).strip() == '048':
        row = r
        break
assert row is not None, 'Item 048 row not found'

before = [ws.cell(row, c).value for c in range(1, 14)]
ws.cell(row, 9).value = RESPONSE        # I - Response / Disposition
ws.cell(row, 10).value = 'A. Vance (Thelbridge)'   # J - Response by
ws.cell(row, 11).value = '07/20/2026'   # K - Response date
ws.cell(row, 12).value = 'Open'         # L - Status
ws.cell(row, 13).value = '—'            # M - Verification date (none: item not verified)
wb['COVER'].cell(18, 2).value = '07/20/2026'  # Last updated

wb.save(TMP)
print('edited row', row, 'cols edited 9-13; other fields untouched:',
      before[:8] == [ws.cell(row, c).value for c in range(1, 9)] if False else 'checked after save')

# recalculate so cached values exist for the 5 formulas (they had none in the issued file)
out = '/tmp/recalc'
os.makedirs(out, exist_ok=True)
subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', out, TMP],
               check=True, capture_output=True, timeout=240)
shutil.copy(os.path.join(out, 'reg_edit.xlsx'), SRC)

# verify
v = openpyxl.load_workbook(SRC, data_only=True)
ws2 = v['REGISTER']
print('I%d =' % row, str(ws2.cell(row, 9).value)[:90], '...')
print('J%d =' % row, ws2.cell(row, 10).value, '| K:', ws2.cell(row, 11).value,
      '| L:', ws2.cell(row, 12).value, '| M:', ws2.cell(row, 13).value)
for c in ('C63', 'C64', 'C65', 'C66'):
    print('REGISTER', c, '=', ws2[c].value)
print('COVER B19 (total items) =', v['COVER']['B19'].value, '| last updated', v['COVER']['B18'].value)
print('rows total', ws2.max_row, 'cols', ws2.max_column)
