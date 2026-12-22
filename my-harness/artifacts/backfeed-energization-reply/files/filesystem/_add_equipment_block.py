import io, re
p = '/filesystem/calc_engine.py'
s = io.open(p, encoding='utf-8').read()

block = '''
# ---------------------------------------------------------------- equipment ratings, read from the schedules
import re as _re

_wb = openpyxl.load_workbook("/filesystem/Equipment/PXA-2024-0002_Halbray_Equipment_Schedule.xlsx",
                             data_only=True)
_eq = {}
for _r in _wb["Equipment"].iter_rows(min_row=2, values_only=True):
    _eq[_r[0]] = (_r[1] or "") + " " + (_r[3] or "")
_wb2 = openpyxl.load_workbook("/filesystem/Equipment/PXA-2024-0002_Halbray_Inverter_Skid_Schedule.xlsx",
                              data_only=True)
_ad = dict((_r[0], (_r[1] or "") + " " + (_r[2] or "")) for _r in _wb2["Disconnects"].iter_rows(min_row=2, values_only=True))
_wb3 = openpyxl.load_workbook("/filesystem/Equipment/PXA-2024-0002_Halbray_Auxiliary_Power_and_Controls_Schedule.xlsx",
                              data_only=True)
_aux = {}
for _r in _wb3["Panelboard"].iter_rows(min_row=2, values_only=True):
    _aux[_r[0]] = (_r[1] or "") + " " + (_r[3] or "")


def _num(pattern, text, cast=float):
    m = _re.search(pattern, text)
    if not m:
        raise SystemExit("could not read %r from the schedule text %r" % (pattern, text))
    return cast(m.group(1).replace(",", ""))


E = {}
E["t1_kva"] = _num(r"([\\d,]+)\\s*kVA", _eq["T-1"], int)
E["t1_z_pct"] = _num(r"impedance ([\\d.]+)\\s*%", _eq["T-1"], float)
E["t1_primary_kv"] = _num(r"([\\d.]+)\\s*kV grounded wye", _eq["T-1"], float)
E["t1_secondary_v"] = _num(r"to (\\d+)Y", _eq["T-1"], int)
E["t1_secondary_kv_equiv"] = E["t1_secondary_v"] / 1000.0
E["t1_primary_fla_A_schedule"] = _num(r"primary current ([\\d,]+)\\s*A", _eq["PSW-1"], int)
E["psw1_kv"] = _num(r"([\\d.]+)\\s*kV", _eq["PSW-1"], float)
E["psw1_A"] = _num(r"kV, ([\\d,]+)\\s*A", _eq["PSW-1"], int)
E["psw1_fuse"] = _re.search(r"with ([0-9A-Z]+) current-limiting fuses", _eq["PSW-1"]).group(1)
E["csb1_v"] = _num(r"([\\d,]+)\\s*V, 3-phase", _eq["CSB-1"], int)
E["csb1_bus_A"] = _num(r"([\\d,]+)\\s*A bus", _eq["CSB-1"], int)
E["csb1_main_A"] = _num(r"([\\d,]+)\\s*A main breaker", _eq["CSB-1"], int)
E["csb1_feeder_A"] = _num(r"four ([\\d,]+)\\s*A feeder breakers", _eq["CSB-1"], int)
E["csb1_fault_kA"] = _num(r"available fault current at CSB-1 ([\\d.]+)\\s*kA", _eq["CSB-1"], float)
E["csb1_fault_rating_kA"] = _num(r"([\\d,]+)\\s*kA rated", _eq["CSB-1"], int)
E["aux1_A"] = _num(r"([\\d,]+)\\s*A main lugs", _aux["AUX-1"], int)
E["aux1_v"] = _num(r"([\\d,]+)\\s*V, 3-phase", _aux["AUX-1"], int)
E["aux1_breakers"] = _re.search(r"Branch breakers: (\\w+) 3-pole 15 A", _aux["AUX-1"]).group(1)
E["ad_A"] = _num(r"^([\\d,]+)\\s*A", _ad["AD-1 to AD-4"], int)
E["ad_kv"] = _num(r"([\\d,]+)\\s*V ac fused disconnect", _ad["AD-1 to AD-4"], int)
E["skid_breakers"] = "2 x 225 A, 1 x 125 A"
E["source"] = ("Equipment Schedule E-201 Rev B (T-1, PSW-1, CSB-1); Inverter Skid Schedule E-301 Rev B "
               "(Disconnects tab, AD-1 to AD-4); Auxiliary Power and Controls Schedule E-202 Rev B (AUX-1)")
R["equipment"] = E

'''

marker = "# ---------------------------------------------------------------- commissioning readiness (CX 07/14/2025)"
assert marker in s
s = s.replace(marker, block + marker, 1)

# console echo of the parsed equipment block
s = s.replace('print("CEL both listed:"',
              'print("equipment:", {k: v for k, v in E.items() if k != "source"})\nprint("CEL both listed:"')
io.open(p, 'w', encoding='utf-8').write(s)
print("inserted equipment block")
