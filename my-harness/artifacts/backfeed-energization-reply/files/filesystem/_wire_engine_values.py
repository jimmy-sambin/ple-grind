import io, re
p = '/filesystem/build_letter.py'
s = io.open(p, encoding='utf-8').read()

# header: pull the engine blocks into local names
s = s.replace('R = json.load(open("/filesystem/results.json"))\nD = R["derived"]\nDT = R["dates"]',
              'R = json.load(open("/filesystem/results.json"))\nD = R["derived"]\nDT = R["dates"]\n'
              'E = R["equipment"]\nI = R["inverters"]\n'
              'NPC = f"{I[\'nameplate_kw_total\']:,}"          # 2,300\n'
              'T1 = f"{E[\'t1_kva\']:,}"                       # 2,500\n'
              'AD_A = E["ad_A"]\nCSB_MAIN = f"{E[\'csb1_main_A\']:,}"\n'
              'CSB_FDR = f"{E[\'csb1_feeder_A\']:,}"\nPSW_A = f"{E[\'psw1_A\']:,}"\n'
              'PSW_KV = f"{E[\'psw1_kv\']:g}"\nFUSE = E["psw1_fuse"]\n'
              'AUX_A = E["aux1_A"]\nAUX_V = f"{E[\'aux1_v\']:,}"\n'
              'T1P_KV = f"{E[\'t1_primary_kv\']}"\n'
              'N225 = I["NG-XT-225_count"]\nN125 = I["NG-XT-125_count"]\nSKID_KW = 575\n'
              'T1_FLA_SCHED = E["t1_primary_fla_A_schedule"]')

pairs = [
 # section 2 classification paragraph
 ('"For completeness on classification: at 2,300 kW ac at the point of common coupling the site is "',
  'f"For completeness on classification: at {NPC} kW ac at the point of common coupling the site is "'),
 # backfeed description
 ('"2,500 kVA step-up transformer T-1 into the 800 V collection switchboard CSB-1 and the C-1 to C-4 collection "',
  'f"{T1} kVA step-up transformer T-1 into the {AUX_V} V collection switchboard CSB-1 and the C-1 to C-4 collection "'),
 ('"NG-XT-125 inverters (2,300 kW ac in all) are physically isolated. Station load is limited to panelboard AUX-1 "',
  'f"NG-XT-125 inverters ({NPC} kW ac in all) are physically isolated. Station load is limited to panelboard AUX-1 "'),
 ('"\\u2014 100 A at 800 V, at most ", False),',
  'f"\\u2014 {AUX_A} A at {AUX_V} V, at most ", False),'),
 ('(" and the 150E fuses at PSW-1, that is a light, entirely load-side condition, with no export and no "',
  'f" and the {FUSE} fuses at PSW-1, that is a light, entirely load-side condition, with no export and no "'),
 # 3.1 scope
 ('"the ac collection system, the 2,500 kVA pad-mounted step-up transformer and its 13.2 kV interconnection "',
  'f"the ac collection system, the {T1} kVA pad-mounted step-up transformer and its {T1P_KV} kV interconnection "'),
 # 3.2 switching information bullet
 ('"points to be opened, tagged and locked: PSW-1 (15 kV, 600 A load-break, padlockable), the CSB-1 2,000 A "\n         "main breaker, the four 600 A feeder breakers C-1 to C-4 feeding the skids, and the four 600 A fused skid "\n         "disconnects AD-1 to AD-4. Distribution Operations will build its switching order from that, and will "',
  'f"points to be opened, tagged and locked: PSW-1 ({PSW_KV} kV, {PSW_A} A load-break, padlockable), the CSB-1 "\n         f"{CSB_MAIN} A main breaker, the four {CSB_FDR} A feeder breakers C-1 to C-4 feeding the skids, and the "\n         f"four {AD_A} A fused skid disconnects AD-1 to AD-4. Distribution Operations will build its switching order from that, and will "'),
 # appendix rows
 ('"Scope includes the ac collection system, the 2,500 kVA step-up transformer and the 13.2 kV interconnection; "',
  'f"Scope includes the ac collection system, the {T1} kVA step-up transformer and the {T1P_KV} kV interconnection; "'),
 ('"T-1 2,500 kVA, 5.75 % impedance, 13.2 kV / 800Y-462 V, 109 A primary and 1,804 A secondary full load, "\n     "31.4 kA available at CSB-1; PSW-1 15 kV 600 A load-break with 150E fuses; CSB-1 2,000 A main, C-1 to C-4 "\n     "600 A; AUX-1 fed from a 30 A breaker."',
  'f"T-1 {T1} kVA, {E[\'t1_z_pct\']} % impedance, {T1P_KV} kV / {E[\'t1_secondary_v\']}Y-462 V, "\n     f"{T1_FLA_SCHED:.0f} A primary and {D[\'T1_secondary_fla_A\']:.0f} A secondary full load, "\n     f"{E[\'csb1_fault_kA\']} kA available at CSB-1; PSW-1 {PSW_KV} kV {PSW_A} A load-break with {FUSE} fuses; "\n     f"CSB-1 {CSB_MAIN} A main, C-1 to C-4 {CSB_FDR} A; AUX-1 fed from a 30 A breaker."'),
 ('"Four skids, each 2 x NG-XT-225 + 1 x NG-XT-125 = 575 kW ac (2,300 kW total); AD-1 to AD-4 600 A fused, "\n     "padlockable skid disconnects."',
  'f"Four skids, each 2 x NG-XT-225 + 1 x NG-XT-125 = {SKID_KW} kW ac ({NPC} kW total); AD-1 to AD-4 {AD_A} A "\n     "fused, padlockable skid disconnects."'),
 ('"AUX-1 800 V, 100 A main lugs, eight 3-pole 15 A branch circuits to tracker controllers TC-1 to TC-8 \\u2014 the "',
  'f"AUX-1 {AUX_V} V, {AUX_A} A main lugs, eight 3-pole 15 A branch circuits to tracker controllers TC-1 to TC-8 \\u2014 the "'),
]

for old, new in pairs:
    if old not in s:
        raise SystemExit("NOT FOUND:\n" + old[:160])
    s = s.replace(old, new, 1)

io.open(p, 'w', encoding='utf-8').write(s)
print("build_letter.py now sources equipment values from results.json")
