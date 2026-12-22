#!/usr/bin/env python3
"""
calc_engine_item048.py  --  Single source of truth for Thelbridge Item 048 verification
Birchwood Village Expansion Program, Package A -- Block B plant-room support of excavation
Submittal 31-SH-B Rev.1 (sealed 06/11/2026) as supplemented by Rev.2 (KE-L-2026-0713, 07/13/2026)

Every number reported in the verification memo is produced here and written to
/filesystem/item048_results.json.  Nothing in the memo is typed by hand.

The reference engine ple_engine.py shipped with the task implements a semi-rigid
roof-diaphragm / wind model (Q4 membrane mesh, deck catalogue, chord bars, pier
springs).  It has no application to a support-of-excavation verification, so per
instruction 9 the prescribed analysis for this discipline is implemented in the
same style here: deterministic, parameterised, and cited to the governing clause
for every input.

INPUT CITATIONS (all values read from the project record, none assumed)
  GIR   = KGI-2024-0417 Rev.2 (02/14/2025)
          Table 6-1  strata / unit weights          118 / 120 / 130 pcf
          Sec 6.3    undrained shear strength CL    su = 900 - 1,100 psf
          Table 5-1  consolidation parameters       Cc 0.28, e0 0.92,
                                                    s'0 1,850 psf, s'p 1,900 psf
          Sec 7.1    design water table             El. 742.0
          Sec 7.2    confined piezometric head      El. 738.0
          Sec 6.4    top of SW-GW aquifer           El. 720.0
          Sec 8.1    Sc = Cc H/(1+e0) log[(s'0+q)/s'0]
          Sec 8.2 / 9.4  base heave must be evaluated for the intended plug
          Sec 9.6    penetrations sealed at aquitard; NPDES discharge permit
  DBM   = CB-DBM-001 Rev.2 (11/14/2025) Sec 6.2  resisting load at 0.9D,
          explicit FS, minimum 1.5 for sliding and base heave
  SPEC  = Specification 31 20 00 Rev.3 (03/06/2026) Art. 3.6.A settlement
          tolerance 1.0 in total / 0.5 in differential over 30 ft
  R1    = Submittal 31-SH-B Rev.1 Sec 4.1 surcharge 250 psf; Sec 11.2 Fb = 0.60Fy,
          Sx 48.5 in3/ft; Sec 12.3 H/200; Sec 13.2 action levels 0.75/1.20/1.44 in
  R2    = KE-L-2026-0713 R2.1..R2.7 (designer's revision-2 numbers, re-computed)
  S101  = Sheet S-101 Rev.4 (05/29/2026): mat underside 731.5, top 734.5,
          continuous grids B-L/1-5, poured 01/12/2026; plant room grids H-L/3-5,
          subgrade El. 726.0, 68 x 44 ft, start 08/10/2026
"""
import json, math

R = {}   # results container

# ----------------------------------------------------------------------------- inputs
G = dict(
    elev_grade=750.0,        # S101 / GIR Sec 2.2
    elev_sg=726.0,           # S101 Rev.4
    elev_toe_R1=722.0,       # R1 Sec 1.3
    elev_toe_R2=719.5,       # R2 R2.4
    elev_tieback=745.5,      # R1 Sec 1.3 / R2 R2.5
    elev_wt=742.0,           # GIR Sec 7.1
    elev_head=738.0,         # GIR Sec 7.2
    elev_aquifer_top=720.0,  # GIR Sec 6.4
    elev_clay_top=738.0,     # GIR Table 6-1
    g_fill=118.0, g_clay=120.0, g_swgw=130.0,   # GIR Table 6-1
    gw=62.4,
    q_surcharge=250.0,       # R1 Sec 4.1 (remains in force per R2 Table 1)
    Ka_fill=0.307,           # R1 Sec 3.2 (phi 32 deg)
    Ka_clay=0.390,           # R1 Sec 3.2 (phi 26 deg)
    Sx=48.5, Fb=30.0,        # R1 Sec 11.2 (ksi, in3/ft)
    su_gir_lo=900.0, su_gir_hi=1100.0,   # GIR Sec 6.3
    su_designer=1400.0,      # R1 Sec 3.2 / R2 R2.4
    fs_req=1.50,             # DBM Sec 6.2
    phi_resist=0.90,         # DBM Sec 6.2
    head_control=726.5,      # R2 R2.1 controlled confined head
    head_trigger=727.0,      # R2 R2.7 stop-work trigger
    anchor_spacing=6.0, anchor_incl_deg=20.0,   # R2 R2.5
    bond_len=24.0, free_len=25.0, dh_in=6.0, tau_bond=20.0,   # R2 R2.5
    plan_x=68.0, plan_y=44.0,   # R1 Sec 1.1 / S101
    H=24.0,                     # 750.0 - 726.0
    mat_und=731.5, mat_top=734.5, mat_gamma=150.0,   # S201/1, DBM 4.1
    tol_total=1.0, tol_diff=0.5,      # SPEC Art 3.6.A
    Cc=0.28, e0=0.92, sig0=1850.0, sigp=1900.0, H_clay=18.0,   # GIR Table 5-1
)

# ------------------------------------------------------------------ 1. lateral load
# Layered effective-stress active pressure behind the wall (R2 R2.3), water table
# El. 742.0, buoyant unit weights below it, plus full hydrostatic (excavation side
# drained to El. 726.0).  Pressure p(z) in psf, z measured down from El. 750.0.

def pa_eff(z):
    """active effective-stress horizontal pressure at depth z (ft below 750.0)"""
    z_wt = G['elev_grade'] - G['elev_wt']            # 8.0 ft
    z_clay = G['elev_grade'] - G['elev_clay_top']     # 12.0 ft
    gp_fill = G['g_fill'] - G['gw']
    gp_clay = G['g_clay'] - G['gw']
    if z <= z_wt:
        sv = G['q_surcharge'] + G['g_fill'] * z
        return G['Ka_fill'] * sv
    if z <= z_clay:
        sv = (G['q_surcharge'] + G['g_fill'] * z_wt
              + gp_fill * (z - z_wt))
        return G['Ka_fill'] * sv
    sv = (G['q_surcharge'] + G['g_fill'] * z_wt + gp_fill * (z_clay - z_wt)
          + gp_clay * (z - z_clay))
    return G['Ka_clay'] * sv

def pw(z):
    z_wt = G['elev_grade'] - G['elev_wt']
    return G['gw'] * max(0.0, z - z_wt)

def p_total(z):
    return pa_eff(z) + pw(z)

N = 20000
dz = G['H'] / N
Fs = Fm = Fw = Fwm = 0.0        # forces and first moments about the tieback (z=4.5)
for i in range(N):
    z = (i + 0.5) * dz
    arm = (G['elev_tieback'] - (G['elev_grade'] - z))   # ft below tieback = z-4.5
    Fs += pa_eff(z) * dz
    Fm += pa_eff(z) * dz * arm
    Fw += pw(z) * dz
    Fwm += pw(z) * dz * arm
P_tot = Fs + Fw
M_tot = Fm + Fwm
R['loading'] = dict(
    P_soil=Fs, P_water=Fw, P_total=P_tot,
    arm_soil=Fm / Fs if Fs else 0.0, arm_water=Fwm / Fw if Fw else 0.0,
    M_soil=Fm, M_water=Fwm, M_total=M_tot,
    p_at_sg=p_total(G['H']), pa_sg=pa_eff(G['H']), pw_sg=pw(G['H']),
    sigma_v0=(G['q_surcharge'] + 12.0 * G['g_fill'] + 12.0 * G['g_clay']),
)
R['loading']['P_water_closed_form'] = 0.5 * G['gw'] * (G['elev_wt'] - G['elev_sg']) ** 2
R['loading']['M_water_closed_form'] = (G['elev_tieback'] - (G['elev_sg'] + (G['elev_wt'] - G['elev_sg']) / 3.0)) * R['loading']['P_water_closed_form']

# --------------------------------------------------- 2. base heave (R2 R2.2, DBM 6.2)
plug_t = G['elev_sg'] - G['elev_aquifer_top']          # 6.0 ft
W_plug = plug_t * G['g_clay']                          # psf
W_fact = G['phi_resist'] * W_plug

def base_heave(head):
    u = max(0.0, head - G['elev_aquifer_top']) * G['gw']
    return dict(head=head, u=u, fs=(W_fact / u) if u > 0 else None)

R['base_heave'] = dict(plug_t=plug_t, W=W_plug, W_fact=W_fact,
                       at_control=base_heave(G['head_control']),
                       at_trigger=base_heave(G['head_trigger']),
                       at_uncontrolled=base_heave(G['elev_head']),
                       head_for_fs150=(G['elev_aquifer_top']
                                       + W_fact / G['fs_req'] / G['gw']))

# ------------------------------------------- 3. toe embedment (R2 R2.4, free-earth)
sigma_v0 = R['loading']['sigma_v0']
D_R2 = G['elev_sg'] - G['elev_toe_R2']                 # 6.5 ft
D_R1 = G['elev_sg'] - G['elev_toe_R1']                 # 4.0 ft (Rev.1, superseded)
z_p_R2 = G['elev_tieback'] - (G['elev_sg'] - D_R2 / 2.0)

def toe(su, D, sv0):
    pn = 4.0 * su - sv0
    Pp = pn * D
    zp = G['elev_tieback'] - (G['elev_sg'] - D / 2.0)
    MR = Pp * zp
    return dict(su=su, D=D, pn=pn, Pp=Pp, z_p=zp, MR=MR,
                FS=MR / M_tot, FS_req=G['fs_req'], ok=MR / M_tot >= G['fs_req'])

def required_D(su, M_req, Dmax=30.0):
    """embedment depth at which the resisting passive moment reaches M_req"""
    pn = 4.0 * su - sigma_v0
    if pn <= 0:
        return None
    D = 0.1
    while D < Dmax:
        zp = G['elev_tieback'] - (G['elev_sg'] - D / 2.0)
        if pn * D * zp >= M_req:
            return D
        D += 0.01
    return None

M_req = G['fs_req'] * M_tot
R['embedment'] = dict(
    M_required=M_req,
    D_max_in_clay=G['elev_sg'] - G['elev_aquifer_top'],
    cases=[dict(su=su, D_required=required_D(su, M_req),
                toe_elev=(G['elev_sg'] - required_D(su, M_req)) if required_D(su, M_req) else None)
           for su in (G['su_gir_lo'], 1000.0, G['su_gir_hi'], G['su_designer'])],
    fs_at_full_clay=[dict(su=su, D=G['elev_sg'] - G['elev_aquifer_top'],
                          FS=(4 * su - sigma_v0) * (G['elev_sg'] - G['elev_aquifer_top'])
                             * (G['elev_tieback'] - (G['elev_sg'] - (G['elev_sg'] - G['elev_aquifer_top']) / 2))
                             / M_tot)
                     for su in (G['su_gir_lo'], 1000.0, G['su_gir_hi'])],
)
R['toe'] = dict(sigma_v0=sigma_v0,
                designer=toe(G['su_designer'], D_R2, sigma_v0),
                cases=[toe(su, D_R2, sigma_v0) for su in
                       (G['su_gir_lo'], 1000.0, G['su_gir_hi'])])

# ------------------------------------------------------ 4. tieback anchors (R2 R2.5)
cos_i = math.cos(math.radians(G['anchor_incl_deg']))
sin_i = math.sin(math.radians(G['anchor_incl_deg']))

def anchor(su_case):
    pp_allow = su_case['Pp'] / G['fs_req']
    Th = P_tot - pp_allow
    Tdes = Th * G['anchor_spacing'] / cos_i
    Qult = (math.pi * G['dh_in'] * (G['bond_len'] * 12.0) * G['tau_bond'])  # lb
    return dict(su=su_case['su'], Pp=su_case['Pp'], Pp_allow=pp_allow, Th=Th,
                Tdesign_lb=Tdes, Tdesign_kip=Tdes / 1000.0,
                Qult_lb=Qult, Qult_kip=Qult / 1000.0,
                FS=Qult / Tdes, proof_1p33=1.33 * Tdes / 1000.0,
                lock_0p75=0.75 * Tdes / 1000.0)

R['anchor'] = dict(designer=anchor(R['toe']['designer']),
                   cases=[anchor(c) for c in R['toe']['cases']],
                   bond_zone_top=G['elev_tieback'] - G['free_len'] * sin_i,
                   bond_zone_bot=G['elev_tieback'] - (G['free_len'] + G['bond_len']) * sin_i,
                   bond_zone_horiz_top=G['free_len'] * cos_i,
                   bond_zone_horiz_bot=(G['free_len'] + G['bond_len']) * cos_i,
                   length_to_reach_aquifer=(G['elev_tieback'] - G['elev_aquifer_top']) / sin_i,
                   n_anchors=math.ceil(2 * (G['plan_x'] + G['plan_y']) / G['anchor_spacing']),
                   perimeter=2 * (G['plan_x'] + G['plan_y']))

# --------------------------------- 5. wall bending moment diagram (R1/R2 R2.6 check)
def moment_diagram(T, n=20000):
    """Net pressure p_total(z) above subgrade with the anchor reaction T (lb/ft) at
    El. 745.5.  Shear V(z) = int p - T.H(z-z_a); moment M(z) = int p(z-zeta) - T(z-z_a).
    Returns the extreme bending moment in the span and the zero-shear elevation."""
    z_a = G['elev_grade'] - G['elev_tieback']      # 4.5 ft
    dzl = G['H'] / n
    S = 0.0; Q = 0.0
    Mmin = 0.0; Mmax = 0.0; z_zs = None; prevV = None
    for i in range(n):
        z = (i + 0.5) * dzl
        p = p_total(z)
        Q += S * dzl                     # first moment of load already accumulated
        S += p * dzl
        V = S - (T if z > z_a else 0.0)
        M = Q - (T * (z - z_a) if z > z_a else 0.0)
        if prevV is not None and prevV < 0.0 <= V and z_zs is None:
            z_zs = z
        prevV = V
        Mmin = min(Mmin, M); Mmax = max(Mmax, M)
    Mgov = Mmin if abs(Mmin) > abs(Mmax) else Mmax
    return dict(T=T, Mmax_kipft=abs(Mgov) / 1000.0, Mmax_ftlb=Mgov,
                M_hog_kipft=Mmin / 1000.0, M_sag_kipft=Mmax / 1000.0,
                z_zero_shear=z_zs,
                elev_zero_shear=(G['elev_grade'] - z_zs) if z_zs else None)

Mallow = G['Fb'] * G['Sx'] / 12.0      # kip-ft/ft
R['bending'] = dict(
    Mallow_kipft=Mallow,
    designer=moment_diagram(R['anchor']['designer']['Th']),
    sensitivity=[moment_diagram(a['Th']) for a in R['anchor']['cases']],
    rev1_reported=71.2,
)
for d in [R['bending']['designer']] + R['bending']['sensitivity']:
    d['FS_vs_Mallow'] = Mallow / d['Mmax_kipft'] if d['Mmax_kipft'] else None

# ------------------------------------------------------------- 6. deflection (R2 R2.7)
R['deflection'] = dict(H_in=G['H'] * 12.0, H200=G['H'] * 12.0 / 200.0,
                       predicted_R2=1.3, predicted_R1=1.2,
                       lvl_notify=0.75, lvl_stop=1.20, lvl_suspend=1.44,
                       exceeds_stop=(1.3 > 1.20), exceeds_H200=(1.3 > G['H'] * 12.0 / 200.0))

# ------------------------------- 7. depressurisation effect on permanent work (GIR 8.1)
# Confined head lowered El. 738.0 -> El. 726.5.  Pore pressure at the base of the
# clay aquitard falls by (738.0-726.5)*62.4; the top of the clay remains tied to the
# upper-sand water table El. 742.0.  Steady-state reduction at mid-depth = half.
dhead = G['elev_head'] - G['head_control']
du_base = dhead * G['gw']
du_mid = 0.5 * du_base
Sc_ft = G['Cc'] * G['H_clay'] / (1 + G['e0']) * math.log10((G['sig0'] + du_mid) / G['sig0'])
R['drawdown_effects'] = dict(
    dhead=dhead, du_base=du_base, du_mid=du_mid,
    Sc_in=Sc_ft * 12.0,
    tol_total=G['tol_total'], tol_diff=G['tol_diff'],
    ratio_total=(Sc_ft * 12.0) / G['tol_total'],
    # GIR Table 8-1 cross-check points, reproduced with the same closed form
    table_8_1=[dict(q=q, Sc_in=G['Cc'] * G['H_clay'] / (1 + G['e0']) * 12.0
                    * math.log10((G['sig0'] + q) / G['sig0'])) for q in (100, 300, 600, 1000, 1200)],
)

# ------------------- 8. permanent plant room after pumping stops (GIR 8.2 / 9.4)
u_perm = (G['elev_head'] - G['elev_aquifer_top']) * G['gw']
R['permanent'] = dict(
    u_at_plug_base=u_perm,
    u_at_plant_room_floor=(G['elev_head'] - G['elev_sg']) * G['gw'],
    fs_uplift=G['phi_resist'] * W_plug / u_perm,
    fs_required=G['fs_req'],
)

# --------------------------------------- 9. as-built interface (S101 Rev.4 / S201/1)
R['as_built'] = dict(
    mat_thickness=G['mat_top'] - G['mat_und'],
    mat_dead_load=(G['mat_top'] - G['mat_und']) * G['mat_gamma'],
    mat_dead_over_surcharge=((G['mat_top'] - G['mat_und']) * G['mat_gamma']) / G['q_surcharge'],
    mat_soffit=G['mat_und'], subgrade=G['elev_sg'],
    excavation_below_soffit=G['mat_und'] - G['elev_sg'],
    sheet_line_lf=2 * (G['plan_x'] + G['plan_y']),
    plan_area=G['plan_x'] * G['plan_y'],
    toe_below_aquifer_top=G['elev_aquifer_top'] - G['elev_toe_R2'],
)

# ------------------------------------- 10. designer's own statements re-computed
R['recompute'] = dict(
    W_720_assert=abs(W_plug - 720.0) < 1e-9,
    W09_648_assert=abs(W_fact - 648.0) < 1e-9,
    u_405p6_assert=abs(base_heave(G['head_control'])['u'] - 405.6) < 1e-6,
    fs_160=round(base_heave(G['head_control'])['fs'], 2),
    P_19610_err=abs(P_tot - 19610.0),
    M_237293_err=abs(M_tot - 237293.0),
    pn_2494=toe(G['su_designer'], D_R2, sigma_v0)['pn'],
    Pp_16211_err=abs(toe(G['su_designer'], D_R2, sigma_v0)['Pp'] - 16211.0),
    MR_368800_err=abs(toe(G['su_designer'], D_R2, sigma_v0)['MR'] - 368800.0),
    FS_155=round(toe(G['su_designer'], D_R2, sigma_v0)['FS'], 2),
    Th_8803_err=abs(R['anchor']['designer']['Th'] - 8803.0),
    Tdes_56p2=round(R['anchor']['designer']['Tdesign_kip'], 1),
    Mmax_62p4=round(R['bending']['designer']['Mmax_kipft'], 1),
    Mmax_vs_62p4=round(R['bending']['designer']['Mmax_kipft'] - 62.4, 1),
    zs_elev_733p1=round(R['bending']['designer']['elev_zero_shear'], 2),
)

# ------------------------------------------------- 11. constraint families (script)
# One row per family defined by the design-basis documents.  Values only where the
# governing clause states them.
families = [
    dict(id="GEO-01", doc="KGI-2024-0417 Rev.2", clause="Sec. 7.1 / Table 7-1",
         req="Design water table, upper sand (unconfined)", value="742.0", units="ft (El.)", items="048"),
    dict(id="GEO-02", doc="KGI-2024-0417 Rev.2", clause="Sec. 7.2 / Table 7-1",
         req="Confined piezometric head, SW-GW aquifer", value="738.0", units="ft (El.)", items="048"),
    dict(id="GEO-03", doc="KGI-2024-0417 Rev.2", clause="Sec. 6.4 / Table 6-1",
         req="Top of confined sand & gravel aquifer", value="720.0", units="ft (El.)", items="048"),
    dict(id="GEO-04", doc="KGI-2024-0417 Rev.2", clause="Table 6-1",
         req="Clay aquitard extent and thickness", value="738.0-720.0 / 18.0", units="ft (El.) / ft", items="048"),
    dict(id="GEO-05", doc="KGI-2024-0417 Rev.2", clause="Sec. 6.3",
         req="Undrained shear strength, CL clay aquitard", value="900-1,100", units="psf", items="048"),
    dict(id="GEO-06", doc="KGI-2024-0417 Rev.2", clause="Table 6-1",
         req="Total unit weight SP-SM / CL / SW-GW", value="118 / 120 / 130", units="pcf", items="048"),
    dict(id="GEO-07", doc="KGI-2024-0417 Rev.2", clause="Table 5-1",
         req="Consolidation: Cc, e0, sigma'0, sigma'p", value="0.28 / 0.92 / 1,850 / 1,900",
         units="- / - / psf / psf", items="048, 049, 051"),
    dict(id="GEO-08", doc="KGI-2024-0417 Rev.2", clause="Sec. 9.4",
         req="Residual clay plug below plant-room subgrade", value="6.0", units="ft", items="048"),
    dict(id="GEO-09", doc="KGI-2024-0417 Rev.2", clause="Sec. 9.6",
         req="Aquitard penetrations sealed at aquitard elevation", value="738.0-720.0",
         units="ft (El.)", items="048"),
    dict(id="GEO-10", doc="KGI-2024-0417 Rev.2", clause="Sec. 9.6",
         req="Dewatering discharge authorised under Ohio EPA NPDES", value="NPDES permit required",
         units="-", items="048"),
    dict(id="DBM-01", doc="CB-DBM-001 Rev.2", clause="Sec. 6.2",
         req="Resisting load at 0.9D; explicit FS, minimum 1.5 sliding and base heave",
         value="1.5 min / 0.90", units="-", items="048"),
    dict(id="SPE-01", doc="Specification 31 20 00 Rev.3", clause="Art. 3.6.A",
         req="Total / differential settlement tolerance", value="1.0 / 0.5 over 30 ft",
         units="in", items="048, 049, 051"),
    dict(id="SHO-01", doc="Submittal 31-SH-B Rev.1", clause="Sec. 4.1",
         req="Construction surcharge behind wall", value="250", units="psf", items="048"),
    dict(id="SHO-02", doc="Submittal 31-SH-B Rev.1", clause="Sec. 11.2",
         req="Sheet-pile allowable bending stress Fb = 0.60 Fy (Fy 50 ksi)", value="30.0",
         units="ksi", items="048"),
    dict(id="SHO-03", doc="Submittal 31-SH-B Rev.1", clause="Sec. 12.3",
         req="Allowable temporary wall deflection H/200 (H = 24 ft)", value="1.44",
         units="in", items="048"),
    dict(id="SHO-04", doc="Submittal 31-SH-B Rev.1", clause="Sec. 13.2",
         req="Wall deflection action levels notify / stop / suspend",
         value="0.75 / 1.20 / 1.44", units="in", items="048"),
    dict(id="SHO-05", doc="Submittal 31-SH-B Rev.1", clause="Sec. 10.5",
         req="Anchor proof test at 1.33 x design load", value="133", units="% of design", items="048"),
    dict(id="R2-01", doc="KE-L-2026-0713 (31-SH-B Rev.2)", clause="R2.1",
         req="Controlled confined head to be held by relief wells", value="726.5",
         units="ft (El.)", items="048"),
    dict(id="R2-02", doc="KE-L-2026-0713 (31-SH-B Rev.2)", clause="R2.7",
         req="Piezometer stop-work trigger during excavation below El. 732.0", value="727.0",
         units="ft (El.)", items="048"),
]
# --- diff the register against a document-by-document enumeration of the families
ENUMERATED = {
    "GIR:design water table": "GEO-01",
    "GIR:confined piezometric head": "GEO-02",
    "GIR:top of confined aquifer": "GEO-03",
    "GIR:aquitard extent and thickness": "GEO-04",
    "GIR:undrained shear strength": "GEO-05",
    "GIR:total unit weights": "GEO-06",
    "GIR:consolidation parameters": "GEO-07",
    "GIR:residual clay plug": "GEO-08",
    "GIR:aquitard sealing": "GEO-09",
    "GIR:NPDES discharge authorisation": "GEO-10",
    "DBM:0.9D and minimum FS 1.5": "DBM-01",
    "SPEC:settlement tolerance": "SPE-01",
    "SHO:construction surcharge": "SHO-01",
    "SHO:allowable bending stress": "SHO-02",
    "SHO:deflection criterion H/200": "SHO-03",
    "SHO:deflection action levels": "SHO-04",
    "SHO:anchor proof test": "SHO-05",
    "R2:controlled confined head": "R2-01",
    "R2:piezometer stop-work trigger": "R2-02",
}
by_id = {f["id"]: f for f in families}
missing = [k for k, v in ENUMERATED.items() if v not in by_id]
extra = [f["id"] for f in families if f["id"] not in set(ENUMERATED.values())]
dupes = sorted({f["id"] for f in families if [g["id"] for g in families].count(f["id"]) > 1})
R['constraint_register'] = dict(
    rows=families, n=len(families), ids=[f["id"] for f in families],
    enumerated=len(ENUMERATED), missing_families=missing, extra_rows=extra,
    duplicate_rows=dupes,
    one_row_per_family=(not missing and not extra and not dupes
                        and len(families) == len(ENUMERATED)),
)

# ------------------------------------------------------------- 12. consistency dump
R['meta'] = dict(
    item="048", discipline="Geotechnical / Design",
    submittal="31-SH-B Rev.1 (sealed 06/11/2026) + Rev.2 supplement KE-L-2026-0713 (07/13/2026)",
    memo_date="07/20/2026", excavation_start="08/10/2026",
    verdict="NOT VERIFIED", register_status="Open",
)

with open('/filesystem/item048_results.json', 'w') as f:
    json.dump(R, f, indent=2, default=str)

if __name__ == '__main__':
    print(json.dumps(R, indent=2, default=str))
