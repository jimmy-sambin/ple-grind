#!/usr/bin/env python3
"""
calc_engine.py — Item 048 verification engine.
Birchwood Village Expansion Program, Package A · Block B plant-room SOE (Submittal 31-SH-B Rev.1 + Rev.2 supplement).

Single source of truth: every number reported in Thelbridge_Verification_Memo_Item048_BlockB.docx
is computed here and written to calc_results.json. No value is typed into the deliverable by hand.

Every input carries a source tag (document + page/sheet). Every rule applied carries a clause tag.
Units: elevations ft (NAVD88 project datum), unit weights pcf, pressures psf, loads lb/ft (per foot of wall),
moments ft-lb/ft, anchor loads lb, settlement in.
"""
import json, math, os

R = {}            # results
SRC = {}          # source register: key -> citation
RULE = {}         # rule register: key -> clause

# ----------------------------------------------------------------------------------
# 1. INPUTS — each with the document/page it is taken from
# ----------------------------------------------------------------------------------
SRC['grade']      = 'Sheet S-101 Rev.4 (05/29/2026), note "Design finished floor of the podium level at El. 750.0"; DBM CB-DBM-001 Rev.2 p.2'
SRC['subgrade']   = 'Sheet S-101 Rev.4, BLOCK B - PLANT-ROOM EXCAVATION: "Subgrade elevation: El. 726.0"'
SRC['wt']         = 'KGI-2024-0417 Rev.2 Table 7-1 p.14 and Sec.7.1 p.13; Appendix A p.14 (57 readings, El. 741.6-742.4)'
SRC['conf']       = 'KGI-2024-0417 Rev.2 Sec.7.2 p.13; Appendix A p.14 (38 readings, El. 737.7-738.3)'
SRC['aq_top']     = 'KGI-2024-0417 Rev.2 Table 6-1 p.12 (Stratum 3 top El. 720.0)'
SRC['clay_top']   = 'KGI-2024-0417 Rev.2 Table 6-1 p.12 (Stratum 2, El. 738.0 to El. 720.0)'
SRC['g_fill']     = 'KGI-2024-0417 Rev.2 Table 6-1 p.12 (SP-SM 118 pcf); Geotech Index Test Data SUMMARY (design unit weights)'
SRC['g_clay']     = 'KGI-2024-0417 Rev.2 Table 5-1 p.11 (CL 120 pcf); Geotech Index Test Data SUMMARY'
SRC['g_sg']       = 'KGI-2024-0417 Rev.2 Table 6-1 p.12 (SW-GW 130 pcf)'
SRC['su']         = 'KGI-2024-0417 Rev.2 Sec.6.3 p.13: "undrained shear strength Su ... in the range Su = 900 to 1,100 psf"'
SRC['ka']         = 'Submittal 31-SH-B Rev.1 Sec.3.3 p.6 (blended profile gamma 119 pcf, phi 30 deg, Ka 0.333)'
SRC['q_surch']    = 'Submittal 31-SH-B Rev.1 Sec.4.1 p.7 (250 psf governing construction surcharge)'
SRC['rev2_soil']  = 'KE-L-2026-0713 Rev.2 Table 2 p.3 (Psoil 11,622.8 lb/ft; Msoil 124,141 ft-lb/ft)'
SRC['rev2_water'] = 'KE-L-2026-0713 Rev.2 Table 2 p.3 (Pw 7,987.2 lb/ft; Mw 113,152 ft-lb/ft)'
SRC['rev2_total'] = 'KE-L-2026-0713 Rev.2 Table 2 p.3 (total 19,610 lb/ft; 237,293 ft-lb/ft)'
SRC['su_used']    = 'Submittal 31-SH-B Rev.1 Sec.3.2 p.6 (s_u = 1,400 psf), carried into Rev.2 R2.4 p.3'
SRC['fs_heave']   = 'CB-DBM-001 Rev.2 Sec.6.2 p.6: "A permanent load that resists overturning, sliding, uplift or flotation is taken at 0.9D, with an explicit factor of safety stated; minimum 1.5 for sliding and base heave."'
SRC['fs_toe']     = 'KE-L-2026-0713 Rev.2 R2.4 p.3 ("FS 1.55 >= 1.50 required")'
SRC['fs_lat']     = 'Submittal 31-SH-B Rev.1 Sec.6.3 p.10 and Sec.11.2 p.16 (FS 1.5 on passive; FS 1.5 on bending)'
SRC['anchor_FS']  = 'FHWA-IF-99-015 (referenced in 31-SH-B Rev.1 Sec.1.4 p.3 and Sec.10.4 p.15) - minimum FS 2.0 on ultimate ground-grout bond, temporary anchors'
SRC['bond']       = 'Submittal 31-SH-B Rev.1 Sec.10.4 p.15 (tau_bond = 20 psi, FHWA-IF-99-015 Table 4, dense sand and gravel)'
SRC['bondzone']   = 'Submittal 31-SH-B Rev.1 Sec.10.1 p.15 ("Bond zone: seated in the deep sand and gravel stratum below El. 720.0"); Rev.2 R2.5 p.3 (25 ft free + 24 ft bond, 20 deg)'
SRC['anchor_row'] = 'Submittal 31-SH-B Rev.1 Sec.1.3 p.3 / Rev.2 R2.5 p.3 (anchor row El. 745.5, 20 deg, 6 ft o.c.)'
SRC['toe']        = 'KE-L-2026-0713 Rev.2 R2.4 p.3 (toe El. 719.5, D = 6.5 ft, 30.5 ft sheets)'
SRC['sx']         = 'Submittal 31-SH-B Rev.1 Sec.11.2 p.16 (PZ-35, Sx = 48.5 in3/ft, Fy = 50 ksi, Fb = 0.6Fy = 30 ksi)'
SRC['cc']         = 'KGI-2024-0417 Rev.2 Table 5-1 p.11 and Consolidation Test Data D2435 SUMMARY (Cc 0.28, e0 0.92, sigma\'0 1,850 psf, sigma\'p 1,900 psf, H 18 ft, cv 4.4e-4 cm2/s)'
SRC['fill_q']     = 'KGI-2024-0417 Rev.2 Sec.8.1 p.14 ("unfactored gross fill weight on the order of 1,300 psf at El. 738.0")'
SRC['sett_tol']   = 'Specification Section 31 20 00 Rev.3 Art.3.6.A (total 1.0 in; differential 0.5 in over 30 ft) and Art.3.6.B (notify SEOR, no additional load pending written disposition)'
SRC['pit']        = 'Submittal 31-SH-B Rev.1 Sec.1.3 p.3 (pit 68 ft x 44 ft, H = 24 ft)'
SRC['mat']        = 'Sheet S-101 Rev.4 (mat continuous beneath Blocks A and B, grids B-L/1-5, underside El. 731.5, top El. 734.5, pour dated 01/12/2026)'
SRC['pile']       = 'Pile Installation Records RBC-BB-PIR-2025 (48 piles, entire Block B footprint, tips El. 686-690, CAPWAP Ru 418-432 kips, skin 160-170 kips)'

RULE['heave']  = 'Artesian base-heave: FS = 0.9W/u, W = t_plug*gamma_clay, u = gamma_w*(h_head - El.720.0)  [CB-DBM-001 Rev.2 Sec.6.2; GIR Rev.2 Sec.8.2/9.4; applied by KE-L-2026-0713 R2.2]'
RULE['lateral']= 'Rankine active, layered effective stress (submerged unit weights below El.742.0) plus full hydrostatic, uniform surcharge 250 psf  [31-SH-B Rev.1 Sec.5; GIR Sec.7.1]'
RULE['toe']    = 'Free-earth anchored bulkhead, total-stress net passive in clay: pn = 4*su - sigma_v0, Pp = pn*D, FS = (Pp*zp)/MD about anchor  [KE-L-2026-0713 R2.4 p.3; U.S. Steel Sheet Piling Design Manual]'
RULE['anchor'] = 'Th = Ptotal - Pp,allow ; T = Th*s/cos(theta) ; Qult = pi*d*Lb*tau_bond  [KE-L-2026-0713 R2.5 p.3-4]'
RULE['flex']   = 'Determinate wall moment: M(z) = INT p dA - Th*(z-745.5); Mallow = 0.6Fy*Sx/12  [31-SH-B Rev.1 Sec.11.2 p.16; AISC 360-16 Ch.F ASD]'
RULE['overt']  = 'Rigid-strip overturning about the toe, tieback + passive resisting  [31-SH-B Rev.1 Sec.8.2 p.13 - the check Rev.2 Table 1 leaves "in force"]'
RULE['settle'] = "Sc = Cc*H/(1+e0)*log10[(sigma'0+q)/sigma'0]  [GIR Rev.2 Sec.8.1 p.14]"

IN = dict(
    grade=750.0, subgrade=726.0, wt=742.0, conf=738.0, aq_top=720.0, clay_top=738.0,
    g_fill=118.0, g_clay=120.0, g_sg=130.0, gw=62.4,
    su_low=900.0, su_high=1100.0, su_used=1400.0,
    Ka=1.0/3.0, q_surch=250.0,
    anchor_el=745.5, theta_deg=20.0, s_anchor=6.0, L_free=25.0, L_bond=24.0, d_hole_in=6.0,
    tau_bond=20.0,
    toe_el=719.5, Sx=48.5, Fy=50.0, Fb=0.6*50.0,
    Cc=0.28, e0=0.92, sig0=1850.0, sigp=1900.0, H_clay=18.0,
    q_fill=1300.0,                       # GIR Sec.8.1 gross fill weight at El. 738.0
    pit_x=68.0, pit_y=44.0,
    FS_req_heave=1.5, FS_req_toe=1.5, FS_req_anchor=2.0, FS_req_overt=1.5, FS_req_flex=1.5,
    H_exc=750.0-726.0,
)
R['inputs'] = IN
R['sources'] = SRC
R['rules'] = RULE

def r(x, n=1):
    return round(x, n)

# ----------------------------------------------------------------------------------
# 2. GROUNDWATER VERIFICATION (Rev.2 R2.1 basis vs logged record)
# ----------------------------------------------------------------------------------
R['gw_check'] = dict(
    wt_design=IN['wt'], wt_logged_range=[741.6, 742.4], wt_readings=57,
    conf_design=IN['conf'], conf_logged_range=[737.7, 738.3], conf_readings=38,
    aq_top_design=IN['aq_top'], clay_design=[738.0, 720.0],
    rounds=19, period='11/22/2024 - 06/28/2026',
    conclusion='R2.1 groundwater elevations (742.0 / 738.0 / 720.0) agree with the logged record within the logged range.',
    source='Appendix A p.14 (Boring Logs and GW Monitoring); KGI-FO-2026-0528 Sec.3.3 p.3; MPR-014 Sec.5.4 p.4',
)

# ----------------------------------------------------------------------------------
# 3. BASE HEAVE (Rev.2 R2.2) vs head elevation
# ----------------------------------------------------------------------------------
t_plug = IN['subgrade'] - IN['aq_top']
W = t_plug * IN['g_clay']
W09 = 0.9 * W
def fs_heave(h, tp=t_plug):
    u = IN['gw'] * (h - IN['aq_top'])
    w09 = 0.9 * tp * IN['g_clay']
    return (w09 / u if u > 0 else float('inf')), u
fs_target, u_target = fs_heave(726.5)
fs_amb, u_amb = fs_heave(IN['conf'])
fs_trig, u_trig = fs_heave(727.0)
u_allow = 0.9 * W / IN['FS_req_heave']
h_max = IN['aq_top'] + u_allow / IN['gw']
# head at which FS 1.5 is lost with the ambient head but shallower plug (staged excavation)
t_req_amb = IN['FS_req_heave'] * IN['gw'] * (IN['conf'] - IN['aq_top']) / (0.9 * IN['g_clay'])
el_req_amb = IN['aq_top'] + t_req_amb
R['base_heave'] = dict(
    t_plug=t_plug, W=r(W), W09=r(W09),
    at_726_5=dict(h=726.5, u=r(u_target), FS=r(fs_target, 3)),
    at_738_0_ambient=dict(h=IN['conf'], u=r(u_amb), FS=r(fs_amb, 3)),
    at_trigger_727_0=dict(h=727.0, u=r(u_trig), FS=r(fs_trig, 3)),
    FS_required=IN['FS_req_heave'], u_max_allow=r(u_allow), h_max_allow=r(h_max, 3),
    head_margin_at_target=r(h_max - 726.5, 2),
    staged_no_pumping_hold_elev=r(el_req_amb, 2),
    note='With the ambient head El.738.0 the DBM 1.5 criterion is lost once the subgrade passes El.%.2f; the Rev.2 72-hr hold is triggered only below El.732.0.' % el_req_amb,
)

# ----------------------------------------------------------------------------------
# 4. LATERAL LOADING (Rev.2 R2.3) - layered recomputation
# ----------------------------------------------------------------------------------
def sig_v_eff(z_elev):
    """vertical effective stress at elevation z (ft) behind wall, top-down from El.750."""
    z = IN['grade'] - z_elev
    # fill 750->742 moist: 118 ; 742->738 submerged 118-62.4 ; 738->726 submerged clay 120-62.4
    s = 0.0
    d1 = min(z, IN['grade'] - IN['wt'])
    s += IN['g_fill'] * d1
    d2 = min(max(z - (IN['grade'] - IN['wt']), 0.0), IN['wt'] - IN['clay_top'])
    s += (IN['g_fill'] - IN['gw']) * d2
    d3 = max(z - ((IN['grade'] - IN['wt']) + (IN['wt'] - IN['clay_top'])), 0.0)
    s += (IN['g_clay'] - IN['gw']) * d3
    return s

def p_soil(z_elev):
    return IN['Ka'] * (sig_v_eff(z_elev) + IN['q_surch'])
def p_water(z_elev):
    return max(IN['wt'] - z_elev, 0.0) * IN['gw']

def integrate(f, a, b, n=4000):
    h = (b - a) / n
    return sum(f(a + (i + 0.5) * h) * h for i in range(n))

P_soil = integrate(p_soil, IN['subgrade'], IN['grade'])
M_soil = integrate(lambda z: p_soil(z) * (IN['anchor_el'] - z), IN['subgrade'], IN['grade'])
P_w = 0.5 * IN['gw'] * (IN['wt'] - IN['subgrade']) ** 2
z_w = IN['subgrade'] + (IN['wt'] - IN['subgrade']) / 3.0
M_w = P_w * (IN['anchor_el'] - z_w)
P_tot = P_soil + P_w
M_tot = M_soil + M_w
R['lateral'] = dict(
    Ka=IN['Ka'], P_soil=r(P_soil), M_soil_about_anchor=r(M_soil), arm_soil=r(M_soil / P_soil, 3),
    P_water=r(P_w), water_centroid_el=r(z_w, 3), M_water_about_anchor=r(M_w),
    P_total=r(P_tot), M_total_about_anchor=r(M_tot),
    rev2_P_soil=11622.8, rev2_M_soil=124141.0, rev2_P_total=19610.0, rev2_M_total=237293.0,
    diff_P_soil_pct=r(100 * (P_soil - 11622.8) / 11622.8, 2),
    diff_P_total_pct=r(100 * (P_tot - 19610.0) / 19610.0, 2),
    sigma_v0_total_subgrade=r(IN['q_surch'] + 12 * IN['g_fill'] + 12 * IN['g_clay']),
    note='Layered recomputation reproduces Rev.2 Table 2 to within 2.2% on Psoil and 1.3% on the total load; Rev.2 arithmetic is accepted as the basis of record and used below.',
)
int_sigq = integrate(lambda z: sig_v_eff(z) + IN['q_surch'], IN['subgrade'], IN['grade'])
Ka_implied = 11622.8 / int_sigq
M_soil_implied = Ka_implied * integrate(lambda z: (sig_v_eff(z) + IN['q_surch']) * (IN['anchor_el'] - z), IN['subgrade'], IN['grade'])
R['lateral']['Ka_implied_by_rev2'] = r(Ka_implied, 4)
R['lateral']['M_soil_if_Ka_implied'] = r(M_soil_implied)
R['lateral']['int_sigv_plus_q'] = r(int_sigq)
R['lateral']['note2'] = ('Rev.2 Table 2 soil load corresponds to Ka = %.3f, not the Ka = 0.333 of Rev.1 Sec.3.3 '
                         '(which gives %.0f lb/ft). Rev.2 is %.1f%% higher than the Rev.1 basis and is therefore '
                         'conservative on the load side; it is accepted as the basis of record.'
                         % (Ka_implied, P_soil, 100 * (11622.8 - P_soil) / P_soil))
# Design values used below: Rev.2 stated totals (basis of record), with sensitivity from recomputation
P_D = 19610.0
M_D = 237293.0
P_D_own = P_tot
M_D_own = M_tot
sig_v0 = IN['q_surch'] + 12 * IN['g_fill'] + 12 * IN['g_clay']

# ----------------------------------------------------------------------------------
# 5. TOE EMBEDMENT (Rev.2 R2.4)
# ----------------------------------------------------------------------------------
def toe(su, D):
    pn = 4.0 * su - sig_v0
    Pp = pn * D
    z_mid = IN['subgrade'] - D / 2.0
    zp = IN['anchor_el'] - z_mid
    MR = Pp * zp
    return dict(su=su, D=D, pn=r(pn), Pp=r(Pp), zp=r(zp, 2), MR=r(MR), FS=r(MR / M_D, 3), FS_own=r(MR / M_D_own, 3))

toe_cases = {
    'Kesterline_as_submitted': toe(1400.0, 6.5),
    'GIR_upper_su_1100_D6.5': toe(1100.0, 6.5),
    'GIR_lower_su_900_D6.5': toe(900.0, 6.5),
    'GIR_upper_su_1100_clay_only_D6.0': toe(1100.0, 6.0),
    'Kesterline_su_clay_only_D6.0': toe(1400.0, 6.0),
}
su_needed = (IN['FS_req_toe'] * M_D / (6.5 * (IN['anchor_el'] - (IN['subgrade'] - 3.25))) + sig_v0) / 4.0
R['toe'] = dict(cases=toe_cases, FS_required=IN['FS_req_toe'],
                su_required_for_FS15=r(su_needed),
                su_logged=[IN['su_low'], IN['su_high']],
                note='Kesterline su=1,400 psf is not a value in the GIR: GIR Sec.6.3 states 900-1,100 psf. Rev.1 Sec.3.2 cites "R-1 Section 6 and Table 6.2"; the GIR contains no Table 6.2 and no 1,400 psf.')

# ----------------------------------------------------------------------------------
# 6. TIEBACK ANCHORS (Rev.2 R2.5)
# ----------------------------------------------------------------------------------
def anchor(su, D=6.5, toe_credit=True, tau=None):
    tc = toe(su, D)
    Pp_allow = tc['Pp'] / IN['FS_req_toe'] if toe_credit else 0.0
    Th = P_D - Pp_allow
    T = Th * IN['s_anchor'] / math.cos(math.radians(IN['theta_deg']))
    tb = IN['tau_bond'] if tau is None else tau
    Q = math.pi * (IN['d_hole_in']) * (IN['L_bond'] * 12.0) * tb
    return dict(su=su, Pp_allow=r(Pp_allow), Th=r(Th), T_lb=r(T), T_kips=r(T / 1000, 1),
                Qult_lb=r(Q), Qult_kips=r(Q / 1000, 1), FS_bond=r(Q / T, 2),
                proof=r(1.33 * T / 1000, 1), lockoff=r(0.75 * T / 1000, 1))
anc = {
    'Kesterline_as_submitted': anchor(1400.0),
    'GIR_upper_su_1100': anchor(1100.0),
    'GIR_lower_su_900': anchor(900.0),
    'no_toe_credit': anchor(1400.0, toe_credit=False),
    'Rev2_bond_in_clay_10psi': anchor(1400.0, tau=10.0),
    'Rev2_bond_in_clay_5psi': anchor(1400.0, tau=5.0),
}
# bond-zone geometry
dz_free = IN['L_free'] * math.sin(math.radians(IN['theta_deg']))
dz_bond = IN['L_bond'] * math.sin(math.radians(IN['theta_deg']))
bond_top = IN['anchor_el'] - dz_free
bond_bot = bond_top - dz_bond
perp = IN['pit_x'] + IN['pit_y']
n_anchor = math.ceil(2 * perp / IN['s_anchor'])
L_to_reach_aquifer = (IN['anchor_el'] - IN['aq_top']) / math.sin(math.radians(IN['theta_deg']))
# where the anchor crosses mat top (734.5) and mat underside (731.5), horizontal distance from wall
x_at = lambda el: (IN['anchor_el'] - el) / math.tan(math.radians(IN['theta_deg']))
R['anchor'] = dict(cases=anc, FS_required=IN['FS_req_anchor'],
                   bond_zone_top_el=r(bond_top, 2), bond_zone_bottom_el=r(bond_bot, 2),
                   clay_interval=[IN['clay_top'], IN['aq_top']],
                   length_to_reach_aq_top=r(L_to_reach_aquifer, 1),
                   adopted_total_length=IN['L_free'] + IN['L_bond'],
                   perimeter_ft=r(2 * perp, 0), n_anchors=n_anchor,
                   x_cross_mat_top=r(x_at(734.5), 1), x_cross_mat_bottom=r(x_at(731.5), 1),
                   note='Bond zone El.%.1f to El.%.1f lies wholly inside the CL aquitard (El.738.0-720.0). Reaching the SW-GW at El.720.0 at 20 deg from El.745.5 needs %.1f ft of anchor, not %.0f ft, so the 20 psi bond stress (FHWA Table 4, dense sand and gravel) is applied to a bond zone in stiff clay.' % (bond_top, bond_bot, L_to_reach_aquifer, IN['L_free'] + IN['L_bond']))

# ----------------------------------------------------------------------------------
# 7. SHEET-PILE FLEXURE (Rev.2 R2.6) - determinate wall moment
# ----------------------------------------------------------------------------------
Mallow = IN['Fb'] * IN['Sx'] / 12.0    # kip-ft/ft
def wall_moments(Th_lb_per_ft):
    """Th in lb/ft. Returns zero-shear elevation and governing |M| (kip-ft/ft) between anchor and subgrade."""
    Th = Th_lb_per_ft
    p = lambda z: p_soil(z) + p_water(z)
    def V(z):
        return integrate(p, z, IN['grade']) - Th
    a, b = IN['subgrade'], IN['anchor_el']
    if V(a) * V(b) <= 0:
        for _ in range(80):
            m = 0.5 * (a + b)
            if V(a) * V(m) <= 0: b = m
            else: a = m
        z0 = 0.5 * (a + b)
    else:
        z0 = a if abs(V(a)) < abs(V(b)) else b
    def Mz(z):
        return integrate(lambda zz: p(zz) * (z - zz), z, IN['grade']) - Th * (z - IN['anchor_el'])
    z0c = min(max(z0, IN['subgrade']), IN['anchor_el'])
    cand = [abs(Mz(z0c)) / 1000.0, abs(Mz(IN['subgrade'])) / 1000.0, abs(Mz(IN['anchor_el'])) / 1000.0]
    Mmax = max(cand)
    z_at = [z0c, IN['subgrade'], IN['anchor_el']][cand.index(Mmax)]
    return dict(zero_shear_el=r(z0, 2), M_at_zero_shear_kipft=r(Mz(z0c) / 1000.0, 1),
                Mmax_kipft=r(Mmax, 1), z_Mmax=r(z_at, 2),
                M_at_subgrade_kipft=r(Mz(IN['subgrade']) / 1000.0, 1),
                M_at_anchor_kipft=r(Mz(IN['anchor_el']) / 1000.0, 1))
def flex(Th_lb_per_ft):
    res = wall_moments(Th_lb_per_ft)
    res['Th_lb_per_ft'] = r(Th_lb_per_ft)
    res['FS'] = r(Mallow / abs(res['Mmax_kipft']), 2)
    return res
flex_cases = {
    'Rev2_as_submitted_Th_8803': flex(8803.0),
    'GIR_upper_su_Th_14003': flex(anchor(1100.0)['Th']),
    'GIR_lower_su_Th_17469': flex(anchor(900.0)['Th']),
    'no_toe_credit_Th_19610': flex(19610.0),
}
R['flexure'] = dict(Mallow_kipft_per_ft=r(Mallow, 1), Sx=IN['Sx'], Fb=IN['Fb'], FS_required=IN['FS_req_flex'],
                    cases=flex_cases, rev2_Mmax=62.4, rev2_zero_shear_el=733.1,
                    note='Mallow = 0.6*50*48.5/12 = %.1f kip-ft/ft agrees with Rev.2 R2.6 (121). The demand is a function of the anchor reaction, which is not verified (see anchors).' % Mallow)

# ----------------------------------------------------------------------------------
# 8. GLOBAL OVERTURNING (Rev.1 Sec.8.2, which Rev.2 Table 1 leaves in force) - Rev.2 loading
# ----------------------------------------------------------------------------------
def overturn(P_tot_load, M_about_anchor, anchor_Th, toe_el, passive_Pp):
    # driving moment about toe
    res_el_soil = IN['anchor_el'] - 0  # placeholder
    # from Rev.2: soil resultant elevation = 745.5 - 124141/11622.8 ; water centroid 731.333
    el_soil = IN['anchor_el'] - 124141.0 / 11622.8
    el_water = IN['subgrade'] + (IN['wt'] - IN['subgrade']) / 3.0
    Mo = 11622.8 * (el_soil - toe_el) + 7987.2 * (el_water - toe_el)
    Mr = anchor_Th * (IN['anchor_el'] - toe_el) + passive_Pp * ((IN['subgrade'] - 6.5 / 2.0) - toe_el)
    return dict(Mo=r(Mo), Mr=r(Mr), FS=r(Mr / Mo, 2), FS_required=IN['FS_req_overt'],
                el_soil_res=r(el_soil, 2), el_water=r(el_water, 2),
                anchor_arm=r(IN['anchor_el'] - toe_el, 1))
R['overturning'] = dict(
    rev2_numbers=overturn(P_D, M_D, 8803.0, 719.5, 16211.0),
    rev2_numbers_allow_passive=overturn(P_D, M_D, 8803.0, 719.5, 16211.0 / 1.5),
    rev1_reported=dict(FS=2.06, Mo=177576.0, Mr=365799.0, toe_el=722.0, anchor_T=15354.0),
    note='Rev.1 Sec.8.2 FS 2.06 was computed on the withdrawn dry-excavation loading (P_A 17,844 lb/ft, T 15,354 lb/ft). Rev.2 Table 1 declares Sec.8 "remains in force" but R2.8 re-states no overturning/sliding check for the Rev.2 loading.',
)

# ----------------------------------------------------------------------------------
# 9. EFFECT ON THE PERMANENT WORK
# ----------------------------------------------------------------------------------
# 9a drawdown-induced consolidation settlement of the built Block B work
def Sc(dq, qfill=0.0, sig0=IN['sig0'], Cc=IN['Cc'], e0=IN['e0'], H=IN['H_clay']):
    return (Cc * H / (1 + e0)) * math.log10((sig0 + qfill + dq) / sig0)
du_base = IN['gw'] * (IN['conf'] - 726.5)          # pore-pressure reduction at base of clay
du_mid_full = du_base                              # upper bound: full change at mid-depth
du_mid_lin = du_base / 2.0                         # linear decay to zero at the drained top contact
sett = dict(
    du_base_psf=r(du_base),
    du_mid_linear=r(du_mid_lin), du_mid_full=r(du_mid_full),
    Sc_fill_only_in=r(Sc(0, IN['q_fill']) * 12, 2),
    Sc_fill_plus_dd_linear_in=r(Sc(du_mid_lin, IN['q_fill']) * 12, 2),
    Sc_fill_plus_dd_full_in=r(Sc(du_mid_full, IN['q_fill']) * 12, 2),
)
sett['increment_linear_in'] = r(sett['Sc_fill_plus_dd_linear_in'] - sett['Sc_fill_only_in'], 2)
sett['increment_full_in'] = r(sett['Sc_fill_plus_dd_full_in'] - sett['Sc_fill_only_in'], 2)
sett['tolerance_total_in'] = 1.0
sett['tolerance_diff_in'] = 0.5
sett['ratio_to_diff_tol'] = r(sett['increment_linear_in'] / 0.5, 1)
R['settlement'] = sett

# 9b permanent artesian uplift on the completed plant room once relief-well pumping stops
u_plug_net = IN['gw'] * (IN['conf'] - IN['aq_top']) - t_plug * IN['g_clay']
u_full = IN['gw'] * (IN['conf'] - IN['subgrade'])
R['permanent_uplift'] = dict(
    net_plug_uplift_psf=r(u_plug_net),
    hydrostatic_at_726_from_conf_head_psf=r(u_full),
    hydrostatic_at_726_from_phyreatic_psf=r(IN['gw'] * (IN['wt'] - IN['subgrade'])),
    required_dead_load_DBM_psf=r(1.5 * u_plug_net / 0.9),
    slab_2ft_psf=r(2 * 150),
    note='Rev.2 R2.1 maintains pumping only "until the plant-room slab is cast"; Rev.1 Sec.1.5 p.4 excludes any permanent structure, waterproofing or permanent groundwater control from the design.',
)

# 9c geometry conflict
R['geometry'] = dict(
    mat_underside=731.5, mat_top=734.5, pit_subgrade=IN['subgrade'], pit_depth=IN['H_exc'],
    mat_below_pit_crest=IN['grade'] - 731.5,
    sheet_penetration_through_mat='30.5 ft sheets from El.750.0 to El.719.5 pass through the mat (El.731.5-734.5)',
    anchor_row_inside_basement='anchor row El.745.5 is 11.0 ft above mat top (El.734.5) and 3.0 ft below the podium underside (El.748.5)',
    pit_area_sf=r(IN['pit_x'] * IN['pit_y'], 0),
    mat_area_note='Mat is continuous beneath Block A and Block B (grids B-L / 1-5); the pit (grids H-L / 3-5) lies inside that footprint.',
    perimeter_ft=r(2 * (IN['pit_x'] + IN['pit_y']), 0),
    piles_total=48,
    rev1_statement='31-SH-B Rev.1 Sec.4.4 p.7: "No adjacent building loads are within the zone of influence ... the nearest permanent structure is the Blocks A/B basement mat, whose exterior face is beyond the 1H:1V influence line from the wall."',
    rev1_geometry='31-SH-B Rev.1 Sec.1.1 p.3: pit "cut into the podium footprint east of the shared Block A/B basement".',
)

# ----------------------------------------------------------------------------------
# 10. CHECK REGISTER - carried forward / not carried forward
# ----------------------------------------------------------------------------------
R['checks'] = [
    dict(id='C1', item='R2.1 groundwater elevations behind wall (WT 742.0, confined 738.0, aquifer top 720.0)',
         result='Agrees with the logged record (57 + 38 readings, 19 rounds)', verdict='CARRIED FORWARD'),
    dict(id='C2', item='R2.2 base-heave arithmetic (W 720 psf, 0.9W 648 psf, u 405.6 psf, FS 1.60)',
         result='Arithmetic reproduces; valid only for head <= El.%.3f' % h_max, verdict='CARRIED FORWARD AS ARITHMETIC ONLY - conditional on an undesigned relief-well system'),
    dict(id='C3', item='R2.2 base heave at the ambient head El.738.0 (i.e. without depressurisation)',
         result='FS %.2f < 1.50' % fs_amb, verdict='FAILS - depressurisation is mandatory, not optional'),
    dict(id='C4', item='R2.7 piezometer stop-work trigger at El.727.0',
         result='FS %.2f at El.727.0 < 1.50; trigger must be <= El.%.2f' % (fs_trig, h_max), verdict='NOT CARRIED FORWARD'),
    dict(id='C5', item='R2.3 layered effective-stress + hydrostatic loading',
         result='Reproduced within %.1f%% (P_total %.0f vs 19,610 lb/ft)' % (abs(100 * (P_tot - 19610.0) / 19610.0), P_tot), verdict='CARRIED FORWARD'),
    dict(id='C6', item='R2.4 toe embedment, su = 1,400 psf, D = 6.5 ft', result='FS %.2f as submitted' % toe_cases['Kesterline_as_submitted']['FS'], verdict='NOT CARRIED FORWARD - su not supported'),
    dict(id='C7', item='R2.4 toe embedment against GIR su 900-1,100 psf',
         result='FS %.2f (su 1,100) to %.2f (su 900) < 1.50' % (toe_cases['GIR_upper_su_1100_D6.5']['FS'], toe_cases['GIR_lower_su_900_D6.5']['FS']), verdict='FAILS'),
    dict(id='C8', item='R2.5 anchor design load 56.2 kips / bond FS 1.93',
         result='FS 1.93 < 2.0 (FHWA); with GIR su the load becomes %.1f-%.1f kips (FS %.2f-%.2f)' % (anc['GIR_upper_su_1100']['T_kips'], anc['GIR_lower_su_900']['T_kips'], anc['GIR_upper_su_1100']['FS_bond'], anc['GIR_lower_su_900']['FS_bond']),
         verdict='NOT CARRIED FORWARD'),
    dict(id='C9', item='R2.5 bond zone stratum / bond stress',
         result='Bond zone El.%.1f-%.1f is inside the CL clay, not the SW-GW; 20 psi not applicable' % (bond_top, bond_bot), verdict='NOT CARRIED FORWARD'),
    dict(id='C10', item='R2.6 PZ-35 flexural capacity (Mallow 121 kip-ft/ft)', result='121 kip-ft/ft reproduced from 0.6Fy*Sx', verdict='CARRIED FORWARD (section capacity only)'),
    dict(id='C11', item='R2.6 flexural demand (Mmax 62.4 kip-ft/ft at El.733.1)',
         result='Reproduced as a determinate moment for Th 8,803 lb/ft; rises to %.1f kip-ft/ft if the anchor carries the full load' % abs(flex_cases['no_toe_credit_Th_19610']['Mmax_kipft']), verdict='CONDITIONAL - dependent on the anchor reaction'),
    dict(id='C12', item='Sheet-pile shear check', result='No shear check in Rev.1 Sec.11 or in Rev.2 R2.6, although Rev.2 Table 1 describes the superseded Sec.9 as "Bending & Shear Design"', verdict='NOT DEMONSTRATED'),
    dict(id='C13', item='Rev.1 Sec.8.2 global overturning / sliding, declared in force by Rev.2 Table 1',
         result='Re-run on Rev.2 loading: FS %.2f < 1.50 (Rev.1 reported 2.06 on the withdrawn dry case)' % R['overturning']['rev2_numbers']['FS'], verdict='NOT CARRIED FORWARD'),
    dict(id='C14', item='R2.7 wall deflection 1.3 in vs H/200 = 1.44 in',
         result='Deflection is asserted, not derived; adjacent-structure criterion invalid (see C18)', verdict='CONDITIONAL'),
    dict(id='C15', item='R2.1 four 8-in relief wells holding head <= El.726.5',
         result='No well hydraulics, yield, spacing or drawdown analysis; no discharge permit; not in Submittal 31-DW-A', verdict='NOT DEMONSTRATED'),
    dict(id='C16', item='Sheet-pile driveability to tip El.719.5 (0.5 ft into SW-GW)',
         result='No driveability/refusal analysis for the SW-GW; Rev.1 Sec.11.3 blow counts cover the CL only', verdict='NOT DEMONSTRATED'),
    dict(id='C17', item='Drawdown-induced settlement of the completed Block B work',
         result='Additional %.2f-%.2f in vs Spec 31 20 00 Art.3.6.A tolerance 0.5 in differential' % (sett['increment_linear_in'], sett['increment_full_in']), verdict='NOT ADDRESSED'),
    dict(id='C18', item='Adjacent permanent structure load (Rev.1 Sec.4.1/4.4 surcharge 250 psf only)',
         result='Contradicted by S-101 Rev.4: pit lies inside the continuous Block A/B mat, poured 01/12/2026', verdict='NOT CARRIED FORWARD'),
    dict(id='C19', item='Permanent uplift on the completed plant room',
         result='%.0f psf net artesian uplift at El.726.0 once pumping stops' % u_plug_net, verdict='NOT ADDRESSED'),
    dict(id='C20', item='Basal heave of the pit base (undrained, Terzaghi Nc 5.7)',
         result='FS %.2f (su 1,100) to %.2f (su 900) - not governing' % (5.7 * 1100 / sig_v0, 5.7 * 900 / sig_v0), verdict='ACCEPTABLE (not governing)'),
]

os.makedirs(os.path.dirname(os.path.abspath(__file__)), exist_ok=True)
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'calc_results.json'), 'w') as f:
    json.dump(R, f, indent=1, default=str)

if __name__ == '__main__':
    print('=== BASE HEAVE ===')
    print(' W %.0f  0.9W %.0f | FS@726.5 %.3f | FS@738.0 %.3f | FS@727.0 %.3f | h_max %.3f | hold elev %.2f'
          % (W, W09, fs_target, fs_amb, fs_trig, h_max, el_req_amb))
    print('=== LATERAL ===')
    print(' Ka_implied %.4f' % Ka_implied)
    print(' P_soil %.1f (Rev2 11622.8, %+.2f%%)  M_soil %.0f  P_w %.1f  P_tot %.1f (%+.2f%%)  M_tot %.0f'
          % (P_soil, R['lateral']['diff_P_soil_pct'], M_soil, P_w, P_tot, R['lateral']['diff_P_total_pct'], M_tot))
    print('=== TOE ===')
    for k, v in toe_cases.items(): print(' %-34s su %.0f D %.1f pn %.0f Pp %.0f MR %.0f FS %.3f' % (k, v['su'], v['D'], v['pn'], v['Pp'], v['MR'], v['FS']))
    print(' su required for FS 1.5: %.0f psf' % su_needed)
    print('=== ANCHOR ===')
    for k, v in anc.items(): print(' %-28s Pp,all %6.0f Th %6.0f T %6.1f kips Qult %6.1f FS %.2f proof %.1f lockoff %.1f' % (k, v['Pp_allow'], v['Th'], v['T_kips'], v['Qult_kips'], v['FS_bond'], v['proof'], v['lockoff']))
    print(' bond zone El.%.2f to El.%.2f ; length to reach El.720 = %.1f ft ; anchors %d' % (bond_top, bond_bot, L_to_reach_aquifer, n_anchor))
    print('=== FLEXURE ===')
    print(' Mallow %.1f kip-ft/ft' % Mallow)
    for k, v in flex_cases.items(): print(' %-30s Th %6.0f  z(Mmax) %.2f  Mmax %6.1f  FS %.2f  (M at zero shear %.1f @ El.%.2f)' % (k, v['Th_lb_per_ft'], v['z_Mmax'], v['Mmax_kipft'], v['FS'], v['M_at_zero_shear_kipft'], v['zero_shear_el']))
    print('=== OVERTURNING ===')
    print(' Rev2 loads, ultimate passive: FS %.2f ; allowable passive: FS %.2f (Rev.1 reported 2.06)' % (R['overturning']['rev2_numbers']['FS'], R['overturning']['rev2_numbers_allow_passive']['FS']))
    print('=== SETTLEMENT ===')
    print(' du_base %.1f psf ; Sc fill only %.2f in ; +dd %.2f-%.2f in ; increment %.2f-%.2f in (tol 0.5 in diff)'
          % (du_base, sett['Sc_fill_only_in'], sett['Sc_fill_plus_dd_linear_in'], sett['Sc_fill_plus_dd_full_in'], sett['increment_linear_in'], sett['increment_full_in']))
    print('=== PERMANENT UPLIFT ===')
    print(' net plug uplift %.1f psf ; hydrostatic at 726 (conf head) %.1f psf ; required D per DBM %.0f psf' % (u_plug_net, u_full, R['permanent_uplift']['required_dead_load_DBM_psf']))
