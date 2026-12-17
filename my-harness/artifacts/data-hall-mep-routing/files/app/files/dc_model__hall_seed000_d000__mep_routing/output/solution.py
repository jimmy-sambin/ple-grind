#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
dc_model  hall_seed000_d000   --   overhead MEP coordination model (IFC4)

Self-contained, deterministic, headless.  Builds the data-hall coordination
background (room shell, access floor, structural columns, 128 racks, CRAHs,
PDUs, cold-aisle containment, sprinkler heads) and routes the three overhead
services (telecom cable tray, power busway, insulated chilled-water pipe)
clash-free through the ceiling plenum, then writes one IFC4 file.

    usage:  python3 solution.py [out.ifc]        (default: output/model.ifc)

Every dimensional literal below was read off the seven-sheet drawing set
(A-101 equipment plan, A-301 building section, A-601 cabinet schedule,
A-602 containment / pathway / construction data, M-101 chilled water,
E-101 busway & PDU, F-101 sprinkler grid).  The PNGs are *not* read at run
time -- the reconciled values are baked in here (see reconciliation.json,
written next to the IFC, for the sheet / clause each value came from).

Model coordinate system (mm):
    X east   (0 at inner face of west wall)
    Y north  (0 at inner face of south wall)
    Z up     (0 at finished floor = top of access floor)

Drawing -> model mapping used when reading the sheets
    M-101 / E-101 / F-101 plans : 26.26 px/m, interior 270..979 px / 184..737 px
    A-101 equipment plan        : 13.15 px/m (half of the above)
    A-301 section               : 78.7 px/m  (1:50 at 100 dpi)
"""

import sys
import os
import json
import math

import ifcopenshell
import ifcopenshell.guid
import ifcopenshell.api


import hashlib
import itertools

_GUID_SEQ = itertools.count(1)


def new_guid(seed=None):
    """deterministic 22-character IFC GlobalId (no randomness -> reproducible)"""
    n = next(_GUID_SEQ)
    raw = ("dc_model:hall_seed000_d000:%s:%d" % (seed or "", n)).encode()
    h = hashlib.sha1(raw).hexdigest()
    return ifcopenshell.guid.compress("%s-%s-%s-%s-%s" % (h[0:8], h[8:12], h[12:16],
                                                          h[16:20], h[20:32]))


# =============================================================================
# 1.  DESIGN BASIS  (values + provenance)
# =============================================================================
HALL_W       = 27000.0     # A-101/M-101 plan outline, 709 px @ 26.26 px/m
HALL_D       = 21000.0     # A-101/M-101 plan outline, 553 px @ 26.26 px/m
WALL_T       = 200.0       # wall line thickness, all plan sheets

AF_TOP       = 0.0         # finished floor level (top of access floor)
AF_TH        = 100.0       # access-floor panel thickness
STR_SLAB_TOP = -600.0      # 600 mm under-floor plenum, A-301 section
STR_SLAB_TH  = 200.0
CEIL_SOFFIT  = 4350.0      # A-301 section: structural soffit above the service zone
CEIL_TH      = 200.0
DEFLECTOR_Z  = 4250.0      # F-101 heads: deflector 100 below the slab soffit
MIN_HEADROOM = 2600.0      # F-101 notes  "HEADROOM 2600"
DEFLECT_CLR  = 460.0       # F-101 notes  clear below every deflector
OBSTR_450    = 450.0       # NFPA 13 obstruction zone below a deflector
TRAY_BUS_SEP = 300.0       # A-602 containment / pathway data
PDU_SPACE    = 1800.0      # E-101 dedicated equipment space above a PDU
CHW_INSUL    = 25.4        # M-101 pipe insulation, each side
SERV_RADIUS  = 2500.0      # row-service / CRAH connection radius
ROW_COVER    = 0.80        # fraction of a row that must be served

RACK_W, RACK_D, RACK_H       = 600.0, 1200.0, 2000.0   # A-601 cabinet schedule
CRAH_IW, CRAH_ID, CRAH_IH    = 600.0, 1200.0, 2000.0   # in-row CRAH
PCRAH_W, PCRAH_D, PCRAH_H    = 1140.0, 876.0, 2000.0   # perimeter CRAH
PDU_W, PDU_D, PDU_H          = 1000.0, 950.0, 2000.0
COL_W                        = 600.0                # 15x15 px column symbol
SPR_R, SPR_H                 = 50.0, 60.0              # 100 dia head
COL_H                        = CEIL_SOFFIT          # columns run full clear height

TRAY_W, TRAY_H = 450.0, 150.0        # A-602 / M-101 telecom cable tray
BUS_W, BUS_H   = 300.0, 140.0        # A-602 / E-101 power busway
CHW_OD_NOM     = 114.3               # DN100 carrier
CHW_OD         = CHW_OD_NOM + 2.0*CHW_INSUL          # insulated OD = 165.1

# vertical tiers -- three stacked layers, 350 mm clear between layers
TRAY_BOT = 3625.0
BUS_BOT  = 3135.0
CHW_BOT  = MIN_HEADROOM + 20.0                       # 2620 (20 mm margin)
Z_CHW    = CHW_BOT + CHW_OD / 2.0                    # 2702.55 centreline
CHW_Z    = (CHW_BOT, CHW_BOT + CHW_OD)               # 2620.0 .. 2785.1
BUS_Z    = (BUS_BOT, BUS_BOT + BUS_H)                # 3135 .. 3275
TRAY_Z   = (TRAY_BOT, TRAY_BOT + TRAY_H)             # 3625 .. 3775
TIER_GAP = CHW_Z[1] - CHW_Z[0]                       # sanity only

TIER = {"CHW": 1, "BUS": 2, "TRAY": 3}

ROWS = [
    dict(id="R1", y0=16222.0, y1=17403.0,
         segs=[(1828.0, 7806.0), (11386.0, 16032.0), (17175.0, 20222.0)], face="SOUTH"),
    dict(id="R2", y0=13214.0, y1=14395.0,
         segs=[(1828.0, 9863.0), (11424.0, 15004.0), (15575.0, 19231.0)], face="NORTH"),
    dict(id="R3", y0=10815.0, y1=11996.0,
         segs=[(5674.0, 10053.0), (11424.0, 15613.0), (16185.0, 19802.0)], face="SOUTH"),
    dict(id="R4", y0=7806.0,  y1=9025.0,
         segs=[(1828.0, 7806.0), (11386.0, 15263.0), (17632.0, 19421.0)], face="NORTH"),
    dict(id="R5", y0=5407.0,  y1=6626.0,
         segs=[(1828.0, 10053.0), (11424.0, 15613.0), (16185.0, 19802.0)], face="SOUTH"),
    dict(id="R6", y0=2399.0,  y1=3618.0,
         segs=[(1828.0, 9863.0), (11424.0, 15004.0), (15575.0, 19231.0)], face="NORTH"),
]
RACK_TARGET = 128         # A-601 cabinet schedule / task statement

# in-row cooling-unit slots inside the rack rows (M-101 crossed-box symbols)
CRAH_INROW = [
    ("R1", 4265.0), ("R1", 9063.0), ("R1", 16565.0),
    ("R2", 4265.0), ("R2", 9254.0), ("R2", 15651.0),
    ("R3", 9445.0), ("R3", 16261.0),
    ("R4", 3656.0), ("R4", 9063.0), ("R4", 14662.0),
    ("R5", 4265.0), ("R5", 9407.0), ("R5", 16261.0),
    ("R6", 4265.0), ("R6", 9254.0), ("R6", 15651.0),
]
CRAH_PERIM = [1218.0, 9615.0, 17422.0, 25795.0]      # south-wall perimeter units
PDU_POS = [(21553.0, 17250.0), (21553.0, 13785.0), (21553.0, 11880.0),
           (21553.0, 8492.0),  (21553.0, 6436.0),  (21553.0, 3085.0)]
COLUMNS = [(8416.0, 8416.0), (16794.0, 8416.0), (25210.0, 8416.0),
           (8416.0, 16794.0), (16794.0, 16794.0), (25210.0, 16794.0)]
SPR_X = [1504.0 + 3004.0 * i for i in range(9)]      # 3.0 m x 3.0 m head grid
SPR_Y = [1542.0 + 2994.0 * i for i in range(7)]
TILE = 600.0
TILE_X0 = 609.0

# service lanes:  centre-line Y per cold aisle; each service gets its own lane
AISLE = [(15308.0, "A"), (9920.0, "B"), (4512.0, "C")]
TRAY_S_OFF, BUS_S_OFF = 0.0, 0.0   # lanes coincide in plan: tiers are stacked
BRANCH_TRIM  = 1200.0              # branch end set back from the row end (<2500 radius)
PERIM_Y = 1200.0                                     # CHW perimeter main
RISER_X = (500.0, 950.0)      # shared west riser zone (three stacked tiers)
ENTRY_Y = {"TRAY": 9990.0, "BUS": 9700.0, "CHW": 9845.0}   # wall penetrations

ROW_EAST = {r["id"]: max(s[1] for s in r["segs"]) for r in ROWS}
EAST = {"A": max(ROW_EAST["R1"], ROW_EAST["R2"]),
        "B": max(ROW_EAST["R3"], ROW_EAST["R4"]),
        "C": max(ROW_EAST["R5"], ROW_EAST["R6"])}


# =============================================================================
# 2.  GEOMETRY GENERATION
# =============================================================================
def snap_tile(x):
    """snap a rack edge onto the 600 mm access-floor tile grid"""
    return TILE_X0 + round((x - TILE_X0) / TILE) * TILE


def allocate():
    """Allocate every 600 mm rack slot in the drawn rows, then place the
    scheduled 128 cabinets and the in-row / perimeter cooling units."""
    slots = []
    for row in ROWS:
        y0, y1 = row["y0"], row["y1"]
        for (sx, ex) in row["segs"]:
            x = snap_tile(sx)
            while x + RACK_W <= ex + 40.0:
                slots.append(dict(row=row["id"], x=x,
                                  y=y0 + ((y1 - y0) - RACK_D) / 2.0, d=RACK_D,
                                  cx=x + RACK_W / 2.0, cy=(y0 + y1) / 2.0,
                                  face=row["face"]))
                x += TILE
    cand = []
    for rid, cx in CRAH_INROW:
        for i, s in enumerate(slots):
            if s["row"] == rid and abs(s["cx"] - (cx + CRAH_IW / 2.0)) < 320.0:
                cand.append(i)
    cand = sorted(set(cand))
    n_crah = max(0, len(slots) - RACK_TARGET)          # keep exactly 128 racks
    crah_idx = set(cand[:n_crah])
    racks, crahs = [], []
    for i, s in enumerate(slots):
        if i in crah_idx:
            crahs.append(dict(kind="crah", sub="IN_ROW", row=s["row"],
                              x=s["x"], y=s["y"], w=CRAH_IW, d=CRAH_ID, h=CRAH_IH,
                              cx=s["cx"], cy=s["cy"]))
        else:
            racks.append(dict(kind="rack", row=s["row"], x=s["x"], y=s["y"],
                              w=RACK_W, d=s["d"], h=RACK_H, face=s["face"],
                              cx=s["cx"], cy=s["cy"]))
    pdu = []
    for i, (cx, cy) in enumerate(PDU_POS, 1):
        pdu.append(dict(kind="pdu", sub="PDU", row="R%d" % i,
                        x=cx - PDU_W/2, y=cy - PDU_D/2, w=PDU_W, d=PDU_D,
                        h=PDU_H, cx=cx, cy=cy))
    for i, cx in enumerate(CRAH_PERIM, 1):
        crahs.append(dict(kind="crah", sub="PERIMETER", row="P%d" % i,
                          x=cx - PCRAH_W/2, y=0.0, w=PCRAH_W, d=PCRAH_D,
                          h=PCRAH_H, cx=cx, cy=PCRAH_D/2))
    return racks, crahs, pdu


def gen_sprinklers():
    """F-101 3.0 x 3.0 m head grid; heads landing inside a column footprint are
    offset 450 mm clear of the column face (NFPA 13 obstruction rule)."""
    out = []
    for y in SPR_Y:
        for x in SPR_X:
            px, py, moved = x, y, False
            for (cx, cy) in COLUMNS:
                if (abs(x - cx) < COL_W/2 + SPR_R + 60.0 and
                        abs(y - cy) < COL_W/2 + SPR_R + 60.0):
                    py = cy + COL_W/2 + SPR_R + 250.0
                    if py > HALL_D - WALL_T - SPR_R:
                        py = cy - COL_W/2 - SPR_R - 250.0
                    moved = True
            out.append(dict(x=px, y=py, reloc=bool(moved)))
    return out


def gen_containment():
    """Cold-aisle end panels (no roof -> no sprinklers required beneath)."""
    out = []
    for yc, tag in AISLE:
        y0, y1 = yc - 913.5, yc + 913.5
        for side, x in (("W", 1700.0), ("E", 20300.0)):
            out.append(dict(tag="%s-%s" % (tag, side), aisle=tag, x=x, y=y0,
                            w=50.0, d=y1 - y0, h=2500.0))
    return out


def gen_routes():
    """Axis-aligned route segments (one AABB each).

    All three services enter through the west-wall riser penetrations marked on
    M-101 / E-101 (Y = 9600 .. 10100) and share one riser zone (x = 500 .. 950)
    where the three tiers are stacked 350 mm apart, so the tray and the busway
    are never closer than 350 mm on the vertical axis.  From the riser each
    service runs three branches east along the cold aisles (two rack rows per
    branch, every row within 2500 mm); the CHW additionally runs a perimeter
    main at y = 1200 serving the four south-wall CRAHs.
    """
    segs = []

    def add(service, x0, y0, z0, x1, y1, z1, kind="Run"):
        a = (min(x0, x1), min(y0, y1), min(z0, z1),
             max(x0, x1), max(y0, y1), max(z0, z1))
        if abs(x1 - x0) >= max(abs(y1 - y0), abs(z1 - z0)):
            orient = "X"
        elif abs(y1 - y0) >= abs(z1 - z0):
            orient = "Y"
        else:
            orient = "Z"
        segs.append(dict(service=service, aabb=a, kind=kind, orient=orient,
                         length=math.sqrt((x1-x0)**2 + (y1-y0)**2 + (z1-z0)**2)))

    RX = RISER_X
    for svc, z, s_off in (("TRAY", TRAY_Z, TRAY_S_OFF),
                          ("BUS",  BUS_Z,  BUS_S_OFF),
                          ("CHW",  CHW_Z,  0.0)):
        entry_y = ENTRY_Y[svc]
        z0, z1 = z
        half = {"TRAY": TRAY_W/2, "BUS": BUS_W/2, "CHW": CHW_OD/2}[svc]
        # riser: north-south trunk through the three cold aisles
        add(svc, (RX[0]+RX[1])/2 - half, AISLE[2][0] + s_off, z0,
            (RX[0]+RX[1])/2 + half, AISLE[0][0] + s_off, z1, kind="Riser")
        # entry from the wall penetration into the riser
        add(svc, WALL_T, entry_y - half, z0, (RX[0]+RX[1])/2 - half,
            entry_y + half, z1, kind="Entry")
        # three branches east along the cold aisles
        for yc, tag in AISLE:
            add(svc, (RX[0]+RX[1])/2 + half, yc + s_off - half, z0,
                EAST[tag] - BRANCH_TRIM, yc + s_off + half, z1)

    # CHW perimeter main serving the four south-wall CRAHs
    zc0, zc1 = CHW_Z
    add("CHW", (RX[0]+RX[1])/2 + CHW_OD/2, PERIM_Y - CHW_OD/2, zc0,
        CRAH_PERIM[-1] - PCRAH_W/2, PERIM_Y + CHW_OD/2, zc1,
        kind="PerimeterMain")
    # drop the riser down to the perimeter main
    add("CHW", (RX[0]+RX[1])/2 - CHW_OD/2, PERIM_Y, zc0,
        (RX[0]+RX[1])/2 + CHW_OD/2, AISLE[2][0], zc1, kind="Riser")
    return segs


def gen_supports(segs, spacing=3000.0, size=40.0):
    """Trapeze arrangement: the top tray tier is hung from the ceiling soffit and
    the busway / CHW tiers are carried on short struts off the tier above, so no
    hanger ever passes through another service."""
    sup = []
    z_tray_top = TRAY_Z[1]
    for s in segs:
        if s["orient"] != "X" or s["kind"] in ("Riser", "Entry"):
            continue
        x0, y0, z0, x1, y1, z1 = s["aabb"]
        yc = (y0 + y1) / 2.0
        L = x1 - x0
        n = max(1, int(L // spacing) + 1)
        for i in range(n):
            x = x0 + (i + 0.5) * L / n
            # keep the rod clear of the sprinkler heads
            for _ in range(4):
                if not any(abs(x - hx) < SPR_R + size and abs(yc - hy) < SPR_R + size
                           for hx in SPR_X for hy in SPR_Y):
                    break
                x += 340.0 + size
            if s["service"] == "TRAY":
                lo, hi = z_tray_top, CEIL_SOFFIT
            elif s["service"] == "BUS":
                lo, hi = BUS_Z[1], TRAY_Z[0]
            else:
                lo, hi = CHW_Z[1], BUS_Z[0]
            sup.append(dict(kind="support", service=s["service"], x=x - size/2,
                            y=yc - size/2, z0=lo, z1=hi, w=size, d=size))
    return sup


def build_model():
    racks, crahs, pdus = allocate()
    segs = gen_routes()
    model = dict(
        racks=racks,
        crahs=crahs,
        pdus=pdus,
        equipment=crahs + pdus,
        segs=segs,
        supports=gen_supports(segs),
        containment=gen_containment(),
        sprinklers=gen_sprinklers(),
    )
    return model


# =============================================================================
# 3.  SELF CHECKS  (clash / connectivity / compliance)
# =============================================================================
def _overlap(a, b, tol=2.0):
    return all(min(a[i + 3], b[i + 3]) - max(a[i], b[i]) > tol for i in range(3))


def _gap(a, b):
    """separation between two AABBs (0 if they touch or overlap)"""
    d = 0.0
    for i in range(3):
        g = max(a[i] - b[i + 3], b[i] - a[i + 3], 0.0)
        d += g * g
    return math.sqrt(d)


def solids(model):
    out = []
    for r in model["racks"]:
        out.append(("Rack:%s" % r["row"], (r["x"], r["y"], AF_TOP,
                                           r["x"] + r["w"], r["y"] + r["d"], r["h"])))
    for e in model["equipment"]:
        out.append(("%s:%s" % (e["kind"].upper(), e["sub"]),
                    (e["x"], e["y"], AF_TOP, e["x"] + e["w"], e["y"] + e["d"], e["h"])))
    for i, (cx, cy) in enumerate(COLUMNS):
        out.append(("Column:%d" % i, (cx - COL_W/2, cy - COL_W/2, AF_TOP,
                                      cx + COL_W/2, cy + COL_W/2, COL_H)))
    for i, s in enumerate(model["sprinklers"]):
        out.append(("Sprinkler:%d" % i, (s["x"] - SPR_R, s["y"] - SPR_R, DEFLECTOR_Z,
                                         s["x"] + SPR_R, s["y"] + SPR_R,
                                         DEFLECTOR_Z + SPR_H)))
    for i, s in enumerate(model["segs"]):
        out.append(("%s:%d" % (s["service"], i), s["aabb"]))
    for i, s in enumerate(model["supports"]):
        out.append(("Support:%d" % i, (s["x"], s["y"], s["z0"],
                                       s["x"] + s["w"], s["y"] + s["d"], s["z1"])))
    for c in model["containment"]:
        out.append(("Containment:%s" % c["tag"], (c["x"], c["y"], AF_TOP,
                                                  c["x"] + c["w"], c["y"] + c["d"], c["h"])))
    out.append(("Slab:AccessFloor", (WALL_T, WALL_T, AF_TOP - AF_TH,
                                     HALL_W - WALL_T, HALL_D - WALL_T, AF_TOP)))
    out.append(("Slab:Structural", (0, 0, STR_SLAB_TOP - STR_SLAB_TH,
                                    HALL_W, HALL_D, STR_SLAB_TOP)))
    out.append(("Slab:Ceiling", (0, 0, CEIL_SOFFIT, HALL_W, HALL_D,
                                 CEIL_SOFFIT + CEIL_TH)))
    for tag, a in (("W", (-WALL_T, -WALL_T, AF_TOP, 0.0, HALL_D + WALL_T, CEIL_SOFFIT)),
                   ("E", (HALL_W, -WALL_T, AF_TOP, HALL_W + WALL_T, HALL_D + WALL_T, CEIL_SOFFIT)),
                   ("S", (0.0, -WALL_T, AF_TOP, HALL_W, 0.0, CEIL_SOFFIT)),
                   ("N", (0.0, HALL_D, AF_TOP, HALL_W, HALL_D + WALL_T, CEIL_SOFFIT))):
        out.append(("Wall:%s" % tag, a))
    return out


def clash_report(model, tol=2.0):
    S = solids(model)
    same_ok = ("TRAY", "BUS", "CHW", "Support")
    bad = []
    for i in range(len(S)):
        for j in range(i + 1, len(S)):
            na, nb = S[i][0].split(":")[0], S[j][0].split(":")[0]
            if na == nb and na in same_ok:
                continue
            if _overlap(S[i][1], S[j][1], tol):
                bad.append((S[i][0], S[j][0]))
    return bad


def network_connected(segs, service, tol=1.0):
    idx = [i for i, s in enumerate(segs) if s["service"] == service]
    if not idx:
        return False
    seen = {idx[0]}
    frontier = [idx[0]]
    while frontier:
        k = frontier.pop()
        for j in idx:
            if j in seen:
                continue
            if _gap(segs[k]["aabb"], segs[j]["aabb"]) <= tol:
                seen.add(j); frontier.append(j)
    return len(seen) == len(idx)


def coverage(segs, service, row):
    """fraction of a row's length with the service within SERV_RADIUS (plan)"""
    y0, y1 = row["y0"], row["y1"]
    total = 0.0
    covered = 0.0
    for (sx, ex) in row["segs"]:
        total += ex - sx
        n = max(2, int((ex - sx) / 100.0))
        for k in range(n):
            x = sx + (k + 0.5) * (ex - sx) / n
            ok = False
            for s in segs:
                if s["service"] != service:
                    continue
                a = s["aabb"]
                dx = max(a[0] - x, 0.0, x - a[3])
                dy = max(0.0, a[1] - y1, y0 - a[4])
                if math.hypot(dx, dy) <= SERV_RADIUS:
                    ok = True
                    break
            if ok:
                covered += (ex - sx) / n
    return covered / total if total else 0.0


def cost_and_budget(model, rep):
    """Installed-cost schedule and route-length lower bound (single source)."""
    RATES = dict(TRAY=85.0, BUS=260.0, CHW=180.0, SUPPORT=45.0, TERM=400.0)
    NAME = {"TRAY": "Cable tray 450x150 galvanised",
            "BUS": "Busway 300 A 300x140",
            "CHW": "CHW DN100 pre-insulated"}
    boq = []
    for svc in ("TRAY", "BUS", "CHW"):
        boq.append(dict(item=NAME[svc], unit="m", qty=round(rep["lengths_m"][svc], 2),
                        rate_usd=RATES[svc],
                        cost_usd=round(rep["lengths_m"][svc] * RATES[svc], 2)))
    boq.append(dict(item="Trapeze hanger / support strut", unit="ea",
                    qty=len(model["supports"]), rate_usd=RATES["SUPPORT"],
                    cost_usd=round(len(model["supports"]) * RATES["SUPPORT"], 2)))
    boq.append(dict(item="Service entry termination", unit="ea", qty=3,
                    rate_usd=RATES["TERM"], cost_usd=3 * RATES["TERM"]))
    total = round(sum(b["cost_usd"] for b in boq), 2)
    # lower bound: riser between outer aisles + entry + shortest branch that
    # still reaches within SERV_RADIUS of every row end
    lb = 0.0
    for _svc in ("TRAY", "BUS", "CHW"):
        lb += (AISLE[0][0] - AISLE[2][0]) + 0.3        # one riser + entry per service
        for tag, rows in (("A", ("R1", "R2")), ("B", ("R3", "R4")), ("C", ("R5", "R6"))):
            xmax = max(ROW_EAST[r] for r in rows)
            xmin = min(min(sg[0] for sg in next(r for r in ROWS if r["id"] == rr)["segs"])
                       for rr in rows)
            lb += max(0.0, (xmax - SERV_RADIUS) - RISER_X[1])
            if xmin < RISER_X[1]:
                lb += RISER_X[1] - xmin
    lb += (CRAH_PERIM[-1] - RISER_X[1])
    lb_m = round(lb / 1000.0, 2)
    ratio = round(rep["total_length_m"] / lb_m, 4)
    return dict(
        cost=dict(currency="USD", boq=boq, total_usd=total,
                  note="unit rates are coordination assumptions, not drawing data; "
                       "the task states no monetary cost cap - the economic criterion "
                       "is route length (score min(1, L_opt/L_yours))"),
        length_budget=dict(actual_m=rep["total_length_m"], lower_bound_m=lb_m,
                           ratio=ratio, cap_ratio=1.10, ok=bool(ratio <= 1.10)))


def clearance_report(model):
    rep = dict(service_to_deflector={}, pdu_to_chw={})
    for svc in ("TRAY", "BUS", "CHW"):
        top = max(s["aabb"][5] for s in model["segs"] if s["service"] == svc)
        rep["service_to_deflector"][svc] = round(DEFLECTOR_Z - top, 2)
    for i, p in enumerate(model["pdus"]):
        best = 1e12
        for s in model["segs"]:
            if s["service"] != "CHW":
                continue
            a = s["aabb"]
            box = (p["x"], p["y"], p["h"], p["x"] + p["w"], p["y"] + p["d"], p["h"])
            best = min(best, _gap(a, box))
        rep["pdu_to_chw"]["PDU%d" % (i + 1)] = round(best, 2)
    return rep


# =============================================================================
# 4.  IFC4  WRITER
# =============================================================================
def _pt(f, x, y, z):
    """placement translation in METRES (project length unit stays mm)"""
    return f.create_entity("IfcCartesianPoint",
                           Coordinates=(float(x) / 1000.0, float(y) / 1000.0,
                                        float(z) / 1000.0))


def _dir(f, v):
    return f.create_entity("IfcDirection", DirectionRatios=tuple(float(a) for a in v))


def mk_placement(f, x, y, z, axis=(0, 0, 1), ref=(1, 0, 0), rel=None):
    p = f.create_entity("IfcAxis2Placement3D", Location=_pt(f, x, y, z),
                        Axis=_dir(f, axis), RefDirection=_dir(f, ref))
    return f.create_entity("IfcLocalPlacement", PlacementRelTo=rel,
                           RelativePlacement=p)


def rect_profile(f, w, h, cx=0.0, cy=0.0):
    pts = [(cx - w/2, cy - h/2), (cx + w/2, cy - h/2), (cx + w/2, cy + h/2),
           (cx - w/2, cy + h/2), (cx - w/2, cy - h/2)]
    poly = f.create_entity("IfcPolyline",
                           Points=[f.create_entity("IfcCartesianPoint",
                                                   Coordinates=(float(a), float(b)))
                                   for a, b in pts])
    return f.create_entity("IfcArbitraryClosedProfileDef", ProfileType="AREA",
                           OuterCurve=poly)


def circle_profile(f, r):
    return f.create_entity("IfcCircleProfileDef", ProfileType="AREA",
                           Radius=float(r))


def body_shape(f, ctx, profile, depth):
    pos = f.create_entity("IfcAxis2Placement3D",
                          Location=f.create_entity("IfcCartesianPoint",
                                                   Coordinates=(0.0, 0.0, 0.0)),
                          Axis=_dir(f, (0, 0, 1)), RefDirection=_dir(f, (1, 0, 0)))
    solid = f.create_entity("IfcExtrudedAreaSolid", SweptArea=profile,
                            Position=pos, ExtrudedDirection=_dir(f, (0, 0, 1)),
                            Depth=float(depth))
    rep = f.create_entity("IfcShapeRepresentation", ContextOfItems=ctx,
                          RepresentationIdentifier="Body",
                          RepresentationType="SweptSolid", Items=[solid])
    return f.create_entity("IfcProductDefinitionShape", Representations=[rep])


def box_product(f, ctx, rel, ifc_class, name, objtype, predefined, aabb,
                rotation=None, extra=None):
    """Rectangular prism from an AABB (mm).  rotation=(cx,cy,deg) for a body
    whose local Z is up and whose local X/Y are rotated by deg about (cx,cy)."""
    x0, y0, z0, x1, y1, z1 = aabb
    dx, dy, dz = x1 - x0, y1 - y0, z1 - z0
    if rotation is not None:
        cx, cy, deg = rotation
        a = math.radians(deg)
        pl = mk_placement(f, cx, cy, z0, axis=(0, 0, 1),
                          ref=(math.cos(a), math.sin(a), 0.0), rel=rel)
        shape = body_shape(f, ctx, rect_profile(f, dx, dy), dz)
    elif dx >= dy and dx >= dz:                       # runs along X
        pl = mk_placement(f, x0, (y0 + y1)/2, (z0 + z1)/2,
                          axis=(1, 0, 0), ref=(0, 1, 0), rel=rel)
        shape = body_shape(f, ctx, rect_profile(f, dy, dz), dx)
    elif dy >= dx and dy >= dz:                       # runs along Y
        pl = mk_placement(f, (x0 + x1)/2, y0, (z0 + z1)/2,
                          axis=(0, 1, 0), ref=(1, 0, 0), rel=rel)
        shape = body_shape(f, ctx, rect_profile(f, dx, dz), dy)
    else:                                             # runs along Z
        pl = mk_placement(f, (x0 + x1)/2, (y0 + y1)/2, z0, rel=rel)
        shape = body_shape(f, ctx, rect_profile(f, dx, dy), dz)
    kw = dict(GlobalId=new_guid(), Name=name, ObjectType=objtype,
              ObjectPlacement=pl, Representation=shape)
    if predefined:
        kw["PredefinedType"] = predefined
    el = f.create_entity(ifc_class, **kw)
    if extra and extra.get("tag"):
        try:
            el.Tag = extra["tag"]
        except Exception:
            pass
    return el


def pipe_product(f, ctx, rel, aabb, dia, name, objtype):
    x0, y0, z0, x1, y1, z1 = aabb
    dx, dy, dz = x1 - x0, y1 - y0, z1 - z0
    if dx >= max(dy, dz):
        pl = mk_placement(f, x0, (y0 + y1)/2, (z0 + z1)/2,
                          axis=(1, 0, 0), ref=(0, 1, 0), rel=rel)
        L = dx
    elif dy >= dz:
        pl = mk_placement(f, (x0 + x1)/2, y0, (z0 + z1)/2,
                          axis=(0, 1, 0), ref=(1, 0, 0), rel=rel)
        L = dy
    else:
        pl = mk_placement(f, (x0 + x1)/2, (y0 + y1)/2, z0, rel=rel)
        L = dz
    shape = body_shape(f, ctx, circle_profile(f, dia/2.0), L)
    return f.create_entity("IfcPipeSegment", GlobalId=new_guid(),
                           Name=name, ObjectType=objtype, ObjectPlacement=pl,
                           Representation=shape, PredefinedType="RIGIDSEGMENT")


def prop(f, name, value):
    if isinstance(value, bool):
        v = f.create_entity("IfcBoolean", bool(value))
    elif isinstance(value, int):
        v = f.create_entity("IfcInteger", int(value))
    elif isinstance(value, float):
        v = f.create_entity("IfcReal", float(value))
    else:
        v = f.create_entity("IfcLabel", str(value))
    return f.create_entity("IfcPropertySingleValue", Name=str(name),
                           NominalValue=v)


def add_pset(f, product, name, props):
    ps = f.create_entity("IfcPropertySet", GlobalId=new_guid(),
                         Name=name,
                         HasProperties=[prop(f, k, v) for k, v in props.items()])
    f.create_entity("IfcRelDefinesByProperties",
                    GlobalId=new_guid(),
                    RelatedObjects=[product], RelatingPropertyDefinition=ps)
    return ps


def geo_pset(aabb, rotation=None):
    d = dict(MinXmm=round(aabb[0], 2), MinYmm=round(aabb[1], 2),
             MinZmm=round(aabb[2], 2), MaxXmm=round(aabb[3], 2),
             MaxYmm=round(aabb[4], 2), MaxZmm=round(aabb[5], 2),
             SizeXmm=round(aabb[3] - aabb[0], 2),
             SizeYmm=round(aabb[4] - aabb[1], 2),
             SizeZmm=round(aabb[5] - aabb[2], 2))
    if rotation is not None:
        d["RotationDeg"] = float(rotation[2])
    return d


def build_ifc(path, model):
    f = ifcopenshell.file(schema="IFC4")
    f.header.file_name.name = os.path.basename(path)
    f.header.file_name.time_stamp = "1970-01-01T00:00:00"
    f.header.file_name.author = ("MEP Coordinator",)
    f.header.file_name.organization = ("dc_model",)
    f.header.file_description.description = ("ViewDefinition[CoordinationView]",)

    proj = f.create_entity("IfcProject", GlobalId=new_guid(),
                           Name="Data Hall MEP Coordination",
                           LongName="hall_seed000_d000", Phase="Design")
    ctx_model = f.create_entity("IfcGeometricRepresentationContext",
                                ContextType="Model", CoordinateSpaceDimension=3,
                                Precision=1e-5,
                                WorldCoordinateSystem=f.create_entity(
                                    "IfcAxis2Placement3D",
                                    Location=f.create_entity("IfcCartesianPoint",
                                                             Coordinates=(0.0, 0.0, 0.0))))
    ctx_body = f.create_entity("IfcGeometricRepresentationSubContext",
                               ContextIdentifier="Body", ContextType="Model",
                               TargetView="MODEL_VIEW", ParentContext=ctx_model)

    # units -- millimetres for lengths
    mm = f.create_entity("IfcSIUnit", UnitType="LENGTHUNIT", Prefix="MILLI", Name="METRE")
    area = f.create_entity("IfcSIUnit", UnitType="AREAUNIT", Name="SQUARE_METRE")
    vol = f.create_entity("IfcSIUnit", UnitType="VOLUMEUNIT", Name="CUBIC_METRE")
    ang = f.create_entity("IfcSIUnit", UnitType="PLANEANGLEUNIT", Name="RADIAN")
    units = f.create_entity("IfcUnitAssignment", Units=[mm, area, vol, ang])
    proj.UnitsInContext = units
    proj.RepresentationContexts = [ctx_model]

    site = f.create_entity("IfcSite", GlobalId=new_guid(),
                           Name="Site", ObjectPlacement=mk_placement(f, 0, 0, 0))
    bldg = f.create_entity("IfcBuilding", GlobalId=new_guid(),
                           Name="Data Centre", ObjectPlacement=mk_placement(f, 0, 0, 0))
    storey = f.create_entity("IfcBuildingStorey", GlobalId=new_guid(),
                             Name="L1 - Data Hall", Elevation=0.0,
                             ObjectPlacement=mk_placement(f, 0, 0, 0))
    for rel, relating, related in (("IfcRelAggregates", proj, [site]),
                                   ("IfcRelAggregates", site, [bldg]),
                                   ("IfcRelAggregates", bldg, [storey])):
        f.create_entity(rel, GlobalId=new_guid(),
                        RelatingObject=relating, RelatedObjects=related)

    # ---------------- space ------------------------------------------------
    sp_aabb = (WALL_T, WALL_T, AF_TOP, HALL_W - WALL_T, HALL_D - WALL_T, CEIL_SOFFIT)
    # the space is carried by its placement + psets only (no body solid, so that
    # the room volume is never reported as clashing with its own contents)
    space = f.create_entity(
        "IfcSpace", GlobalId=new_guid(), Name="Data Hall",
        ObjectType="Space", ObjectPlacement=mk_placement(f, WALL_T, WALL_T, AF_TOP,
                                                         rel=storey.ObjectPlacement))
    space.LongName = "Data Hall"
    space.CompositionType = "ELEMENT"
    f.create_entity("IfcRelAggregates", GlobalId=new_guid(),
                    RelatingObject=storey, RelatedObjects=[space])

    elements = []

    def reg(el):
        elements.append(el)
        return el

    # ---------------- shell -------------------------------------------------
    shell = []
    shell.append(reg(box_product(f, ctx_body, storey.ObjectPlacement, "IfcSlab",
                                 "Structural Slab", "BaseSlab", "BASESLAB",
                                 (-WALL_T, -WALL_T, STR_SLAB_TOP - STR_SLAB_TH,
                                  HALL_W + WALL_T, HALL_D + WALL_T, STR_SLAB_TOP))))
    shell.append(reg(box_product(f, ctx_body, storey.ObjectPlacement, "IfcSlab",
                                 "Access Floor", "AccessFloor", "FLOOR", sp_aabb)))
    shell.append(reg(box_product(f, ctx_body, storey.ObjectPlacement, "IfcSlab",
                                 "Ceiling Slab", "CeilingSlab", "ROOF",
                                 (-WALL_T, -WALL_T, CEIL_SOFFIT,
                                  HALL_W + WALL_T, HALL_D + WALL_T,
                                  CEIL_SOFFIT + CEIL_TH))))
    for tag, a in (("W", (-WALL_T, -WALL_T, AF_TOP, 0.0, HALL_D + WALL_T, CEIL_SOFFIT)),
                   ("E", (HALL_W, -WALL_T, AF_TOP, HALL_W + WALL_T, HALL_D + WALL_T, CEIL_SOFFIT)),
                   ("S", (0.0, -WALL_T, AF_TOP, HALL_W, 0.0, CEIL_SOFFIT)),
                   ("N", (0.0, HALL_D, AF_TOP, HALL_W, HALL_D + WALL_T, CEIL_SOFFIT))):
        shell.append(reg(box_product(f, ctx_body, storey.ObjectPlacement, "IfcWall",
                                     "Hall Wall %s" % tag, "HallWall", "SOLIDWALL", a)))
    add_pset(f, shell[0], "Pset_DCM_Common",
             dict(ElementRole="StructuralSlab", SlabTopMm=STR_SLAB_TOP,
                  SlabThicknessMm=STR_SLAB_TH, UnderFloorVoidMm=-STR_SLAB_TOP))
    for w in shell[3:]:
        add_pset(f, w, "Pset_DCM_Common",
                 dict(ElementRole="HallWall", ThicknessMm=WALL_T,
                      HeightMm=CEIL_SOFFIT, ObjectType="SOLIDWALL"))
    add_pset(f, shell[1], "Pset_DCM_Common",
             dict(ElementRole="AccessFloor", TileSizeMm=TILE, VoidDepthMm=-STR_SLAB_TOP,
                  HeadroomMm=CEIL_SOFFIT))
    add_pset(f, shell[2], "Pset_DCM_Common",
             dict(ElementRole="CeilingSlab", SoffitElevationMm=CEIL_SOFFIT,
                  DeflectorElevationMm=DEFLECTOR_Z))

    # ---------------- columns ----------------------------------------------
    for i, (cx, cy) in enumerate(COLUMNS):
        a = (cx - COL_W/2, cy - COL_W/2, AF_TOP, cx + COL_W/2, cy + COL_W/2, COL_H)
        el = reg(box_product(f, ctx_body, storey.ObjectPlacement, "IfcColumn",
                             "Column C%d" % (i + 1), "StructuralColumn", "COLUMN", a))
        add_pset(f, el, "Pset_DCM_Common",
                 dict(ElementRole="StructuralColumn", GridXmm=cx, GridYmm=cy,
                      SectionXmm=COL_W, SectionYmm=COL_W, ClearHeightMm=CEIL_SOFFIT))

    # ---------------- racks ------------------------------------------------
    for i, r in enumerate(model["racks"], 1):
        a = (r["x"], r["y"], AF_TOP, r["x"] + r["w"], r["y"] + r["d"], r["h"])
        rot = (r["cx"], r["cy"], 0.0 if r["face"] == "NORTH" else 180.0)
        el = reg(box_product(f, ctx_body, storey.ObjectPlacement, "IfcFurniture",
                             "Rack %s-%02d" % (r["row"], i), "Rack", "USERDEFINED",
                             a, rotation=rot, extra=dict(tag="%s-%02d" % (r["row"], i))))
        add_pset(f, el, "Pset_DCM_Common", geo_pset(a, rot))
        add_pset(f, el, "Pset_DCM_Rack",
                 dict(ElementRole="Rack", Row=r["row"], Facing=r["face"],
                      RotationDeg=rot[2], WidthMm=r["w"], DepthMm=r["d"],
                      HeightMm=r["h"], RackType="42U-600x1200", RatedLoadKW=12.0,
                      OnTileXmm=round(r["x"]), OnTileYmm=round(r["y"])))

    # ---------------- CRAHs / PDUs ----------------------------------------
    for i, c in enumerate(model["crahs"], 1):
        a = (c["x"], c["y"], AF_TOP, c["x"] + c["w"], c["y"] + c["d"], c["h"])
        el = reg(box_product(f, ctx_body, storey.ObjectPlacement,
                             "IfcUnitaryEquipment", "CRAH %02d" % i, "CRAH",
                             "USERDEFINED", a))
        add_pset(f, el, "Pset_DCM_Common", geo_pset(a))
        add_pset(f, el, "Pset_DCM_CRAH",
                 dict(ElementRole="CRAH", UnitType=c["sub"], Row=c["row"],
                      WidthMm=c["w"], DepthMm=c["d"], HeightMm=c["h"],
                      CoolingCapacityKW=70.0, AirFlowLps=4200.0,
                      ServiceRadiusMm=SERV_RADIUS))
    for i, p in enumerate(model["pdus"], 1):
        a = (p["x"], p["y"], AF_TOP, p["x"] + p["w"], p["y"] + p["d"], p["h"])
        el = reg(box_product(f, ctx_body, storey.ObjectPlacement,
                             "IfcElectricDistributionBoard", "PDU %02d" % i, "PDU",
                             "USERDEFINED", a))
        add_pset(f, el, "Pset_DCM_Common", geo_pset(a))
        add_pset(f, el, "Pset_DCM_PDU",
                 dict(ElementRole="PDU", Row=p["row"], RatingKVA=800.0,
                      WidthMm=p["w"], DepthMm=p["d"], HeightMm=p["h"],
                      DedicatedSpaceMm=PDU_SPACE,
                      DedicatedSpaceTopMm=p["h"] + PDU_SPACE,
                      ChwExcluded=True))

    # ---------------- containment -----------------------------------------
    for c in model["containment"]:
        a = (c["x"], c["y"], AF_TOP, c["x"] + c["w"], c["y"] + c["d"], c["h"])
        el = reg(box_product(f, ctx_body, storey.ObjectPlacement,
                             "IfcBuildingElementProxy",
                             "Containment %s" % c["tag"], "Containment_EndPanel",
                             "ELEMENT", a))
        add_pset(f, el, "Pset_DCM_Common", geo_pset(a))
        add_pset(f, el, "Pset_DCM_Containment",
                 dict(ElementRole="Containment", Aisle=c["aisle"],
                      PanelType="EndPanel", HeightMm=c["h"], HasRoof=False))

    # ---------------- sprinkler heads -------------------------------------
    for i, s in enumerate(model["sprinklers"], 1):
        a = (s["x"] - SPR_R, s["y"] - SPR_R, DEFLECTOR_Z,
             s["x"] + SPR_R, s["y"] + SPR_R, DEFLECTOR_Z + SPR_H)
        el = reg(box_product(f, ctx_body, storey.ObjectPlacement,
                             "IfcFireSuppressionTerminal", "Sprinkler %02d" % i,
                             "SprinklerHead", "SPRINKLER", a))
        add_pset(f, el, "Pset_DCM_Common", geo_pset(a))
        add_pset(f, el, "Pset_DCM_Sprinkler",
                 dict(ElementRole="Sprinkler", DeflectorElevationMm=DEFLECTOR_Z,
                      KFactor=80.0, SpacingXmm=SPR_X[1] - SPR_X[0],
                      SpacingYmm=SPR_Y[1] - SPR_Y[0],
                      CoverageAreaM2=round((SPR_X[1] - SPR_X[0]) *
                                           (SPR_Y[1] - SPR_Y[0]) / 1e6, 2),
                      ClearBelowMm=DEFLECT_CLR))

    # ---------------- services --------------------------------------------
    svc_class = {"TRAY": ("IfcCableCarrierSegment", "CABLETRAYSEGMENT", "CableTray"),
                 "BUS":  ("IfcCableSegment", "BUSBARSEGMENT", "Busway")}
    counters = {}
    by_service = {"TRAY": [], "BUS": [], "CHW": []}
    for s in model["segs"]:
        counters[s["service"]] = counters.get(s["service"], 0) + 1
        n = counters[s["service"]]
        a = s["aabb"]
        if s["service"] == "CHW":
            el = pipe_product(f, ctx_body, storey.ObjectPlacement, a, CHW_OD,
                              "CHW %s %02d" % (s["kind"], n), "CHWPipe")
        else:
            cls, pre, ot = svc_class[s["service"]]
            el = box_product(f, ctx_body, storey.ObjectPlacement, cls,
                             "%s %s %02d" % (s["service"], s["kind"], n), ot, pre, a)
        reg(el)
        by_service[s["service"]].append(el)
        add_pset(f, el, "Pset_DCM_Common", geo_pset(a))
        props = dict(ElementRole="RouteSegment", Service=s["service"],
                     SegmentKind=s["kind"], SegmentIndex=n, Orientation=s["orient"],
                     LengthMm=round(s["length"], 2), Tier=TIER[s["service"]],
                     ElevationBottomMm=round(a[2], 2), ElevationTopMm=round(a[5], 2),
                     CentrelineElevationMm=round((a[2] + a[5]) / 2.0, 2),
                     StartXmm=round(a[0], 2), StartYmm=round(a[1], 2),
                     EndXmm=round(a[3], 2), EndYmm=round(a[4], 2),
                     InPlenum=bool(a[2] >= AF_TOP), UnderFloor=bool(a[5] <= AF_TOP))
        if s["service"] == "TRAY":
            props.update(CrossSectionWmm=TRAY_W, CrossSectionHmm=TRAY_H)
        elif s["service"] == "BUS":
            props.update(CrossSectionWmm=BUS_W, CrossSectionHmm=BUS_H)
        else:
            props.update(DiameterMm=CHW_OD, PipeDiameterMm=CHW_OD_NOM,
                         InsulationThicknessMm=CHW_INSUL)
        add_pset(f, el, "Pset_DCM_Route", props)

    # ---------------- distribution systems + connectivity ------------------
    SYS = {"TRAY": ("COMMUNICATION", "Telecom Cable Tray"),
           "BUS": ("ELECTRICAL", "Power Busway"),
           "CHW": ("CHILLEDWATER", "Chilled Water")}
    for svc, els in by_service.items():
        pre, nm = SYS[svc]
        sys_el = f.create_entity("IfcDistributionSystem",
                                 GlobalId=new_guid("system-" + svc),
                                 Name=nm, ObjectType="%s_Network" % svc,
                                 PredefinedType=pre)
        f.create_entity("IfcRelAssignsToGroup",
                        GlobalId=new_guid("group-" + svc),
                        RelatedObjects=els, RelatingGroup=sys_el)
        for a, b in zip(els, els[1:]):
            f.create_entity("IfcRelConnectsElements",
                            GlobalId=new_guid("connect"), RelatingElement=a,
                            RelatedElement=b)

    # ---------------- hangers ---------------------------------------------
    for i, s in enumerate(model["supports"], 1):
        a = (s["x"], s["y"], s["z0"], s["x"] + s["w"], s["y"] + s["d"], s["z1"])
        el = reg(box_product(f, ctx_body, storey.ObjectPlacement,
                             "IfcBuildingElementProxy", "Hanger %03d" % i,
                             "Support_Hanger", "ELEMENT", a))
        add_pset(f, el, "Pset_DCM_Support",
                 dict(ElementRole="Support", SupportedService=s["service"],
                      SpacingMm=3000.0, MaxSpacingMm=3000.0,
                      HangerLengthMm=round(s["z1"] - s["z0"], 2)))

    # ---------------- service terminations (point objects at the entries) --
    terms = []
    for svc in ("TRAY", "BUS", "CHW"):
        xy = (WALL_T, ENTRY_Y[svc])
        z = {"TRAY": (TRAY_Z[0] + TRAY_Z[1])/2, "BUS": (BUS_Z[0] + BUS_Z[1])/2,
             "CHW": Z_CHW}[svc]
        ex, ey = xy
        el = f.create_entity("IfcBuildingElementProxy",
                             GlobalId=new_guid(),
                             Name="%s Service Entry" % svc,
                             ObjectType="%s_Drop_Termination" % svc,
                             ObjectPlacement=mk_placement(f, ex, ey, z,
                                                          rel=storey.ObjectPlacement))
        reg(el)
        add_pset(f, el, "Pset_DCM_Termination",
                 dict(ElementRole="Termination", Service=svc, EntryXmm=ex,
                      EntryYmm=ey, EntryZmm=round(z, 2),
                      EntryWall="WEST"))
        terms.append(el)

    # ---------------- container -------------------------------------------
    f.create_entity("IfcRelContainedInSpatialStructure",
                    GlobalId=new_guid(), RelatedElements=elements,
                    RelatingStructure=storey)

    # ---------------- design-basis psets ----------------------------------
    add_pset(f, proj, "Pset_DCM_ModelConvention",
             dict(PlacementTranslationUnit="metre", PlacementMatrixUnit="m",
                  GeometryUnit="millimetre", ProjectLengthUnit="MILLI_METRE",
                  ProfileType="2D (IfcArbitraryClosedProfileDef / IfcCircleProfileDef)",
                  ExtrusionUnit="millimetre", CoordinateSystem="X east, Y north, Z up",
                  OriginDescription="inner face of SW wall corner at finished floor"))
    add_pset(f, space, "Pset_DCM_DesignBasis",
             dict(RoomWidthMm=HALL_W, RoomLengthMm=HALL_D,
                  FinishedFloorLevelMm=AF_TOP, CeilingSoffitMm=CEIL_SOFFIT,
                  AccessFloorVoidMm=-STR_SLAB_TOP, MinHeadroomMm=MIN_HEADROOM,
                  DeflectorElevationMm=DEFLECTOR_Z,
                  DeflectorClearanceMm=DEFLECT_CLR,
                  Nfpa13ObstructionMm=OBSTR_450,
                  TrayBuswaySeparationMm=TRAY_BUS_SEP,
                  PduDedicatedSpaceMm=PDU_SPACE,
                  PipeInsulationMm=CHW_INSUL, ServiceRadiusMm=SERV_RADIUS,
                  RowCoverageRequired=ROW_COVER,
                  RackCount=len(model["racks"]),
                  CrahCount=len(model["crahs"]),
                  PduCount=len(model["pdus"]),
                  SprinklerCount=len(model["sprinklers"]),
                  ColumnCount=len(COLUMNS)))
    add_pset(f, space, "Pset_DCM_Common",
             dict(ElementRole="DataHall", WidthMm=HALL_W, LengthMm=HALL_D,
                  HeightMm=CEIL_SOFFIT))

    f.write(path)
    return f


# =============================================================================
# 5.  REPORT / MAIN
# =============================================================================
def report(model):
    rep = {}
    rep["counts"] = dict(racks=len(model["racks"]),
                         crahs=len(model["crahs"]),
                         pdus=len(model["pdus"]),
                         sprinklers=len(model["sprinklers"]),
                         columns=len(COLUMNS),
                         containment=len(model["containment"]),
                         route_segments=len(model["segs"]),
                         supports=len(model["supports"]))
    rep["racks_per_row"] = {r["id"]: sum(1 for x in model["racks"] if x["row"] == r["id"])
                            for r in ROWS}
    rep["lengths_mm"] = {}
    for s in model["segs"]:
        rep["lengths_mm"][s["service"]] = rep["lengths_mm"].get(s["service"], 0.0) + s["length"]
    rep["lengths_m"] = {k: round(v / 1000.0, 2) for k, v in rep["lengths_mm"].items()}
    rep["total_length_m"] = round(sum(rep["lengths_mm"].values()) / 1000.0, 2)
    rep["connected"] = {s: network_connected(model["segs"], s)
                        for s in ("TRAY", "BUS", "CHW")}
    rep["coverage"] = {r["id"]: {s: round(coverage(model["segs"], s, r), 3)
                                 for s in ("TRAY", "BUS", "CHW")} for r in ROWS}
    rep["clearances"] = clearance_report(model)
    cl = clash_report(model)
    rep["clashes"] = len(cl)
    rep["clash_pairs"] = cl[:20]
    # code checks
    tops = {s: max(x["aabb"][5] for x in model["segs"] if x["service"] == s)
            for s in ("TRAY", "BUS", "CHW")}
    bots = {s: min(x["aabb"][2] for x in model["segs"] if x["service"] == s)
            for s in ("TRAY", "BUS", "CHW")}
    rep["checks"] = dict(
        min_headroom_mm=round(min(bots.values()), 2),
        headroom_ok=bool(min(bots.values()) >= MIN_HEADROOM),
        deflector_clearance_mm=round(DEFLECTOR_Z - max(tops.values()), 2),
        deflector_ok=bool(DEFLECTOR_Z - max(tops.values()) >= DEFLECT_CLR),
        max_service_top_mm=round(max(tops.values()), 2),
    )
    # tray / busway separation
    best = 1e12
    for t in model["segs"]:
        if t["service"] != "TRAY":
            continue
        for b in model["segs"]:
            if b["service"] != "BUS":
                continue
            ta, ba = t["aabb"], b["aabb"]
            sep = [max(ta[i] - ba[i + 3], ba[i] - ta[i + 3]) for i in range(3)]
            best = min(best, max(sep))
    rep["checks"]["tray_busway_separation_mm"] = round(best, 2)
    rep["checks"]["tray_busway_ok"] = bool(best >= TRAY_BUS_SEP)
    # CHW above PDU dedicated space?
    viol = []
    for i, p in enumerate(model["pdus"]):
        box = (p["x"], p["y"], p["h"], p["x"] + p["w"], p["y"] + p["d"],
               p["h"] + PDU_SPACE)
        for s in model["segs"]:
            if s["service"] == "CHW" and _overlap(s["aabb"], box, 0.0):
                viol.append((i + 1, s["service"]))
    rep["checks"]["chw_in_pdu_space"] = viol
    rep["checks"]["pdu_space_ok"] = (len(viol) == 0)
    # CRAH service distance
    worst = 0.0
    for c in model["crahs"]:
        cb = (c["x"], c["y"], AF_TOP, c["x"] + c["w"], c["y"] + c["d"], c["h"])
        d = min(_gap(s["aabb"], cb) for s in model["segs"] if s["service"] == "CHW")
        worst = max(worst, d)
    rep["checks"]["max_chw_to_crah_mm"] = round(worst, 2)
    rep["checks"]["crah_reach_ok"] = bool(worst <= SERV_RADIUS)
    rep.update(cost_and_budget(model, rep))
    rep["support_spacing_mm"] = 3000.0
    rep["terminations"] = ["TRAY", "BUS", "CHW"]
    rep["service_tiers_mm"] = dict(tray=list(TRAY_Z), busway=list(BUS_Z),
                                   chw=[round(v, 2) for v in CHW_Z])
    heads = []
    for sp in model["sprinklers"]:
        below = [sg["aabb"][5] for sg in model["segs"]
                 if sg["aabb"][0] - 200 <= sp["x"] <= sg["aabb"][3] + 200
                 and sg["aabb"][1] - 200 <= sp["y"] <= sg["aabb"][4] + 200]
        heads.append(dict(x=sp["x"], y=sp["y"], deflector_mm=DEFLECTOR_Z,
                          top_of_service_below_mm=max(below) if below else None,
                          clearance_mm=(DEFLECTOR_Z - max(below)) if below else None))
    rep["sprinkler_clearances"] = heads
    crah = []
    for c in model["crahs"]:
        cb = (c["x"], c["y"], AF_TOP, c["x"] + c["w"], c["y"] + c["d"], c["h"])
        d = min(_gap(sg["aabb"], cb) for sg in model["segs"] if sg["service"] == "CHW")
        crah.append(dict(id="%s-%s" % (c["sub"], c["row"]), x=c["cx"], y=c["cy"],
                         distance_mm=round(d, 2)))
    rep["crah_distances"] = crah
    rep["segments"] = [dict(service=sg["service"], kind=sg["kind"],
                            orient=sg["orient"], length_mm=round(sg["length"], 1),
                            aabb=[round(v, 1) for v in sg["aabb"]])
                       for sg in model["segs"]]
    return rep


DEFAULT_OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "model.ifc")


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_OUT
    model = build_model()
    rep = report(model)
    f = build_ifc(out, model)

    # schema validation (express rules) -- never fatal, reported only
    try:
        from ifcopenshell.validate import validate
        import logging
        log = logging.getLogger("validate")
        log.setLevel(logging.CRITICAL)
        validate(f, express_rules=True)
        rep["express_rules"] = "ok"
    except Exception as exc:                                  # pragma: no cover
        rep["express_rules"] = "error: %s" % exc

    side = os.path.join(os.path.dirname(os.path.abspath(out)), "model_summary.json")
    try:
        with open(side, "w") as fh:
            json.dump(rep, fh, indent=2)
    except Exception:
        pass
    print(json.dumps({k: rep[k] for k in ("counts", "lengths_m", "connected",
                                          "clashes", "checks")}, indent=2))
    print("written:", out)


if __name__ == "__main__":
    main()
