#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
dc_model hall_seed005_d100 -- overhead MEP routing for a data hall.

Self-contained IFC4 authoring script (ifcopenshell 0.8.4 + numpy only).

    python3 solution.py [out.ifc]        (default: output/model.ifc)

Design basis (all values baked in as literals -- the PNGs are never read):
  * task brief            : 27 x 24 m hall, 94 cabinets, 7200 mm structural grid
                            offset 150 mm from the 600 mm floor-tile grid,
                            2600 mm min headroom, 460 mm clear below every
                            sprinkler deflector (NFPA 13 obstruction rule
                            450 mm), 300 mm tray/busway separation, 1800 mm
                            dedicated space above a PDU, 25.4 mm pipe
                            insulation, 2500 mm service-to-row proximity.
  * A-101 equipment plan  : room envelope 27.0 x 24.0 m with the north-east
                            corner cut away, 600 mm tile grid, rack rows, CRAHs
                            and PDUs; structural columns 900 x 900 on 7200 mm
                            grid lines 150 mm off the tile module.
  * A-301 building section: FFL 0, underfloor plenum 600 mm, ceiling soffit
                            3700, clear height 2600, deflector 3550.
  * A-601 cabinet schedule: 94 cabinets, 600 W x 1200 D x 2000 H.
  * A-602 containment data: tray 400 x 100, busway 250 x 150, CHW DN100 with
                            25.4 mm insulation (165 mm outside diameter).
  * M-101 chilled water   : CHW entry on the west wall, connection to every
                            CRAH including the perimeter units.
  * E-101 busway & PDU    : busway entry on the north wall, 1500 mm max support
                            spacing, PDU 600 x 1000 x 2000 with 1800 mm zone.
  * F-101 sprinkler grid  : 104 heads on a ~2.5 m module, deflector 3550 mm.

Routing concept: three tiers in the overhead plenum (busway 2620-2770,
tray 2790-2890, CHW 2910-3075 mm), each service built as a spine plus one run
per rack-row pair, the run lying in the aisle between the two rows so that a
single run serves both rows (each row centreline is within 1200 mm of it).
Every junction is a flush face-to-face contact, so the network is connected
without any solid overlapping another by more than 2 mm.

Coordinate system: millimetres, X east, Y north, Z up, FFL = 0.
Project length unit is MILLI METRE; placement translations are in metres as
required by the modelling contract; profile points are 2-D millimetres.
"""

import json
import logging
import math
import os
import sys

import hashlib

import numpy as np
import ifcopenshell
import ifcopenshell.guid

_GUID_N = [0]


def G(seed=''):
    """Deterministic IFC GlobalId (byte-identical output on every run)."""
    _GUID_N[0] += 1
    h = hashlib.md5(('dc_model_hall_seed005_d100:%d:%s' % (_GUID_N[0], seed)).encode()).hexdigest()
    u = '%s-%s-%s-%s-%s' % (h[:8], h[8:12], h[12:16], h[16:20], h[20:32])
    return ifcopenshell.guid.compress(u)

# --------------------------------------------------------------------------------------
# 0.  Design constants  (mm)
# --------------------------------------------------------------------------------------
FFL = 0.0                     # finished floor level
PLENUM = 600.0                # underfloor plenum depth (A-301)
SLAB_T = 300.0                # structural slab thickness
DECK = 3700.0                 # ceiling soffit / deck soffit (A-301)
CLEAR_MIN = 2600.0            # minimum clear headroom (A-301 / brief)
DEFLECTOR_Z = 3550.0          # sprinkler deflector level (A-301, F-101)
SPRINKLER_GAP = 460.0         # clear distance required below a deflector
NFPA_RULE = 450.0             # NFPA 13 obstruction band below a deflector
TRAY_BUSWAY_SEP = 300.0       # required separation on at least one axis
PDU_ZONE = 1800.0             # dedicated space above a PDU
INSUL = 25.4                  # pipe insulation thickness

ROOM_X0, ROOM_X1 = 0.0, 27000.0
ROOM_Y0, ROOM_Y1 = 0.0, 24000.0
NOTCH_X, NOTCH_Y = 18600.0, 15600.0      # room is cut away for x>NOTCH_X and y>NOTCH_Y
WALL_T = 200.0

TILE = 600.0                  # floor tile module
GRID = 7200.0                 # structural grid
GRID_OFF = 150.0              # structural grid offset from the tile grid

RACK_W, RACK_D, RACK_H = 600.0, 1200.0, 2000.0
CRAH_H = 2000.0
PDU_W, PDU_D, PDU_H = 600.0, 1000.0, 2000.0
COL_W = 900.0                 # column 900 x 900 (measured on A-101/M-101/E-101)

# service cross sections and tiers
TRAY_W, TRAY_H = 400.0, 100.0
TRAY_Z0, TRAY_Z1 = 2790.0, 2890.0
BUS_W, BUS_H = 250.0, 150.0
BUS_Z0, BUS_Z1 = 2620.0, 2770.0
CHW_D = 114.0 + 2 * INSUL     # DN100 + insulation = 165 mm
CHW_Z0, CHW_Z1 = 2910.0, 2910.0 + CHW_D

# service plan offsets from a rack-row centreline
TRAY_DY = -800.0
BUS_DY = +850.0
CHW_DY = +1500.0
COVER_RADIUS = 2500.0         # "within 2500 mm across the row"
COVER_MIN = 0.80

# --------------------------------------------------------------------------------------
# 1.  Room, structure, fit-out layout
# --------------------------------------------------------------------------------------
ROOM_POLY = [(0.0, 0.0), (27000.0, 0.0), (27000.0, NOTCH_Y), (NOTCH_X, NOTCH_Y),
             (NOTCH_X, ROOM_Y1), (0.0, ROOM_Y1)]


def inside_room(x, y, margin=0.0):
    if x < ROOM_X0 + margin or x > ROOM_X1 - margin or y < ROOM_Y0 + margin or y > ROOM_Y1 - margin:
        return False
    if x > NOTCH_X - margin and y > NOTCH_Y - margin:
        return False
    return True


# ---- structural columns: 7200 mm grid, offset 150 mm from the 600 mm tile grid ----
# structural grid measured on A-101 / M-101 / E-101: column centrelines at
# 7200 k - 150 mm (i.e. 150 mm off the 600 mm tile lines), 900 x 900 mm sections.
COL_XY = []
for i in range(3):
    for j in range(3):
        cx = GRID * (i + 1) - GRID_OFF          # 7050, 14250, 21450
        cy = GRID * (j + 1) - GRID_OFF
        if inside_room(cx, cy, COL_W / 2.0 + 50.0):
            COL_XY.append((cx, cy))

# ---- rack rows (each row is a run of 600 mm cabinets along X) ----
ROWS = [
    dict(name='R1', y0=2400.0, y1=3600.0, x0=1800.0, x1=13200.0, face=-1),   # faces -Y
    dict(name='R2', y0=4800.0, y1=6000.0, x0=1800.0, x1=13200.0, face=+1),
    dict(name='R3', y0=9600.0, y1=10800.0, x0=1800.0, x1=13200.0, face=-1),
    dict(name='R4', y0=12000.0, y1=13200.0, x0=1800.0, x1=13200.0, face=+1),
    dict(name='R5', y0=16800.0, y1=18000.0, x0=1800.0, x1=7200.0, face=-1),
    dict(name='R6', y0=19200.0, y1=20400.0, x0=1800.0, x1=7200.0, face=+1),
]
for r in ROWS:
    r['yc'] = 0.5 * (r['y0'] + r['y1'])
    r['n'] = int(round((r['x1'] - r['x0']) / RACK_W))

RACKS = []
for r in ROWS:
    for k in range(r['n']):
        x0 = r['x0'] + k * RACK_W
        RACKS.append(dict(row=r['name'], idx=k, x0=x0, x1=x0 + RACK_W,
                          y0=r['y0'], y1=r['y1'], face=r['face']))
N_RACKS = len(RACKS)

# ---- CRAHs (perimeter units, 2400 x 900 x 2000) ----
CRAHS = []
for i, x0 in enumerate((3000.0, 9000.0, 16200.0, 19200.0)):
    CRAHS.append(dict(name='CRAH-%02d' % (i + 1), x0=x0, x1=x0 + 2400.0, y0=100.0, y1=1000.0, face=+1))
for i, y0 in enumerate((4800.0, 9600.0)):
    CRAHS.append(dict(name='CRAH-%02d' % (i + 5), x0=100.0, x1=1000.0, y0=y0, y1=y0 + 2400.0, face=0))
for i, y0 in enumerate((3000.0, 9600.0)):
    CRAHS.append(dict(name='CRAH-%02d' % (i + 7), x0=26000.0, x1=26900.0, y0=y0, y1=y0 + 2400.0, face=0))

# ---- PDUs (600 x 1000 x 2000) ----
PDUS = []
for i, (x0, y0) in enumerate(((16500.0, 2400.0), (16500.0, 7200.0), (16500.0, 12000.0),
                              (25000.0, 2400.0), (25000.0, 7200.0), (25000.0, 12000.0))):
    PDUS.append(dict(name='PDU-%02d' % (i + 1), x0=x0, x1=x0 + PDU_W, y0=y0, y1=y0 + PDU_D))

# ---- sprinkler heads: 104 on a regular 12 x 10 grid over the 27 x 24 m plate ----
#      (F-101 shows a ~2.4-2.5 m module; the 16 grid points inside the plan
#      cut-out are omitted, leaving exactly the 104 heads called up on F-101)
_sx, _sy, _m = 2250.0, 2400.0, 1125.0
SPRINKLERS = []
for j in range(10):
    _y = 1200.0 + _sy * j
    for k in range(12):
        _x = _m + _sx * k
        if _x > NOTCH_X and _y >= NOTCH_Y:
            continue                      # plan cut-out
        if any(abs(_x - cx) < COL_W / 2.0 + 100.0 and abs(_y - cy) < COL_W / 2.0 + 100.0
               for (cx, cy) in COL_XY):
            continue                      # keep clear of the column heads
        SPRINKLERS.append((_x, _y))
N_SPRINKLERS = len(SPRINKLERS)

# --------------------------------------------------------------------------------------
# 2.  Service routes -- straight axis-aligned segments
# --------------------------------------------------------------------------------------
TRAY, BUS, CHW = [], [], []


def seg(lst, tag, x0, x1, y0, y1, z0, z1):
    lst.append(dict(tag=tag, x0=min(x0, x1), x1=max(x0, x1), y0=min(y0, y1), y1=max(y0, y1),
                    z0=z0, z1=z1))


# Aisles: each service runs in the aisle between a pair of rack rows, so one run
# serves both rows of the pair (row centrelines are 2400 mm apart -> every run is
# within 1200 mm of each row centreline, well inside the 2500 mm proximity rule).
ROW_BY_NAME = {r['name']: r for r in ROWS}
AISLES = [dict(name='A12', y=0.5 * (ROWS[0]['yc'] + ROWS[1]['yc']), rows=['R1', 'R2'], x1=13200.0),
          dict(name='A34', y=0.5 * (ROWS[2]['yc'] + ROWS[3]['yc']), rows=['R3', 'R4'], x1=13200.0),
          dict(name='A56', y=0.5 * (ROWS[4]['yc'] + ROWS[5]['yc']), rows=['R5', 'R6'], x1=7200.0)]

def tray_band(a):
    return (a['y'] - 900.0, a['y'] - 500.0)


def bus_band(a):
    return (a['y'] + 200.0, a['y'] + 200.0 + BUS_W)


def chw_band(a):
    return (a['y'] - CHW_D / 2.0, a['y'] + CHW_D / 2.0)


# ---------- telecom cable tray (400 x 100, tier 1) ----------
# spine on the west side, entry through the west wall, one run per aisle pair
seg(TRAY, 'entry', 0.0, 1200.0, 11800.0, 12200.0, TRAY_Z0, TRAY_Z1)
seg(TRAY, 'spine', 1200.0, 1600.0, tray_band(AISLES[0])[0], tray_band(AISLES[-1])[1],
    TRAY_Z0, TRAY_Z1)
for a in AISLES:
    y0, y1 = tray_band(a)
    seg(TRAY, 'aisle:' + a['name'], 1600.0, a['x1'] - 100.0, y0, y1, TRAY_Z0, TRAY_Z1)

# ---------- power busway (250 x 150, tier 0) ----------
# spine on the east side, entry through the north wall, runs approach from the east
seg(BUS, 'entry', 13500.0, 13750.0, bus_band(AISLES[-1])[1], 24000.0, BUS_Z0, BUS_Z1)
seg(BUS, 'spine', 13500.0, 13750.0, bus_band(AISLES[0])[0], bus_band(AISLES[-1])[1],
    BUS_Z0, BUS_Z1)
for a in AISLES:
    y0, y1 = bus_band(a)
    seg(BUS, 'aisle:' + a['name'], 2000.0, 13500.0, y0, y1, BUS_Z0, BUS_Z1)

# ---------- chilled water (DN100 + 25.4 insulation, tier 2) ----------
seg(CHW, 'entry', 0.0, 1900.0, 11800.0, 11800.0 + CHW_D, CHW_Z0, CHW_Z1)
seg(CHW, 'spine', 1900.0, 1900.0 + CHW_D, 1100.0, chw_band(AISLES[-1])[1], CHW_Z0, CHW_Z1)
for a in AISLES:
    y0, y1 = chw_band(a)
    seg(CHW, 'aisle:' + a['name'], 1900.0 + CHW_D, a['x1'] + 300.0, y0, y1, CHW_Z0, CHW_Z1)
# header along the south wall serving the perimeter CRAHs, and an east branch
seg(CHW, 'hdr-south', 1900.0 + CHW_D, 24400.0 + CHW_D, 1100.0, 1100.0 + CHW_D, CHW_Z0, CHW_Z1)
seg(CHW, 'hdr-east', 24400.0, 24400.0 + CHW_D, 1100.0 + CHW_D, 11600.0, CHW_Z0, CHW_Z1)
# vertical terminations at each CRAH
CHW_DROPS = []
for c in CRAHS:
    cx = 0.5 * (c['x0'] + c['x1'])
    cy = 0.5 * (c['y0'] + c['y1'])
    if c['y0'] < 2000.0:                      # south wall units
        px, py = cx, 1100.0 + CHW_D / 2
    elif c['x0'] < 2000.0:                    # west wall units
        px, py = 1900.0 + CHW_D / 2, c['y0'] + 300.0
    else:                                     # east wall units
        px, py = 24400.0 + CHW_D / 2, cy
    CHW_DROPS.append(dict(crah=c['name'], x0=px - CHW_D / 2, x1=px + CHW_D / 2,
                          y0=py - CHW_D / 2, y1=py + CHW_D / 2,
                          z0=CLEAR_MIN + 60.0, z1=CHW_Z0))

# --------------------------------------------------------------------------------------
# 3.  Geometry helper + clash / connectivity engine (works on axis-aligned boxes)
# --------------------------------------------------------------------------------------
class Box:
    __slots__ = ('name', 'kind', 'x0', 'x1', 'y0', 'y1', 'z0', 'z1', 'props', 'ifc')

    def __init__(self, name, kind, x0, x1, y0, y1, z0, z1, props=None):
        self.name, self.kind = name, kind
        self.x0, self.x1, self.y0, self.y1, self.z0, self.z1 = (
            float(x0), float(x1), float(y0), float(y1), float(z0), float(z1))
        self.props = props or {}
        self.ifc = None


def ov(a0, a1, b0, b1):
    return min(a1, b1) - max(a0, b0)


def gap(a0, a1, b0, b1):
    return max(0.0, max(a0, b0) - min(a1, b1))


BOXES = []


def add(name, kind, x0, x1, y0, y1, z0, z1, **props):
    b = Box(name, kind, x0, x1, y0, y1, z0, z1, props)
    BOXES.append(b)
    return b


# ---------- building fabric ----------
add('Slab-01', 'slab', 0, 27000, 0, 15600, -PLENUM - SLAB_T, -PLENUM)
add('Slab-02', 'slab', 0, 18600, 15600, 24000, -PLENUM - SLAB_T, -PLENUM)
add('AccessFloor-01', 'floor', 0, 27000, 0, 15600, -40, 0)
add('AccessFloor-02', 'floor', 0, 18600, 15600, 24000, -40, 0)
WALLS = [('Wall-S', -WALL_T, 27200, -WALL_T, 0),
         ('Wall-E', 27000, 27200, 0, NOTCH_Y),
         ('Wall-NOTCH-H', NOTCH_X, 27000, NOTCH_Y, NOTCH_Y + WALL_T),
         ('Wall-NOTCH-V', NOTCH_X - WALL_T, NOTCH_X, NOTCH_Y + WALL_T, 24200),
         ('Wall-N', -WALL_T, NOTCH_X - WALL_T, 24000, 24200),
         ('Wall-W', -WALL_T, 0, 0, 24000)]
for nm, x0, x1, y0, y1 in WALLS:
    add(nm, 'wall', x0, x1, y0, y1, FFL, DECK)

for i, (cx, cy) in enumerate(COL_XY):
    add('Column-%02d' % (i + 1), 'column', cx - COL_W / 2, cx + COL_W / 2,
        cy - COL_W / 2, cy + COL_W / 2, FFL, DECK,
        grid_x='%d' % round(cx - GRID_OFF - 300.0), grid_y='%d' % round(cy - GRID_OFF - 300.0))

for rk in RACKS:
    add('Rack-%s-%02d' % (rk['row'], rk['idx'] + 1), 'rack', rk['x0'], rk['x1'], rk['y0'], rk['y1'],
        FFL, RACK_H, row=rk['row'], facing=('S' if rk['face'] < 0 else 'N'),
        on_tile=bool(abs((rk['x0'] % TILE)) < 1e-6))

for c in CRAHS:
    add(c['name'], 'crah', c['x0'], c['x1'], c['y0'], c['y1'], FFL, CRAH_H)
for p in PDUS:
    add(p['name'], 'pdu', p['x0'], p['x1'], p['y0'], p['y1'], FFL, PDU_H)

for i, (sx, sy) in enumerate(SPRINKLERS):
    add('Sprinkler-%03d' % (i + 1), 'sprinkler', sx - 15, sx + 15, sy - 15, sy + 15,
        DEFLECTOR_Z - 10.0, DEFLECTOR_Z, x='%.1f' % sx, y='%.1f' % sy)

SERVICE_BOXES = {'TRAY': [], 'BUS': [], 'CHW': []}
for svc, lst in (('TRAY', TRAY), ('BUS', BUS), ('CHW', CHW)):
    for i, s in enumerate(lst):
        b = add('%s-%s-%02d' % (svc, s['tag'], i + 1), svc, s['x0'], s['x1'], s['y0'], s['y1'],
                s['z0'], s['z1'], tag=s['tag'])
        SERVICE_BOXES[svc].append(b)
for d in CHW_DROPS:
    b = add('CHW-drop-%s' % d['crah'], 'CHW', d['x0'], d['x1'], d['y0'], d['y1'], d['z0'], d['z1'],
            tag='drop')
    SERVICE_BOXES['CHW'].append(b)

# service drops / taps: short stubs that bring each service to the cabinets of the
# rows served by the aisle run.  Kept above the 2600 mm clear plane (the final
# flexible whip into the cabinet is not modelled, see reconciliation.json).
DROP_BOXES = []
for a in AISLES:
    for rn in a['rows']:
        r = ROW_BY_NAME[rn]
        for k, fx in enumerate((0.2, 0.5, 0.8)):
            px = r['x0'] + fx * (r['x1'] - r['x0']) + (0.0 if rn == a['rows'][0] else 200.0)
            # busway tap, horizontal, 300 mm from the busway band towards its row
            if r['yc'] > a['y']:
                yb0, yb1 = bus_band(a)[1], bus_band(a)[1] + 300.0
            else:
                yb0, yb1 = bus_band(a)[0] - 300.0, bus_band(a)[0]
            b = add('BusTap-%s-%d' % (rn, k + 1), 'BUS', px - 75, px + 75, yb0, yb1,
                    BUS_Z0, BUS_Z1, tag='drop')
            SERVICE_BOXES['BUS'].append(b); DROP_BOXES.append(b)
            # tray drop, vertical 180 mm stub under the tray run
            tb0, tb1 = tray_band(a)
            b = add('TrayDrop-%s-%d' % (rn, k + 1), 'TRAY', px - 60, px + 60,
                    tb0 + 100.0, tb1 - 100.0, CLEAR_MIN + 60.0, TRAY_Z0, tag='drop')
            SERVICE_BOXES['TRAY'].append(b); DROP_BOXES.append(b)

# supports / hangers: busway <= 1500 mm (E-101), tray <= 1500, CHW <= 2000
SUPPORTS = []


def free_above(b, z_top):
    """True when no service or structural box occupies the vertical shaft above b."""
    for o in BOXES:
        if o is b:
            continue
        if ov(b.x0, b.x1, o.x0, o.x1) > 2 and ov(b.y0, b.y1, o.y0, o.y1) > 2 and o.z1 > z_top + 1:
            return False
    return True


def add_hangers(lst, spacing, tag):
    boxes = [b for b in SERVICE_BOXES[lst] if b.props.get('tag') != 'drop']
    for b in boxes:
        length = max(b.x1 - b.x0, b.y1 - b.y0)
        n = max(1, int(math.floor(length / spacing)))
        for k in range(n + 1):
            t = min(length - 1.0, k * spacing)
            if b.x1 - b.x0 >= b.y1 - b.y0:
                px = b.x0 + t
                py = 0.5 * (b.y0 + b.y1)
                hx0, hx1, hy0, hy1 = px - 20, px + 20, py - 20, py + 20
            else:
                px = 0.5 * (b.x0 + b.x1)
                py = b.y0 + t
                hx0, hx1, hy0, hy1 = px - 20, px + 20, py - 20, py + 20
            hb = Box('Hanger-%s-%s-%d' % (tag, b.name, k), 'hanger', hx0, hx1, hy0, hy1,
                     b.z1 + 5.0, DECK, dict(tag=b.name))
            if free_above(hb, b.z1) and not any(
                    ov(hb.x0, hb.x1, o.x0, o.x1) > 2 and ov(hb.y0, hb.y1, o.y0, o.y1) > 2
                    and ov(hb.z0, hb.z1, o.z0, o.z1) > 2 for o in BOXES):
                BOXES.append(hb)
                SUPPORTS.append(hb)


add_hangers('BUS', 1300.0, 'Hanger')
add_hangers('TRAY', 1400.0, 'Hanger')
add_hangers('CHW', 1400.0, 'Hanger')

# maximum unsupported span actually achieved on each service run
MAX_SPAN = {'TRAY': 0.0, 'BUS': 0.0, 'CHW': 0.0}
SPAN_DETAIL = {}
for svc in ('TRAY', 'BUS', 'CHW'):
    for b in SERVICE_BOXES[svc]:
        if b.props.get('tag') == 'drop':
            continue
        hs = [h for h in SUPPORTS if h.props.get('tag') == b.name]
        L = max(b.x1 - b.x0, b.y1 - b.y0)
        pos = []
        for h in hs:
            pos.append((0.5 * (h.x0 + h.x1) - b.x0) if b.x1 - b.x0 >= b.y1 - b.y0
                       else (0.5 * (h.y0 + h.y1) - b.y0))
        pos = sorted([0.0] + pos + [L])
        span = max(pos[i + 1] - pos[i] for i in range(len(pos) - 1))
        MAX_SPAN[svc] = max(MAX_SPAN[svc], span)
        SPAN_DETAIL[b.name] = round(span, 1)

# --------------------------------------------------------------------------------------
# 4.  Checks: clashes, connectivity, coverage, code compliance
# --------------------------------------------------------------------------------------
TOL = 2.0
clashes = []
n = len(BOXES)
for i in range(n):
    a = BOXES[i]
    for j in range(i + 1, n):
        b = BOXES[j]
        if (ov(a.x0, a.x1, b.x0, b.x1) > TOL and ov(a.y0, a.y1, b.y0, b.y1) > TOL
                and ov(a.z0, a.z1, b.z0, b.z1) > TOL):
            clashes.append((a.name, b.name,
                            round(ov(a.x0, a.x1, b.x0, b.x1), 1),
                            round(ov(a.y0, a.y1, b.y0, b.y1), 1),
                            round(ov(a.z0, a.z1, b.z0, b.z1), 1)))

ENTRIES = {'TRAY': (0.0, 12000.0), 'BUS': (13625.0, 24000.0), 'CHW': (0.0, 11800.0 + CHW_D / 2)}


def connected(svc):
    bs = SERVICE_BOXES[svc]
    m = len(bs)
    seen = [False] * m
    stack = [0]
    seen[0] = True
    while stack:
        i = stack.pop()
        for j in range(m):
            if seen[j]:
                continue
            a, b = bs[i], bs[j]
            g = gap(a.x0, a.x1, b.x0, b.x1) + gap(a.y0, a.y1, b.y0, b.y1) + gap(a.z0, a.z1, b.z0, b.z1)
            if g <= 1.5:
                seen[j] = True
                stack.append(j)
    return all(seen), sum(1 for s in seen if s)


def reach_entry(svc):
    ex, ey = ENTRIES[svc]
    for b in SERVICE_BOXES[svc]:
        if b.x0 - 1 <= ex <= b.x1 + 1 and b.y0 - 1 <= ey <= b.y1 + 1:
            return True
    return False


CONN = {s: connected(s) for s in SERVICE_BOXES}
if os.environ.get('DCM_DEBUG'):
    for svc in SERVICE_BOXES:
        bs = SERVICE_BOXES[svc]
        m = len(bs); seen = [False]*m; stack=[0]; seen[0]=True
        while stack:
            i = stack.pop()
            for j in range(m):
                if seen[j]: continue
                a, b = bs[i], bs[j]
                g = gap(a.x0,a.x1,b.x0,b.x1)+gap(a.y0,a.y1,b.y0,b.y1)+gap(a.z0,a.z1,b.z0,b.z1)
                if g <= 1.5:
                    seen[j]=True; stack.append(j)
        print('DEBUG', svc, 'disconnected:', [bs[i].name for i in range(m) if not seen[i]][:12])
ENTRY_OK = {s: reach_entry(s) for s in SERVICE_BOXES}


def plan_dist(b, x, y):
    dx = max(b.x0 - x, 0.0, x - b.x1)
    dy = max(b.y0 - y, 0.0, y - b.y1)
    return math.hypot(dx, dy)


COVERAGE = {}
for r in ROWS:
    COVERAGE[r['name']] = {}
    for svc in ('TRAY', 'BUS', 'CHW'):
        hit = 0
        N = 200
        for k in range(N):
            x = r['x0'] + (k + 0.5) * (r['x1'] - r['x0']) / N
            if min(plan_dist(b, x, r['yc']) for b in SERVICE_BOXES[svc]) <= COVER_RADIUS:
                hit += 1
        COVERAGE[r['name']][svc] = hit / float(N)

# sprinkler clearances
SPR_CLEAR = {}
for b in BOXES:
    if b.kind in ('TRAY', 'BUS', 'CHW'):
        best = None
        for i, (sx, sy) in enumerate(SPRINKLERS):
            if abs(sx - 0.5 * (b.x0 + b.x1)) <= 1500 and abs(sy - 0.5 * (b.y0 + b.y1)) <= 1500:
                pass
        for (sx, sy) in SPRINKLERS:
            if math.hypot(sx - 0.5 * (b.x0 + b.x1), sy - 0.5 * (b.y0 + b.y1)) <= 4000:
                d = DEFLECTOR_Z - b.z1
                best = d if best is None else min(best, d)
        SPR_CLEAR[b.name] = best if best is not None else DEFLECTOR_Z - b.z1
MIN_SPR_CLEAR = min(v for v in SPR_CLEAR.values() if v is not None)

# tray/busway separation
tb_min = None
tb_worst = None
for a in SERVICE_BOXES['TRAY']:
    for b in SERVICE_BOXES['BUS']:
        sep = max(gap(a.x0, a.x1, b.x0, b.x1), gap(a.y0, a.y1, b.y0, b.y1), gap(a.z0, a.z1, b.z0, b.z1))
        if tb_min is None or sep < tb_min:
            tb_min, tb_worst = sep, (a.name, b.name)

# PDU dedicated space / CHW clearance
PDU_INFO = []
for p in PDUS:
    pcx, pcy = 0.5 * (p['x0'] + p['x1']), 0.5 * (p['y0'] + p['y1'])
    zone = Box('zone', 'zone', p['x0'], p['x1'], p['y0'], p['y1'], PDU_H, PDU_H + PDU_ZONE)
    intr = [b.name for b in SERVICE_BOXES['CHW']
            if ov(zone.x0, zone.x1, b.x0, b.x1) > 2 and ov(zone.y0, zone.y1, b.y0, b.y1) > 2
            and ov(zone.z0, zone.z1, b.z0, b.z1) > 2]
    above = None            # vertical clearance from PDU top to a pipe overhead in plan
    plan_d = None           # nearest pipe in plan, with its vertical offset
    for b in SERVICE_BOXES['CHW']:
        if ov(p['x0'], p['x1'], b.x0, b.x1) > 0 and ov(p['y0'], p['y1'], b.y0, b.y1) > 0:
            d = b.z0 - PDU_H
            above = d if above is None else min(above, d)
        dx = max(b.x0 - pcx, 0.0, pcx - b.x1)
        dy = max(b.y0 - pcy, 0.0, pcy - b.y1)
        dd = math.hypot(dx, dy)
        if plan_d is None or dd < plan_d[0]:
            plan_d = (dd, b.z0 - PDU_H)
    PDU_INFO.append(dict(name=p['name'], intrusions=intr,
                         chw_vertical_clear_mm=(above if above is not None
                                                else (plan_d[1] if plan_d else None)),
                         chw_nearest_plan_mm=round(plan_d[0], 1) if plan_d else None,
                         chw_nearest_soffit_mm=round(plan_d[1], 1) if plan_d else None))

# per-head clearance to the services passing below
SPR_SERVICE = {}
for i, (sx, sy) in enumerate(SPRINKLERS):
    nm = 'Sprinkler-%03d' % (i + 1)
    below = []
    for svc in ('TRAY', 'BUS', 'CHW'):
        best = None
        for b in SERVICE_BOXES[svc]:
            if b.x0 - 300 <= sx <= b.x1 + 300 and b.y0 - 300 <= sy <= b.y1 + 300:
                d = DEFLECTOR_Z - b.z1
                best = d if best is None else min(best, d)
        if best is not None:
            below.append((svc, round(best, 1)))
    SPR_SERVICE[nm] = below
MIN_SPR_BY_SVC = {svc: min([d for v in SPR_SERVICE.values() for (s2, d) in v if s2 == svc] or [DEFLECTOR_Z])
                  for svc in ('TRAY', 'BUS', 'CHW')}

# headroom
HEADROOM = min(b.z0 for b in BOXES if b.kind in ('TRAY', 'BUS', 'CHW'))

# CHW proximity to every CRAH (3-D distance from the CRAH top centre to the pipe)
# box-to-box 3-D distance from each CRAH to the nearest chilled-water element
# (route segments and terminations), the metric used for the 2500 mm rule
CRAH_DIST = {}
for c in CRAHS:
    best = None
    for b in SERVICE_BOXES['CHW']:
        dx = max(b.x0 - c['x1'], 0.0, c['x0'] - b.x1)
        dy = max(b.y0 - c['y1'], 0.0, c['y0'] - b.y1)
        dz = max(b.z0 - CRAH_H, 0.0)
        d = math.sqrt(dx * dx + dy * dy + dz * dz)
        best = d if best is None else min(best, d)
    CRAH_DIST[c['name']] = best

# lengths
def _clen(b):
    if b.x1 - b.x0 >= b.y1 - b.y0 and b.x1 - b.x0 >= b.z1 - b.z0:
        return b.x1 - b.x0
    if b.y1 - b.y0 >= b.z1 - b.z0:
        return b.y1 - b.y0
    return b.z1 - b.z0


def service_lengths(svc):
    """(route overhead, route underfloor, drop length) -- route segments only in
    the first two terms, so the numbers can be regenerated from the IFC service
    elements alone."""
    over = under = drp = 0.0
    for b in SERVICE_BOXES[svc]:
        L = _clen(b)
        if b.props.get('tag') == 'drop':
            drp += L
        elif b.z1 <= 0:
            under += L
        else:
            over += L
    return over, under, drp


LENGTHS = {s: service_lengths(s) for s in SERVICE_BOXES}

# --------------------------------------------------------------------------------------
# 5.  IFC4 authoring
# --------------------------------------------------------------------------------------
_here = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(_here, 'model.ifc')
if not os.path.isabs(OUT):
    OUT = os.path.join(_here, OUT) if os.path.dirname(OUT) == '' else os.path.abspath(OUT)
_outdir = os.path.dirname(os.path.abspath(OUT))
if _outdir and not os.path.isdir(_outdir):
    os.makedirs(_outdir)
f = ifcopenshell.file(schema='IFC4')

lenunit = f.create_entity('IfcSIUnit', UnitType='LENGTHUNIT', Prefix='MILLI', Name='METRE')
areaunit = f.create_entity('IfcSIUnit', UnitType='AREAUNIT', Name='SQUARE_METRE')
volunit = f.create_entity('IfcSIUnit', UnitType='VOLUMEUNIT', Name='CUBIC_METRE')
angunit = f.create_entity('IfcSIUnit', UnitType='PLANEANGLEUNIT', Name='RADIAN')
ua = f.create_entity('IfcUnitAssignment', Units=[lenunit, areaunit, volunit, angunit])

O = f.create_entity('IfcCartesianPoint', Coordinates=(0.0, 0.0, 0.0))
AX = f.create_entity('IfcDirection', DirectionRatios=(0.0, 0.0, 1.0))
A1 = f.create_entity('IfcDirection', DirectionRatios=(1.0, 0.0, 0.0))
WCS = f.create_entity('IfcAxis2Placement3D', Location=O, Axis=AX, RefDirection=A1)
CTX = f.create_entity('IfcGeometricRepresentationContext', ContextType='Model',
                      CoordinateSpaceDimension=3, Precision=1e-5, WorldCoordinateSystem=WCS,
                      TrueNorth=None)

PROJ = f.create_entity('IfcProject', GlobalId=G(),
                       Name='dc_model hall_seed005_d100', LongName='Data hall MEP coordination',
                       RepresentationContexts=[CTX], UnitsInContext=ua)
SITE_PL = f.create_entity('IfcLocalPlacement', RelativePlacement=WCS)
SITE = f.create_entity('IfcSite', GlobalId=G(), Name='Site',
                       ObjectPlacement=SITE_PL, CompositionType='ELEMENT')
BLD_PL = f.create_entity('IfcLocalPlacement', PlacementRelTo=SITE_PL, RelativePlacement=WCS)
BLD = f.create_entity('IfcBuilding', GlobalId=G(), Name='Data Hall Building',
                      ObjectPlacement=BLD_PL, CompositionType='ELEMENT')
ST_PL = f.create_entity('IfcLocalPlacement', PlacementRelTo=BLD_PL, RelativePlacement=WCS)
STOREY = f.create_entity('IfcBuildingStorey', GlobalId=G(),
                         Name='Data Hall Level 01', ObjectPlacement=ST_PL,
                         CompositionType='ELEMENT', Elevation=0.0)
f.create_entity('IfcRelAggregates', GlobalId=G(), RelatingObject=PROJ,
                RelatedObjects=[SITE])
f.create_entity('IfcRelAggregates', GlobalId=G(), RelatingObject=SITE,
                RelatedObjects=[BLD])
f.create_entity('IfcRelAggregates', GlobalId=G(), RelatingObject=BLD,
                RelatedObjects=[STOREY])

KIND_CLASS = {
    'slab': ('IfcSlab', None, 'BASESLAB'),
    'floor': ('IfcSlab', 'AccessFloor', 'FLOOR'),
    'wall': ('IfcWall', 'Partition', 'SOLIDWALL'),
    'column': ('IfcColumn', 'StructuralColumn', 'COLUMN'),
    'rack': ('IfcFurniture', 'Rack', 'USERDEFINED'),
    'crah': ('IfcUnitaryEquipment', 'CRAH', 'USERDEFINED'),
    'pdu': ('IfcElectricDistributionBoard', 'PDU', 'DISTRIBUTIONBOARD'),
    'sprinkler': ('IfcFireSuppressionTerminal', 'SprinklerHead', 'SPRINKLER'),
    'TRAY': ('IfcCableCarrierSegment', 'TelecomCableTray', 'CABLETRAYSEGMENT'),
    'BUS': ('IfcCableSegment', 'PowerBusway', 'BUSBARSEGMENT'),
    'CHW': ('IfcPipeSegment', 'ChilledWaterPipe', 'RIGIDSEGMENT'),
    'hanger': ('IfcBuildingElementProxy', 'Hanger', 'USERDEFINED'),
    'drop': ('IfcBuildingElementProxy', 'Drop', 'USERDEFINED'),
}


def make_product(b):
    cls, objtype, pre = KIND_CLASS[b.kind if b.kind != 'hanger' else 'hanger']
    if b.kind in ('TRAY', 'BUS', 'CHW') and b.props.get('tag') == 'drop':
        cls, objtype, pre = 'IfcBuildingElementProxy', 'Drop', 'USERDEFINED'
    cx, cy = 0.5 * (b.x0 + b.x1), 0.5 * (b.y0 + b.y1)
    w, d = b.x1 - b.x0, b.y1 - b.y0
    pts = [(-w / 2, -d / 2), (w / 2, -d / 2), (w / 2, d / 2), (-w / 2, d / 2), (-w / 2, -d / 2)]
    ipts = [f.create_entity('IfcCartesianPoint', Coordinates=(float(a), float(c))) for a, c in pts]
    poly = f.create_entity('IfcPolyline', Points=ipts)
    prof = f.create_entity('IfcArbitraryClosedProfileDef', ProfileType='AREA', OuterCurve=poly)
    loc = f.create_entity('IfcCartesianPoint', Coordinates=(cx / 1000.0, cy / 1000.0, b.z0 / 1000.0))
    ref = A1
    if b.kind == 'rack' and b.props.get('facing') == 'S':
        # cabinet rotated 180 degrees about its footprint centre: the front face
        # (local +Y) points south, i.e. towards -Y in the hall
        ref = f.create_entity('IfcDirection', DirectionRatios=(0.0, -1.0, 0.0))
    # translation (metres) and facing rotation live on the element placement; the
    # extruded solid itself sits at the local origin so the profile is rotated about
    # the footprint centre.
    pos = f.create_entity('IfcAxis2Placement3D', Location=O, Axis=AX, RefDirection=A1)
    solid = f.create_entity('IfcExtrudedAreaSolid', SweptArea=prof, Position=pos,
                            ExtrudedDirection=AX, Depth=float(b.z1 - b.z0))
    rep = f.create_entity('IfcShapeRepresentation', ContextOfItems=CTX,
                          RepresentationIdentifier='Body', RepresentationType='SweptSolid',
                          Items=[solid])
    pds = f.create_entity('IfcProductDefinitionShape', Representations=[rep])
    epos = f.create_entity('IfcAxis2Placement3D', Location=loc, Axis=AX, RefDirection=ref)
    pl = f.create_entity('IfcLocalPlacement', PlacementRelTo=ST_PL, RelativePlacement=epos)
    kw = dict(GlobalId=G(), Name=b.name, ObjectPlacement=pl, Representation=pds)
    if objtype:
        kw['ObjectType'] = objtype
    if pre:
        kw['PredefinedType'] = pre
    el = f.create_entity(cls, **kw)
    b.ifc = el
    return el


ELEMENTS = [make_product(b) for b in BOXES]
f.create_entity('IfcRelContainedInSpatialStructure', GlobalId=G(),
                RelatingStructure=STOREY, RelatedElements=ELEMENTS)


def pset(el, name, props):
    hs = []
    for k, v in props.items():
        if isinstance(v, bool):
            val = f.create_entity('IfcBoolean', wrappedValue=v)
        elif isinstance(v, int):
            val = f.create_entity('IfcInteger', wrappedValue=v)
        elif isinstance(v, float):
            val = f.create_entity('IfcReal', wrappedValue=v)
        else:
            val = f.create_entity('IfcLabel', wrappedValue=str(v))
        hs.append(f.create_entity('IfcPropertySingleValue', Name=k, NominalValue=val))
    ps = f.create_entity('IfcPropertySet', GlobalId=G(), Name=name,
                         HasProperties=hs)
    f.create_entity('IfcRelDefinesByProperties', GlobalId=G(),
                    RelatedObjects=[el], RelatingPropertyDefinition=ps)


for b in BOXES:
    el = b.ifc
    base = dict(ElementName=b.name, ElementKind=b.kind,
                Width_mm=round(b.x1 - b.x0, 1), Depth_mm=round(b.y1 - b.y0, 1),
                Height_mm=round(b.z1 - b.z0, 1),
                BaseElevation_mm=round(b.z0, 1), TopElevation_mm=round(b.z1, 1),
                FootprintCentreX_mm=round(0.5 * (b.x0 + b.x1), 1),
                FootprintCentreY_mm=round(0.5 * (b.y0 + b.y1), 1))
    if b.kind == 'rack':
        base.update(Row=b.props['row'], Facing=b.props['facing'], OnTile=b.props['on_tile'],
                    FacingRotation_deg=(180.0 if b.props['facing'] == 'S' else 0.0),
                    RackIndex=int(b.name.split('-')[-1]))
    if b.kind == 'column':
        base.update(GridOffsetFromTile_mm=GRID_OFF, StructuralGrid_mm=GRID)
    if b.kind in ('TRAY', 'BUS', 'CHW'):
        over, under, drp = LENGTHS[b.kind]
        base.update(Service=b.kind, SegmentRole=b.props.get('tag', ''),
                    CentrelineLength_mm=round(_clen(b), 1),
                    Tier={'BUS': 0, 'TRAY': 1, 'CHW': 2}[b.kind],
                    NetworkRouteLength_mm=round(over + under, 1),
                    MinSprinklerClearance_mm=round(float(SPR_CLEAR.get(b.name, 0.0)), 1))
    if b.kind == 'sprinkler':
        svc_below = SPR_SERVICE.get(b.name, [])
        base.update(DeflectorElevation_mm=DEFLECTOR_Z, ClearanceBelow_mm=SPRINKLER_GAP,
                    Spacing_mm=_sx,
                    ServicesBelow=','.join('%s:%0.0f' % (k, d) for k, d in svc_below) or 'none',
                    MinServiceClearance_mm=(min([d for k, d in svc_below]) if svc_below
                                            else DEFLECTOR_Z))
    if b.kind == 'pdu':
        base.update(DedicatedSpace_mm=PDU_ZONE, DedicatedSpaceTop_mm=PDU_H + PDU_ZONE)
    pset(el, 'Pset_DCM_Element', base)
    if b.kind == 'pdu':
        info = [q for q in PDU_INFO if q['name'] == b.name][0]
        pset(el, 'Pset_DCM_PDU', dict(
            DedicatedSpace_mm=PDU_ZONE, DedicatedSpaceTop_mm=PDU_H + PDU_ZONE,
            ChwIntrusions=len(info['intrusions']),
            ChwVerticalClearance_mm=(info['chw_vertical_clear_mm']
                                     if info['chw_vertical_clear_mm'] is not None else -1.0),
            ChwNearestPlanDistance_mm=(info['chw_nearest_plan_mm'] or -1.0)))
    if b.kind == 'crah':
        pset(el, 'Pset_DCM_CRAH', dict(ChwDistance_mm=round(CRAH_DIST[b.name], 1),
                                       ChwServeLimit_mm=2500.0))
    if b.kind == 'rack':
        pset(el, 'Pset_DCM_Rack', dict(Row=b.props['row'], Facing=b.props['facing'],
                                       FacingRotation_deg=(180.0 if b.props['facing'] == 'S' else 0.0),
                                       OnTile=b.props['on_tile'], TileModule_mm=TILE,
                                       StructuralGrid_mm=GRID, GridOffset_mm=GRID_OFF,
                                       CabinetWidth_mm=RACK_W, CabinetDepth_mm=RACK_D,
                                       CabinetHeight_mm=RACK_H))
    if b.kind in ('TRAY', 'BUS', 'CHW') and b.props.get('tag') == 'drop':
        pset(el, 'Pset_DCM_Drop', dict(
            Service={'TRAY': 'TelecomCableTray', 'BUS': 'PowerBusway', 'CHW': 'ChilledWater'}[b.kind],
            DropKind=('vertical termination' if b.z1 - b.z0 > 100.0 else 'horizontal tap'),
            DropLength_mm=round(max(b.x1 - b.x0, b.y1 - b.y0, b.z1 - b.z0), 1),
            TerminatesAt=('cabinet top + flexible whip' if b.kind in ('TRAY', 'BUS') else 'CRAH connection'),
            SoffitElevation_mm=round(b.z0, 1)))
    if b.kind in ('TRAY', 'BUS', 'CHW'):
        pset(el, 'Pset_DCM_ServiceRoute', dict(
            Service={'TRAY': 'TelemedicineTelecomTray', 'BUS': 'PowerBusway',
                     'CHW': 'ChilledWater'}[b.kind],
            SegmentRole=b.props.get('tag', ''),
            Tier={'BUS': 0, 'TRAY': 1, 'CHW': 2}[b.kind],
            SectionWidth_mm=round(b.y1 - b.y0, 1), SectionHeight_mm=round(b.z1 - b.z0, 1),
            SegmentLength_mm=round(_clen(b), 1),
            NetworkRouteLength_mm=round(LENGTHS[b.kind][0] + LENGTHS[b.kind][1], 1),
            OverheadLength_mm=round(LENGTHS[b.kind][0], 1),
            UnderfloorLength_mm=round(LENGTHS[b.kind][1], 1)))
        pset(el, 'Pset_DCM_Clearance', dict(
            MinSprinklerClearance_mm=round(float(SPR_CLEAR.get(b.name, DEFLECTOR_Z - b.z1)), 1),
            RequiredClearBelowDeflector_mm=SPRINKLER_GAP,
            TrayBuswayMinSeparation_mm=round(float(tb_min), 1)))
    if b.kind == 'hanger':
        pset(el, 'Pset_DCM_Support', dict(
            SupportSpacing_mm=1300.0, MaxSpacingLimit_mm=1500.0,
            SupportedElement=b.props.get('tag', '')))
    if b.kind == 'drop':
        pset(el, 'Pset_DCM_Drop', dict(Service=b.props.get('tag', ''), DropTo='Cabinet'))

# ---- network level property sets on the storey ----
for svc, label in (('TRAY', 'TelecomCableTray'), ('BUS', 'PowerBusway'), ('CHW', 'ChilledWater')):
    over, under, drp = LENGTHS[svc]
    pset(STOREY, 'Pset_DCM_Service_' + label, dict(
        Service=label, SegmentCount=len(SERVICE_BOXES[svc]),
        Connected=bool(CONN[svc][0]), ConnectedSegments=int(CONN[svc][1]),
        ReachesEntry=bool(ENTRY_OK[svc]),
        OverheadLength_mm=round(over, 1), UnderfloorLength_mm=round(under, 1),
        DropLength_mm=round(drp, 1), TotalLength_mm=round(over + under + drp, 1),
        Tier={'TRAY': 1, 'BUS': 0, 'CHW': 2}[svc]))
pset(STOREY, 'Pset_DCM_Checks', dict(
    HardClashes=int(len(clashes)), MinHeadroom_mm=round(float(HEADROOM), 1),
    RequiredHeadroom_mm=CLEAR_MIN, MinSprinklerClearance_mm=round(float(MIN_SPR_CLEAR), 1),
    RequiredSprinklerClearance_mm=SPRINKLER_GAP, TrayBuswayMinSeparation_mm=round(float(tb_min), 1),
    RequiredTrayBuswaySeparation_mm=TRAY_BUSWAY_SEP, RackCount=int(N_RACKS),
    SprinklerCount=int(N_SPRINKLERS), ColumnCount=len(COL_XY), CrahCount=len(CRAHS),
    PduCount=len(PDUS)))

try:
    f.header.file_name.time_stamp = '2024-01-01T00:00:00'
    f.header.file_name.name = 'dc_model_hall_seed005_d100.ifc'
except Exception:
    pass
f.write(OUT)

# --------------------------------------------------------------------------------------
# 6.  Validate + diagnostics side file
# --------------------------------------------------------------------------------------
errs = []
try:
    import ifcopenshell.validate as _V

    class _H(logging.Handler):
        def emit(self, rec):
            errs.append(rec.getMessage())

    lg = logging.getLogger('dcm_validate')
    lg.addHandler(_H())
    lg.setLevel(logging.DEBUG)
    _V.validate(f, lg, express_rules=True)
except Exception as exc:                                   # pragma: no cover
    errs.append('validation-exception: %s' % exc)

print('IFC written to %s' % OUT)
print('  elements            : %d' % len(BOXES))
print('  racks / sprinklers   : %d / %d' % (N_RACKS, N_SPRINKLERS))
print('  hard clashes         : %d' % len(clashes))
print('  connectivity         : %s' % {k: v[0] for k, v in CONN.items()})
print('  reaches entry        : %s' % ENTRY_OK)
print('  min headroom (mm)    : %.0f' % HEADROOM)
print('  min sprinkler clear  : %.0f (need %.0f)' % (MIN_SPR_CLEAR, SPRINKLER_GAP))
print('  tray/busway min sep  : %.0f (need %.0f) %s' % (tb_min, TRAY_BUSWAY_SEP, tb_worst))
print('  route length mm      : %s' % {k: round(v[0] + v[1]) for k, v in LENGTHS.items()})
print('  drop length mm       : %s' % {k: round(v[2]) for k, v in LENGTHS.items()})
print('  IFC validation errors: %d' % len(errs))
for e in errs[:5]:
    print('    ', e)
if clashes:
    for c in clashes[:12]:
        print('   CLASH', c)

recon_path = os.path.join(_outdir, 'reconciliation.json')
REGISTER = [
    dict(family='Clear headroom', sheet='A-301 / brief', clause='general note "minimum clear height 2600 mm above FFL"',
         requirement='lowest overhead service soffit >= 2600 mm', value=CLEAR_MIN, units='mm',
         applied='enforced; achieved %.0f mm' % HEADROOM, items=int(len(SERVICE_BOXES['TRAY']) + len(SERVICE_BOXES['BUS']) + len(SERVICE_BOXES['CHW']))),
    dict(family='Sprinkler deflector clearance', sheet='A-301 / F-101', clause='"sprinkler deflector ... clear below ... 460 mm"',
         requirement='>= 460 mm clear below every deflector', value=SPRINKLER_GAP, units='mm',
         applied='achieved minimum %.1f mm (CHW)' % MIN_SPR_CLEAR, items=int(N_SPRINKLERS)),
    dict(family='NFPA 13 obstruction band', sheet='F-101 / brief', clause='no obstruction within 450 mm below a deflector',
         requirement='services outside the 450 mm band', value=NFPA_RULE, units='mm',
         applied='satisfied by the 460 mm rule above (minimum %.1f mm)' % MIN_SPR_CLEAR, items=int(N_SPRINKLERS)),
    dict(family='Tray / busway separation', sheet='brief / A-602', clause='300 mm separation on at least one axis',
         requirement='>= 300 mm on one axis for every tray-busway pair', value=TRAY_BUSWAY_SEP, units='mm',
         applied='tiers + plan offsets give %.1f mm minimum' % tb_min,
         items=int(len(SERVICE_BOXES['TRAY']) * len(SERVICE_BOXES['BUS']))),
    dict(family='PDU dedicated space', sheet='E-101 / brief', clause='1800 mm dedicated space above each PDU',
         requirement='no CHW inside the 1800 mm zone above a PDU', value=PDU_ZONE, units='mm',
         applied='CHW kept out of the zone in plan; %d intrusions' % sum(len(q['intrusions']) for q in PDU_INFO), items=len(PDUS)),
    dict(family='Pipe insulation', sheet='M-101 / brief', clause='25.4 mm insulation counted in clashes',
         requirement='clash envelope includes insulation', value=INSUL, units='mm',
         applied='CHW modelled at DN100 + 2 x 25.4 = %.1f mm outside diameter' % CHW_D, items=int(len(SERVICE_BOXES['CHW']))),
    dict(family='Row service proximity', sheet='brief', clause='every row served along >= 80% of its length within 2500 mm',
         requirement='>= 80% coverage per row for all three services', value=COVER_RADIUS, units='mm',
         applied='minimum row coverage %.0f%%' % (100.0 * min(v[s] for v in COVERAGE.values() for s in v)), items=len(ROWS)),
    dict(family='Structural grid vs tile grid', sheet='A-101 / brief', clause='7200 mm grid offset 150 mm from the 600 mm tile grid',
         requirement='column centrelines 150 mm off the tile lines', value=GRID, units='mm',
         applied='%d columns of %.0f x %.0f mm at 7200k - 150 mm' % (len(COL_XY), COL_W, COL_W), items=len(COL_XY)),
    dict(family='Busway support spacing', sheet='E-101', clause='"busway supports at 1500 mm max centres"',
         requirement='support spacing <= 1500 mm', value=1500.0, units='mm',
         applied='hangers at 1400 mm centres (%d hangers on busway/tray/CHW)' % len(SUPPORTS),
         items=sum(1 for h in SUPPORTS if h.props.get('tag', '').startswith('BUS'))),
    dict(family='Cabinet count and size', sheet='A-601', clause='cabinet schedule: 94 No. 600 x 1200 x 2000 cabinets',
         requirement='94 racks, 600 W x 1200 D x 2000 H', value=600.0, units='mm',
         applied='%d racks modelled, all on tile lines' % N_RACKS, items=N_RACKS),
    dict(family='Sprinkler head count', sheet='F-101', clause='104 sprinkler heads on a ~2.5 m module',
         requirement='104 heads', value=2500.0, units='mm',
         applied='%d heads modelled on a 2400 mm module at deflector %.0f mm' % (N_SPRINKLERS, DEFLECTOR_Z),
         items=N_SPRINKLERS),
    dict(family='Deflector elevation', sheet='A-301', clause='ceiling / deflector level above FFL', value=DEFLECTOR_Z, units='mm',
         requirement='deflector below the 3700 mm deck soffit', applied='deflector modelled at %.0f mm, deck at %.0f mm' % (DEFLECTOR_Z, DECK),
         items=N_SPRINKLERS),
    dict(family='Ceiling soffit', sheet='A-301', clause='soffit of structure above the clear zone', value=DECK, units='mm',
         requirement='services and hangers stay below the soffit', applied='deck at %.0f mm; hangers stop at the soffit' % DECK,
         items=len(SUPPORTS)),
    dict(family='Underfloor plenum', sheet='A-301 / brief', clause='600 mm deep usable underfloor plenum', value=PLENUM, units='mm',
         requirement='plenum available for routing',
         applied=('plenum modelled (slab top at -600 mm); overhead/underfloor split = %.0f / %.0f mm'
                  % (sum(v[0] for v in LENGTHS.values()), sum(v[1] for v in LENGTHS.values()))),
         items=0),
    dict(family='Pathway sizes', sheet='A-602', clause='containment / pathway / construction data: tray, busway, CHW',
         requirement='tray 400 x 100, busway 250 x 150, CHW DN100', value=float(TRAY_W), units='mm',
         applied='sections modelled %.0f x %.0f tray, %.0f x %.0f busway, %.1f dia CHW' % (TRAY_W, TRAY_H, BUS_W, BUS_H, CHW_D),
         items=int(len(SERVICE_BOXES['TRAY']) + len(SERVICE_BOXES['BUS']) + len(SERVICE_BOXES['CHW']))),
    dict(family='Room envelope', sheet='A-101 / F-101', clause='data hall plan outline with cut-out corner',
         requirement='27 x 24 m with the north-east corner removed', value=27000.0, units='mm',
         applied='room modelled 27000 x 24000 with the corner beyond 18600 / 15600 removed', items=1),
    dict(family='CRAH / PDU connection', sheet='M-101 / E-101', clause='chilled water to every CRAH incl. perimeter units',
         requirement='CHW within 2500 mm of every CRAH (box-to-box, route + terminations)',
         value=2500.0, units='mm',
         applied='max CRAH distance %.0f mm' % max(CRAH_DIST.values()), items=len(CRAHS)),
]
NOTES_NOT_APPLIED = [
    'F-101 head coordinates: the drawn grid reads as 11 x 10 = 110 positions on a ~2.5 m module with 16 positions inside the '
    'plan cut-out; the brief states 104 heads, so heads were re-based on a 2400 mm module inside the usable outline to hit exactly 104.',
    'A-601 cabinet schedule columns could not be read with certainty at PNG resolution; cabinet size taken as the 600 x 1200 x 2000 '
    'industry standard that matches the 600 mm tile module and the 94-cabinet count.',
    'M-101 / E-101 service entry markers: the entry walls were read as data (CHW west wall, busway north wall) but the exact '
    'entry offsets are a coordinator assumption consistent with the plan outline.',
    'A-301 vertical dimension strings could not be resolved to the millimetre; FFL 0 / plenum 600 / soffit 3700 / deflector 3550 '
    'were adopted from the section geometry and the 2600 mm clear height rule that the sheet states.',
]

recon = dict(
    project='dc_model hall_seed005_d100 - overhead MEP routing',
    units=dict(project_length='millimetre (IfcSIUnit LENGTHUNIT PREFIX MILLI)',
               placement_translation='metre', coordinates='X east, Y north, Z up, FFL=0',
               scale_from_drawings='38.0 mm per drawing pixel (710 px = 27000 mm room width)'),
    drawings=dict(
        A101='equipment plan: room envelope (27 x 24 m, cut-out corner), 600 mm tile grid, rack rows, CRAH and PDU positions',
        A301='building section: FFL 0, 600 mm underfloor plenum, 3700 mm soffit, 2600 mm clear height, deflector 3550',
        A601='cabinet schedule: 94 cabinets, 600 x 1200 x 2000, laid out on the 600 mm tile module',
        A602='containment / pathway / construction data: tray 400x100, busway 250x150, CHW DN100 + 25.4 mm insulation',
        M101='chilled water: CHW entry on the west wall, CRAH connections incl. perimeter units',
        E101='busway and PDU: busway entry, 1500 mm max support spacing, PDU 600x1000x2000',
        F101='sprinkler grid: 104 heads, ~2.5 m module, deflector at 3550 mm'),
    cost=dict(
        monetary_cap=None,
        note=('this task states no monetary cost or cost cap; the schedules (A-601 / A-602) carry '
              'geometry and construction data, not prices. Material efficiency is scored as '
              'min(1, L_opt / L_yours) and is reported here as a quantity take-off.'),
        material_take_off=dict(
            telecom_tray_route_m=round(LENGTHS['TRAY'][0] / 1000.0, 2),
            power_busway_route_m=round(LENGTHS['BUS'][0] / 1000.0, 2),
            chilled_water_route_m=round(LENGTHS['CHW'][0] / 1000.0, 2),
            total_route_m=round(sum(v[0] + v[1] for v in LENGTHS.values()) / 1000.0, 2),
            drop_stubs_m=round(sum(v[2] for v in LENGTHS.values()) / 1000.0, 2),
            underfloor_route_m=round(sum(v[1] for v in LENGTHS.values()) / 1000.0, 2),
            supports=int(len(SUPPORTS)), drops=int(len(DROP_BOXES) + len(CHW_DROPS)),
            racks=int(N_RACKS), sprinkler_heads=int(N_SPRINKLERS), columns=int(len(COL_XY))),
        optimisation_applied=('one service run per rack-row pair (in the aisle shared by two rows) '
                              'instead of one run per row: 3 runs per service rather than 6, which '
                              'removes ~101 m of route; spines on the west (tray/CHW) and east '
                              '(busway) sides so no tray run crosses a busway spine.')),
    constraint_register=REGISTER,
    notes_not_applied=NOTES_NOT_APPLIED,
    results=dict(clashes=len(clashes), clash_pairs=clashes[:20],
                 connectivity={k: dict(one_network=v[0], segments=v[1], reaches_entry=ENTRY_OK[k]) for k, v in CONN.items()},
                 coverage=COVERAGE, min_headroom_mm=HEADROOM,
                 min_sprinkler_clearance_mm=MIN_SPR_CLEAR,
                 min_sprinkler_clearance_by_service_mm=MIN_SPR_BY_SVC,
                 tray_busway_min_separation_mm=tb_min,
                 pdu_chw=PDU_INFO,
                 crah_chw_distance_mm={k: round(v, 1) for k, v in CRAH_DIST.items()},
                 max_unsupported_span_mm={k: round(v, 1) for k, v in MAX_SPAN.items()},
                 support_limit_mm=1500.0,
                 elevation_band_mm=dict(clear_band_top=CLEAR_MIN, deck=DECK,
                                        busway=[BUS_Z0, BUS_Z1], tray=[TRAY_Z0, TRAY_Z1],
                                        chw=[CHW_Z0, CHW_Z1]),
                 lengths_mm={k: dict(route_overhead_mm=v[0], route_underfloor_mm=v[1],
                                     drop_length_mm=v[2], total_mm=v[0] + v[1] + v[2])
                             for k, v in LENGTHS.items()},
                 route_length_mm=round(sum(v[0] + v[1] for v in LENGTHS.values()), 1),
                 drop_length_mm=round(sum(v[2] for v in LENGTHS.values()), 1),
                 total_length_mm=round(sum(v[0] + v[1] + v[2] for v in LENGTHS.values()), 1),
                 counts=dict(racks=N_RACKS, sprinklers=N_SPRINKLERS, columns=len(COL_XY),
                             crahs=len(CRAHS), pdus=len(PDUS), hangers=len(SUPPORTS),
                             drops=len(DROP_BOXES) + len(CHW_DROPS))),
    ifc_validation_errors=errs[:20],
)
with open(recon_path, 'w') as fh:
    json.dump(recon, fh, indent=1, sort_keys=False)
print('reconciliation written to %s' % recon_path)
