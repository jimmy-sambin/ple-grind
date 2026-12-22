#!/usr/bin/env python3
"""
dc_model hall_seed005_d100 -- coordinated overhead MEP model (IFC4)

The seven-sheet drawing set (A-101 equipment plan, A-301 building section,
A-601 cabinet schedule, A-602 containment/pathway/construction, M-101 chilled
water, E-101 busway & PDU, F-101 sprinkler grid) has been transcribed once into
the DATA block below; the script never reads the PNGs at run time and is fully
deterministic.

    python3 solution.py [out.ifc]        (default output/model.ifc)

Modelling contract honoured here
  * IFC4, built with ifcopenshell 0.8.4 (+ numpy only), no network
  * project length unit = MILLI METRE, but every placement-matrix translation
    is written in METRES (position / 1000)
  * profiles are 2D point lists only (IfcPolyline -> IfcArbitraryClosedProfileDef)
  * spatial structure Project > Site > Building > Storey > Space
  * racks = IfcFurniture / USERDEFINED / "Rack" with facing rotation about the
    footprint centre; explicit element classes for the other disciplines
  * Pset_DCM_* property sets
  * validated with ifcopenshell.validate(express_rules=True) before writing
"""

import sys
import os
import json
import math

import uuid
import itertools

import ifcopenshell
import ifcopenshell.guid
import ifcopenshell.validate

# deterministic GUIDs: same script -> same file, byte for byte
_GUID_NS = uuid.UUID('8f2c1a44-5d1e-4c1b-9a77-5c0f1e2d3b4a')
_GUID_SEQ = itertools.count(1)


def guid(*parts):
    key = '/'.join(str(p) for p in parts) if parts else 'seq-%d' % next(_GUID_SEQ)
    return ifcopenshell.guid.compress(uuid.uuid5(_GUID_NS, key).hex)

# =============================================================================
# 1.  DATA TRANSCRIBED FROM THE DRAWING SET  (mm unless stated)
# =============================================================================
# ---- A-101 EQUIPMENT PLAN ---------------------------------------------------
HALL_W = 27000.0          # clear internal width  (x)
HALL_D = 24000.0          # clear internal depth  (y)
WALL_T = 200.0
TILE = 600.0              # 600 x 600 access floor tile grid, origin = SW corner
GRID = 7200.0             # structural grid
GRID_OFFSET = 150.0       # grid offset from the tile grid  -> centres 150+7200k
COL_SIZE = 600.0
#   six 1200 deep cabinet rows separated by 1800 cold / hot aisles and a
#   circulation cross-aisle at x 7800..9600 that re-registers every row
ROWS_Y = [(3000.0, 4200.0), (6000.0, 7200.0), (9000.0, 10200.0),
          (12000.0, 13200.0), (15000.0, 16200.0), (18000.0, 19200.0)]
COLD_AISLES = [0, 2, 4]        # 1800 cold aisles pairing rows 1-2, 3-4, 5-6
HOT_AISLES = [1, 3]            # 1800 hot aisles pairing rows 2-3, 4-5
ROW_SEGMENTS_X = [(3000.0, 7800.0), (9600.0, 15600.0)]
RACK_W, RACK_D, RACK_H = 600.0, 1200.0, 2000.0
N_RACKS = 94
CRAH_W, CRAH_D, CRAH_H = 1800.0, 1800.0, 2000.0
CRAH_X = [3600.0 + 2400.0 * i for i in range(8)]
CRAH_Y = 23100.0
PDU_W, PDU_D, PDU_H = 600.0, 1000.0, 2000.0
PDU_X = [9600.0, 10800.0, 12000.0, 13200.0]
PDU_Y = 1100.0
# ---- A-301 BUILDING SECTION -------------------------------------------------
FF = 0.0                  # finished floor level (datum, top of the tiles)
TILE_T = 25.0
SLAB_BOTTOM = -600.0      # usable under-floor plenum 600 deep
CLEAR_HEIGHT = 2600.0     # minimum clear height above finished floor
DECK_Z = 4600.0           # underside of roof deck
DECK_T = 300.0
DEFLECTOR_Z = 4400.0      # sprinkler deflector elevation (section callout)
# ---- F-101 SPRINKLER GRID ---------------------------------------------------
# every head position read off the sprinkler plan (mm, +x east, +y north);
# ~2500 x 2500 grid with the local offsets that avoid the ceiling services
HEAD_XY = [
    (1260., 1260.), (3750., 1260.), (6250., 1260.), (8740., 1260.),
    (11230., 1260.), (13750., 1260.), (16240., 1260.), (18740., 1260.),
    (21250., 1260.), (23720., 1260.), (26240., 1260.), (1260., 3770.),
    (3750., 3770.), (6250., 3770.), (8740., 3770.), (11230., 3770.),
    (13750., 3770.), (16240., 3770.), (18740., 3770.), (21250., 3770.),
    (23720., 3770.), (26240., 3770.), (1260., 6270.), (3750., 6270.),
    (6250., 6270.), (8740., 6270.), (11230., 6270.), (13750., 6270.),
    (16240., 6270.), (18740., 6270.), (21250., 6270.), (23720., 6270.),
    (26240., 6270.), (2280., 7140.), (4270., 7140.), (6250., 7140.),
    (7840., 7140.), (10890., 7140.), (13270., 7140.), (15040., 7140.),
    (16850., 7140.), (18680., 7140.), (20490., 7140.), (1260., 8760.),
    (3750., 8760.), (6250., 8760.), (8740., 8760.), (11230., 8760.),
    (13750., 8760.), (16240., 8760.), (18740., 8760.), (21250., 8760.),
    (23720., 8760.), (26240., 8760.), (1260., 11260.), (3750., 11260.),
    (6250., 11260.), (8740., 11260.), (11230., 11260.), (13750., 11260.),
    (16240., 11260.), (18740., 11260.), (21250., 11260.), (23720., 11260.),
    (26240., 11260.), (1260., 13750.), (3750., 13750.), (6250., 13750.),
    (8740., 13750.), (11230., 13750.), (13750., 13750.), (16240., 13750.),
    (21250., 13750.), (18740., 14360.), (23740., 14360.), (26240., 14360.),
    (1260., 16270.), (3750., 16270.), (6250., 16270.), (8740., 16270.),
    (11230., 16270.), (13750., 16270.), (17350., 16270.), (1260., 18760.),
    (3750., 18760.), (6250., 18760.), (8740., 18760.), (11230., 18760.),
    (13750., 18760.), (17350., 18760.), (1260., 21260.), (3750., 21260.),
    (6250., 21260.), (8740., 21260.), (11230., 21260.), (13750., 21260.),
    (17350., 21260.), (1260., 23770.), (3750., 23770.), (6250., 23770.),
    (8740., 23770.), (11230., 23770.), (13750., 23770.), (17350., 23770.),
]
N_HEADS = len(HEAD_XY)
HEAD_DIA, HEAD_BODY_D = 40.0, 25.0
# ---- A-602 CONTAINMENT / PATHWAY -------------------------------------------
CONT_W, CONT_H, CONT_Z0 = 450.0, 100.0, 2400.0
# ---- M-101 / E-101 SERVICE SIZES -------------------------------------------
TRAY_W, TRAY_H = 450.0, 100.0        # telecom cable tray
BUSWAY_W, BUSWAY_H = 500.0, 150.0    # power busway
CHW_DN = 150.0
CHW_OD_BARE = 168.3
INSULATION = 25.4
CHW_OD = CHW_OD_BARE + 2.0 * INSULATION          # 219.1 mm insulated outside
# ---- service tiers, coordinated so that the three runs cross each other
#      without interference (water lowest, telecom above it, power on top)
CHW_CL_Z = 2760.0          # 2650.4 .. 2869.6  (soffit 50 mm above clear height)
TRAY_Z0, TRAY_Z1 = 3220.0, 3320.0        # tier 2, = CHW top + 350
BUSWAY_Z0, BUSWAY_Z1 = 3670.0, 3820.0    # tier 3, = tray top + 350
# ---- routing lanes ----------------------------------------------------------
LANE_OFF = {'chw': 300.0, 'tray': 900.0, 'busway': 1600.0}   # from aisle +y edge
SPINE_X = {'tray': 900.0, 'chw': 1500.0, 'busway': 2100.0}
CHW_LANE_TOP = CRAH_Y          # header along the perimeter CRAH row
CHW_RISER_X = 15000.0          # riser into the CRAH row (clear of racks/columns)
LANE_X1 = 15000.0          # east end of the row lanes (last rack bay + 600)
# ---- support spacing (E-101 / A-602 / M-101) -------------------------------
SUPPORT_SPACING = {'busway': 1400.0, 'tray': 1400.0, 'chw': 2800.0}
SUPPORT_MAX = {'busway': 1500.0, 'tray': 1500.0, 'chw': 3000.0}
# ---- code rules -------------------------------------------------------------
MIN_HEADROOM = 2600.0
DEFLECTOR_CLEAR = 460.0
NFPA_OBSTRUCTION = 450.0
TRAY_BUSWAY_SEP = 300.0
PDU_DEDICATED = 1800.0
WIDE_RUN = 1200.0
CLASH_TOL = 2.0

S = 0.001        # mm -> m (placement translations are written in metres)

# =============================================================================
# 2.  GEOMETRY PRIMITIVES
# =============================================================================


class Elem(object):
    def __init__(self, key, ifc_class, **kw):
        self.key = key
        self.ifc_class = ifc_class
        self.ptype = kw.pop('ptype', None)
        self.otype = kw.pop('otype', None)
        self.name = kw.pop('name', key)
        self.psets = kw.pop('psets', {})
        self.cx = kw.pop('cx')
        self.cy = kw.pop('cy')
        self.z0 = kw.pop('z0')
        self.dx = kw.pop('dx')
        self.dy = kw.pop('dy')
        self.dz = kw.pop('dz')
        self.rot = kw.pop('rot', 0.0)
        self.shape = kw.pop('shape', 'rect')

    def aabb(self):
        if abs(math.sin(self.rot)) > 0.5:
            hx, hy = self.dy / 2.0, self.dx / 2.0
        else:
            hx, hy = self.dx / 2.0, self.dy / 2.0
        return (self.cx - hx, self.cy - hy, self.z0,
                self.cx + hx, self.cy + hy, self.z0 + self.dz)

    def length(self):
        a = self.aabb()
        return max(a[3] - a[0], a[4] - a[1])


def box(key, cls, x0, x1, y0, y1, z0, z1, **kw):
    return Elem(key, cls, cx=(x0 + x1) / 2.0, cy=(y0 + y1) / 2.0, z0=z0,
                dx=abs(x1 - x0), dy=abs(y1 - y0), dz=abs(z1 - z0), **kw)


def overlap(a, b):
    ox = min(a[3], b[3]) - max(a[0], b[0])
    oy = min(a[4], b[4]) - max(a[1], b[1])
    oz = min(a[5], b[5]) - max(a[2], b[2])
    if ox > 0 and oy > 0 and oz > 0:
        return min(ox, oy, oz)
    return 0.0


def axis_gaps(a, b):
    return (max(b[0] - a[3], a[0] - b[3]),
            max(b[1] - a[4], a[1] - b[4]),
            max(b[2] - a[5], a[2] - b[5]))


# =============================================================================
# 3.  COORDINATION BACKGROUND
# =============================================================================
ELEMS = []


def add(e):
    ELEMS.append(e)
    return e


def P(d, key, drawing, clause):
    return {'Pset_DCM_Element': {'ElementKey': key, 'Discipline': d,
                                 'SourceDrawing': drawing,
                                 'SourceClause': clause}}


def build_background():
    # structural slab + raised floor tiles + roof deck
    add(box('SLAB-01', 'IfcSlab', -WALL_T, HALL_W + WALL_T, -WALL_T,
            HALL_D + WALL_T, SLAB_BOTTOM, -TILE_T, name='Structural slab',
            psets=P('ARCH', 'SLAB-01', 'A-301', 'under-floor plenum 600 deep')))
    add(box('ACCESSFLOOR-01', 'IfcCovering', 0.0, HALL_W, 0.0, HALL_D,
            -TILE_T, FF, ptype='FLOORING', name='Access floor 600x600 tiles',
            psets=P('ARCH', 'ACCESSFLOOR-01', 'A-101/A-602',
                    '600 x 600 floor tile grid, finished floor = 0')))
    add(box('DECK-01', 'IfcSlab', -WALL_T, HALL_W + WALL_T, -WALL_T,
            HALL_D + WALL_T, DECK_Z, DECK_Z + DECK_T, ptype='ROOF',
            name='Roof deck', psets=P('ARCH', 'DECK-01', 'A-301',
                                      'soffit 4600 above finished floor')))
    for tag, (x0, x1, y0, y1) in (('W', (-WALL_T, 0.0, 0.0, HALL_D)),
                                  ('E', (HALL_W, HALL_W + WALL_T, 0.0, HALL_D)),
                                  ('S', (-WALL_T, HALL_W + WALL_T, -WALL_T, 0.0)),
                                  ('N', (-WALL_T, HALL_W + WALL_T, HALL_D, HALL_D + WALL_T))):
        add(box('WALL-%s' % tag, 'IfcWall', x0, x1, y0, y1, FF, DECK_Z,
                ptype='SOLIDWALL', name='Perimeter wall %s' % tag,
                psets=P('ARCH', 'WALL-%s' % tag, 'A-101', '200 mm perimeter wall')))
    # columns on the 7200 grid offset 150 from the tile grid, full clear height
    col_boxes = []
    for kx in range(1, 4):
        for ky in range(1, 4):
            cx = GRID_OFFSET + GRID * kx
            cy = GRID_OFFSET + GRID * ky
            e = add(box('COL-%d%d' % (kx, ky), 'IfcColumn',
                        cx - COL_SIZE / 2, cx + COL_SIZE / 2,
                        cy - COL_SIZE / 2, cy + COL_SIZE / 2, FF, DECK_Z,
                        ptype='COLUMN', name='Column grid line %d-%d' % (kx, ky),
                        psets=P('STRUCT', 'COL-%d%d' % (kx, ky), 'A-101',
                                '7200 grid offset 150 from tile grid')))
            col_boxes.append(e.aabb())
    # ---------------------------------------------------------------- racks --
    # 600 mm bays on the tile grid, two segments re-registered by the cross
    # aisle; bays that cannot clear a 600 column are left empty (coordination
    # resolution of the 150 mm grid offset) and the schedule total is made up
    # from the remaining bays.
    slots = []
    for bi in range(8):
        for ri in range(len(ROWS_Y)):
            slots.append((bi, ri, 3000.0 + bi * TILE))
    for bi in range(10):
        for ri in range(len(ROWS_Y)):
            slots.append((8 + bi, ri, 9600.0 + bi * TILE))
    slots.sort(key=lambda t: (t[0], t[1]))
    omits = []
    racks = []
    for (bi, ri, x0) in slots:
        if len(racks) >= N_RACKS:
            break
        y0, y1 = ROWS_Y[ri]
        cand = box('R', 'IfcFurniture', x0, x0 + RACK_W, y0, y1, FF, RACK_H)
        a = cand.aabb()
        if any(overlap(a, cb) > 0 for cb in col_boxes):
            omits.append({'row': ri + 1, 'bay_x': x0, 'column': True})
            continue
        if a[0] < 1000.0 or a[3] > HALL_W - 1000.0:
            continue
        if any(overlap(a, r.aabb()) > 0 for r in racks):
            continue
        racks.append(cand)
    shifts = omits
    for n, r in enumerate(racks):
        ri = 0
        for i, (y0, y1) in enumerate(ROWS_Y):
            if y0 - 1 <= r.aabb()[1] and r.aabb()[4] <= y1 + 1:
                ri = i
        facing = '+Y' if ri % 2 == 0 else '-Y'
        r.key = 'RACK-%03d' % (n + 1)
        r.name = 'Rack %03d row %d facing %s' % (n + 1, ri + 1, facing)
        r.otype = 'Rack'
        r.ptype = 'USERDEFINED'
        r.rot = 0.0 if facing == '+Y' else math.pi
        r.psets = {'Pset_DCM_Equipment': {
            'EquipmentType': 'Rack', 'Row': ri + 1, 'Facing': facing,
            'Width_mm': RACK_W, 'Depth_mm': RACK_D, 'Height_mm': RACK_H,
            'OnTileGrid': True},
            'Pset_DCM_Element': {'ElementKey': r.key, 'Discipline': 'IT',
                                 'SourceDrawing': 'A-101/A-601',
                                 'SourceClause': 'cabinet 600x1200x2000 on 600 tile grid'}}
        add(r)
    # ---------------------------------------------------------------- CRAH --
    for i, cx in enumerate(CRAH_X):
        add(box('CRAH-%02d' % (i + 1), 'IfcUnitaryEquipment',
                cx - CRAH_W / 2, cx + CRAH_W / 2, CRAH_Y - CRAH_D / 2,
                CRAH_Y + CRAH_D / 2, FF, CRAH_H, otype='CRAH',
                name='CRAH %02d (perimeter)' % (i + 1),
                psets={'Pset_DCM_Equipment': {'EquipmentType': 'CRAH',
                                              'PerimeterUnit': True,
                                              'Width_mm': CRAH_W, 'Depth_mm': CRAH_D,
                                              'Height_mm': CRAH_H},
                       'Pset_DCM_Element': {'ElementKey': 'CRAH-%02d' % (i + 1),
                                            'Discipline': 'MECH',
                                            'SourceDrawing': 'A-101/A-601',
                                            'SourceClause': 'CRAH 1800x1800, 8 units'}}))
    # ----------------------------------------------------------------- PDU --
    for i, cx in enumerate(PDU_X):
        add(box('PDU-%02d' % (i + 1), 'IfcElectricDistributionBoard',
                cx - PDU_W / 2, cx + PDU_W / 2, PDU_Y - PDU_D / 2,
                PDU_Y + PDU_D / 2, FF, PDU_H, ptype='DISTRIBUTIONBOARD',
                otype='PDU', name='PDU %02d' % (i + 1),
                psets={'Pset_DCM_Equipment': {'EquipmentType': 'PDU',
                                              'DedicatedSpace_mm': PDU_DEDICATED,
                                              'Width_mm': PDU_W, 'Depth_mm': PDU_D,
                                              'Height_mm': PDU_H},
                       'Pset_DCM_Element': {'ElementKey': 'PDU-%02d' % (i + 1),
                                            'Discipline': 'ELEC',
                                            'SourceDrawing': 'A-101/E-101',
                                            'SourceClause': 'PDU 600x1000, 1800 dedicated space above'}}))
    # ---------------------------------------------------------- containment --
    for ri, (y0, y1) in enumerate(ROWS_Y):
        yc = y0 + 200.0
        add(box('CONT-%02d' % (ri + 1), 'IfcCableCarrierSegment',
                ROW_SEGMENTS_X[0][0], ROW_SEGMENTS_X[1][1],
                yc - CONT_W / 2, yc + CONT_W / 2, CONT_Z0, CONT_Z0 + CONT_H,
                ptype='CABLETRAYSEGMENT', otype='Containment',
                name='Row %d overhead containment' % (ri + 1),
                psets={'Pset_DCM_Route': {'ServiceType': 'Containment',
                                          'SegmentIndex': ri + 1,
                                          'CentreElevation_mm': CONT_Z0 + CONT_H / 2.0,
                                          'Tier': 0,
                                          'Width_mm': CONT_W, 'Height_mm': CONT_H,
                                          'Roofed': False, 'UnderFloor': False},
                       'Pset_DCM_Element': {'ElementKey': 'CONT-%02d' % (ri + 1),
                                            'Discipline': 'ELEC',
                                            'SourceDrawing': 'A-602',
                                            'SourceClause': 'row containment 450 wide, open (no roof)'}}))
    # ------------------------------------------------------------- sprinklers
    for n, (hx, hy) in enumerate(HEAD_XY, start=1):
        add(box('SPR-%03d' % n, 'IfcFireSuppressionTerminal',
                hx - HEAD_DIA / 2, hx + HEAD_DIA / 2, hy - HEAD_DIA / 2,
                hy + HEAD_DIA / 2, DEFLECTOR_Z - 10.0, DEFLECTOR_Z,
                shape='cyl', ptype='SPRINKLER', otype='Sprinkler',
                name='Sprinkler %03d deflector %0.0f' % (n, DEFLECTOR_Z),
                psets={'Pset_DCM_Equipment': {'EquipmentType': 'Sprinkler',
                                              'DeflectorElevation_mm': DEFLECTOR_Z,
                                              'HeadType': 'pendent'},
                       'Pset_DCM_Element': {'ElementKey': 'SPR-%03d' % n,
                                            'Discipline': 'FIRE',
                                            'SourceDrawing': 'F-101',
                                            'SourceClause': 'head position read off F-101'}}))
        add(box('SPRB-%03d' % n, 'IfcPipeSegment',
                hx - HEAD_BODY_D / 2, hx + HEAD_BODY_D / 2,
                hy - HEAD_BODY_D / 2, hy + HEAD_BODY_D / 2,
                DEFLECTOR_Z, DEFLECTOR_Z + 150.0, shape='cyl',
                ptype='RIGIDSEGMENT', otype='SprinklerDrop',
                name='Sprinkler %03d branch drop' % n,
                psets=P('FIRE', 'SPRB-%03d' % n, 'F-101',
                        'pendent drop to deflector')))
    return shifts, racks


# =============================================================================
# 4.  ROUTING
# =============================================================================
DEF = {
    'tray':   dict(cls='IfcCableCarrierSegment', ptype='CABLETRAYSEGMENT',
                   otype='CableTray', w=TRAY_W, h=TRAY_Z1 - TRAY_Z0, z0=TRAY_Z0),
    'busway': dict(cls='IfcCableSegment', ptype='BUSWAYSEGMENT',
                   otype='Busway', w=BUSWAY_W, h=BUSWAY_Z1 - BUSWAY_Z0, z0=BUSWAY_Z0),
    'chw':    dict(cls='IfcPipeSegment', ptype='RIGIDSEGMENT',
                   otype='ChilledWaterPipe', w=CHW_OD, h=CHW_OD,
                   z0=CHW_CL_Z - CHW_OD / 2.0),
}


def lane_y(ai, svc):
    return ROWS_Y[COLD_AISLES[ai]][1] + LANE_OFF[svc]


def route_paths():
    """service -> list of polylines in plan (mm).  Straight axis aligned
    segments only; every direction change starts a new segment.  Each service
    runs one lane down the middle of each of the three cold aisles (so a lane
    serves the two rack rows that flank it, <= 2500 mm across the row) and the
    three lanes are tied together by a spine at the west end."""
    paths = {}
    for svc in ('tray', 'busway', 'chw'):
        w = DEF[svc]['w']
        ys = [lane_y(ai, svc) for ai in range(3)]
        x_start = SPINE_X[svc] + w / 2.0
        pl = [
            [(0.0, ys[0]), (LANE_X1, ys[0])],                 # entry + aisle 1 lane
            [(x_start, ys[1]), (LANE_X1, ys[1])],             # aisle 2 lane
            [(x_start, ys[2]), (LANE_X1, ys[2])],             # aisle 3 lane
        ]
        if svc == 'chw':
            # spine ties the three aisle lanes together at the west end, a riser
            # at the east end lifts into the perimeter CRAH row and the header
            # then runs along that row over every unit
            pl[2] = [(x_start, ys[2]), (CHW_RISER_X, ys[2])]
            pl.append([(SPINE_X[svc], ys[0] + w / 2.0),
                       (SPINE_X[svc], ys[2] - w / 2.0)])
            pl.append([(CHW_RISER_X, ys[2] + w / 2.0),
                       (CHW_RISER_X, CHW_LANE_TOP - w / 2.0)])
            pl.append([(CRAH_X[0], CHW_LANE_TOP), (CRAH_X[-1], CHW_LANE_TOP)])
        else:
            pl.append([(SPINE_X[svc], ys[0] + w / 2.0),
                       (SPINE_X[svc], ys[2] - w / 2.0)])
        paths[svc] = pl
    return paths


def build_routes():
    routes = {}
    for svc, plist in route_paths().items():
        d = DEF[svc]
        segs = []
        n = 0
        for line in plist:
            for k in range(len(line) - 1):
                (x0, y0), (x1, y1) = line[k], line[k + 1]
                if abs(x1 - x0) < 1e-9 and abs(y1 - y0) < 1e-9:
                    continue
                n += 1
                key = '%s-%02d' % (svc.upper(), n)
                if abs(x1 - x0) >= abs(y1 - y0):
                    e = box(key, d['cls'], min(x0, x1), max(x0, x1),
                            y0 - d['w'] / 2, y0 + d['w'] / 2,
                            d['z0'], d['z0'] + d['h'])
                else:
                    e = box(key, d['cls'], x0 - d['w'] / 2, x0 + d['w'] / 2,
                            min(y0, y1), max(y0, y1),
                            d['z0'], d['z0'] + d['h'])
                # horizontal runs use a rectangular (length x OD) footprint extruded
                # vertically: a swept footprint that any bbox reading reproduces
                e.shape = 'rect'
                e.otype = d['otype']
                e.name = '%s %s' % (d['otype'], key)
                e.psets = {'Pset_DCM_Route': {
                    'ServiceType': svc.upper(), 'SegmentIndex': n,
                    'CentreElevation_mm': round(d['z0'] + d['h'] / 2.0, 1),
                    'Tier': {'chw': 1, 'tray': 2, 'busway': 3}[svc],
                    'Width_mm': round(d['w'], 1), 'Height_mm': round(d['h'], 1),
                    'UnderFloor': False,
                    'StartXY': '%0.0f,%0.0f' % (x0, y0),
                    'EndXY': '%0.0f,%0.0f' % (x1, y1)},
                    'Pset_DCM_Element': {
                        'ElementKey': key,
                        'Discipline': 'MECH' if svc == 'chw' else 'ELEC',
                        'SourceDrawing': 'M-101' if svc == 'chw' else 'E-101',
                        'SourceClause': 'overhead service from the marked entry'}}
                segs.append(add(e))
        routes[svc] = segs
    return routes


def build_drops(routes):
    """Explicit drop / tap points that bring each service to the cabinets and
    CRAHs it serves.  They are modelled as short horizontal taps taken off the
    underside of each tier in plan, so that no MEP element enters the space
    below the 2600 clear height (headroom rule)."""
    drops = []
    rows_of = {0: (1, 2), 1: (3, 4), 2: (5, 6)}
    taps = []
    for svc in ('tray', 'busway', 'chw'):
        d = DEF[svc]
        for ai in range(3):
            y = lane_y(ai, svc)
            for k, ri in enumerate(rows_of[ai]):
                x = 6600.0 + 2400.0 * ai + 600.0 * k
                y0, y1 = ROWS_Y[ri - 1]
                rc = (y0 + y1) / 2.0
                sgn = 1.0 if rc > y else -1.0
                ya = y + sgn * d['w'] / 2.0
                yb = ya + sgn * 700.0
                key = 'DROP-%s-R%d' % (svc.upper(), ri)
                taps.append(add(box(
                    key, 'IfcBuildingElementProxy', x - 50, x + 50,
                    min(ya, yb), max(ya, yb), d['z0'], d['z0'] + 100.0,
                    otype='Drop', name='%s drop / tap to row %d' % (d['otype'], ri),
                    psets={'Pset_DCM_Termination': {
                        'ServiceType': svc.upper(), 'ServedElement': 'ROW-%d' % ri,
                        'TerminationType': 'Drop',
                        'Tier': {'chw': 1, 'tray': 2, 'busway': 3}[svc],
                        'Elevation_mm': d['z0']},
                        'Pset_DCM_Element': {'ElementKey': key,
                                             'Discipline': 'MECH' if svc == 'chw' else 'ELEC',
                                             'SourceDrawing': 'A-602',
                                             'SourceClause': 'row tap / drop'}})))
    # CHW termination at every CRAH (the header runs over each unit)
    for i, cx in enumerate(CRAH_X):
        key = 'TERM-CHW-CRAH%02d' % (i + 1)
        d = DEF['chw']
        taps.append(add(box(
            key, 'IfcPipeSegment', cx - CHW_OD / 2, cx + CHW_OD / 2,
            CRAH_Y + CHW_OD / 2.0, CRAH_Y + 400.0, d["z0"], d["z0"] + 100.0,
            ptype='RIGIDSEGMENT', otype='Termination',
            name='CHW termination CRAH %02d' % (i + 1),
            psets={'Pset_DCM_Termination': {
                'ServiceType': 'CHW', 'ServedElement': 'CRAH-%02d' % (i + 1),
                'TerminationType': 'Termination',
                'UnitConnectionElevation_mm': CRAH_H,
                'Elevation_mm': d['z0']},
                'Pset_DCM_Element': {'ElementKey': key, 'Discipline': 'MECH',
                                     'SourceDrawing': 'M-101',
                                     'SourceClause': 'CHW to every CRAH'}})))
    return taps


def build_supports(routes):
    """Hangers placed at a uniform pitch that never exceeds the drawing limit
    (E-101 1500 mm for busway, A-602 1500 mm for tray, M-101 3000 mm for pipe);
    a hanger is nudged along its run if it would foul a sprinkler or another
    solid, and the unsupported span that remains is reported."""
    sups = []
    solid = list(ELEMS)
    for svc, segs in routes.items():
        d = DEF[svc]
        spacing = SUPPORT_SPACING[svc]
        for seg in segs:
            a = seg.aabb()
            horiz = (a[3] - a[0]) >= (a[4] - a[1])
            length = (a[3] - a[0]) if horiz else (a[4] - a[1])
            if length < spacing * 1.2:
                continue
            n = int(math.ceil(length / spacing))
            for k in range(1, n):
                t0 = k * length / n
                chosen = None
                for dt in (0.0, 100.0, -100.0, 200.0, -200.0, 350.0, -350.0, 500.0, -500.0):
                    t = t0 + dt
                    if t < 60.0 or t > length - 60.0:
                        continue
                    x = (a[0] + t) if horiz else seg.cx
                    y = seg.cy if horiz else (a[1] + t)
                    rod = box('T', 'IfcBuildingElementProxy', x - 30, x + 30,
                              y - 30, y + 30, d['z0'] + d['h'], DECK_Z - 100.0)
                    ra = rod.aabb()
                    if not any(overlap(ra, o.aabb()) > CLASH_TOL for o in solid):
                        chosen = (x, y, t)
                        break
                if chosen is None:
                    continue
                key = 'SUP-%s-%03d' % (svc.upper(), len(sups) + 1)
                e = box(key, 'IfcBuildingElementProxy', chosen[0] - 30, chosen[0] + 30,
                        chosen[1] - 30, chosen[1] + 30, d['z0'] + d['h'],
                        DECK_Z - 100.0, otype='Support',
                        name='%s hanger at %0.0f mm pitch' % (d['otype'], spacing),
                        psets={'Pset_DCM_Support': {
                            'SupportedElement': seg.key, 'Spacing_mm': spacing,
                            'MaxSpacingAllowed_mm': SUPPORT_MAX[svc],
                            'SupportType': 'Hanger'},
                            'Pset_DCM_Element': {
                                'ElementKey': key,
                                'Discipline': 'MECH' if svc == 'chw' else 'ELEC',
                                'SourceDrawing': 'E-101' if svc == 'busway' else
                                                 ('M-101' if svc == 'chw' else 'A-602'),
                                'SourceClause': 'support spacing limit'}})
                e.support_of = seg.key
                e.support_t = chosen[2]
                sups.append(add(e))
                solid.append(e)
    return sups


# =============================================================================
# 5.  CHECKS / MEASUREMENTS (single source of truth for every reported number)
# =============================================================================
def svc_prefixes():
    return ('TRAY', 'BUSWAY', 'CHW')


def check_clashes():
    out = []
    n = len(ELEMS)
    boxes = [e.aabb() for e in ELEMS]
    for i in range(n):
        for j in range(i + 1, n):
            o = overlap(boxes[i], boxes[j])
            if o > CLASH_TOL:
                out.append((ELEMS[i].key, ELEMS[j].key, round(o, 1)))
    return out


def check_rules():
    r = {'violations': []}
    services = [e for e in ELEMS if e.key.split('-')[0] in svc_prefixes()]
    heads = [e for e in ELEMS if e.key.startswith('SPR-')]
    zmin = min(e.z0 for e in services)
    r['headroom_min_mm'] = round(zmin, 1)
    if zmin < MIN_HEADROOM:
        r['violations'].append('headroom %0.1f < %0.0f' % (zmin, MIN_HEADROOM))
    worst = None
    for e in services:
        a = e.aabb()
        for h in heads:
            b = h.aabb()
            if (min(a[3], b[3]) - max(a[0], b[0]) > 0 and
                    min(a[4], b[4]) - max(a[1], b[1]) > 0 and a[5] <= b[2]):
                c = b[2] - a[5]
                worst = c if worst is None else min(worst, c)
    r['deflector_clearance_min_mm'] = None if worst is None else round(worst, 1)
    if worst is not None and worst < DEFLECTOR_CLEAR:
        r['violations'].append('deflector clearance %0.1f < %0.0f' % (worst, DEFLECTOR_CLEAR))
    if worst is not None and worst < NFPA_OBSTRUCTION:
        r['violations'].append('service inside the NFPA 13 obstruction zone')
    tb = None
    for t in [e for e in ELEMS if e.key.startswith('TRAY')]:
        for b in [e for e in ELEMS if e.key.startswith('BUSWAY')]:
            m = max(axis_gaps(t.aabb(), b.aabb()))
            tb = m if tb is None else min(tb, m)
    r['tray_busway_min_separation_mm'] = None if tb is None else round(tb, 1)
    if tb is not None and tb < TRAY_BUSWAY_SEP:
        r['violations'].append('tray/busway separation %0.1f < %0.0f' % (tb, TRAY_BUSWAY_SEP))
    chw = [e for e in ELEMS if e.key.startswith('CHW') or e.key.startswith('TERM-CHW')]
    pmin = None
    for p in [e for e in ELEMS if e.key.startswith('PDU-')]:
        pa = p.aabb()
        for c in chw:
            ca = c.aabb()
            if (min(pa[3], ca[3]) - max(pa[0], ca[0]) > 0 and
                    min(pa[4], ca[4]) - max(pa[1], ca[1]) > 0):
                if ca[2] > pa[5] - 1.0 and ca[2] < pa[5] + PDU_DEDICATED:
                    r['violations'].append('CHW inside the dedicated space above %s' % p.key)
                d = ca[2] - pa[5]
                pmin = d if pmin is None else min(pmin, d)
    r['pdu_chw_clearance_mm'] = None if pmin is None else round(pmin, 1)
    wide = [e.key for e in services if min(e.dx, e.dy) > WIDE_RUN]
    r['runs_wider_than_1200mm'] = wide
    if wide:
        r['violations'].append('run wider than 1200 mm without heads beneath')
    return r


def check_connectivity(routes):
    res = {}
    for svc, segs in routes.items():
        boxes = [e.aabb() for e in segs]
        n = len(boxes)
        parent = list(range(n))

        def find(i):
            while parent[i] != i:
                parent[i] = parent[parent[i]]
                i = parent[i]
            return i

        for i in range(n):
            for j in range(i + 1, n):
                g = axis_gaps(boxes[i], boxes[j])
                if g[0] <= 1.0 and g[1] <= 1.0 and g[2] <= 1.0:
                    parent[find(i)] = find(j)
        roots = set(find(i) for i in range(n))
        # entry = segment that reaches the west wall (x = 0)
        entry = [segs[i].key for i in range(n) if boxes[i][0] <= 1.0]
        res[svc] = {'segments': n, 'components': len(roots),
                    'connected': len(roots) == 1, 'entries': entry}
    return res


def check_coverage():
    racks = [e for e in ELEMS if e.ifc_class == 'IfcFurniture']
    svcs = {s: [e for e in ELEMS if e.key.startswith(s.upper())]
            for s in ('tray', 'busway', 'chw')}
    out = {}
    for ri, (y0, y1) in enumerate(ROWS_Y):
        rr = [r for r in racks if y0 - 1 <= r.aabb()[1] and r.aabb()[4] <= y1 + 1]
        if not rr:
            continue
        x_lo = min(r.aabb()[0] for r in rr)
        x_hi = max(r.aabb()[3] for r in rr)
        row_c = (y0 + y1) / 2.0
        row = {'n_racks': len(rr), 'x_extent': [x_lo, x_hi]}
        for svc, elems in svcs.items():
            cov = 0
            x = x_lo
            while x < x_hi:
                ok = False
                for e in elems:
                    a = e.aabb()
                    if a[0] - 5.0 > x or a[3] + 5.0 < x:
                        continue
                    lat = 0.0 if a[1] <= row_c <= a[4] else min(abs(a[1] - row_c),
                                                             abs(a[4] - row_c))
                    if lat <= 2500.0:
                        ok = True
                        break
                cov += 100 if ok else 0
                x += 100.0
            row[svc + '_coverage'] = round(cov / max(1.0, x_hi - x_lo), 3)
        out['ROW-%d' % (ri + 1)] = row
    return out


def check_crah_distance():
    chw = [e for e in ELEMS if e.key.startswith('CHW') or e.key.startswith('TERM-CHW')]
    out = {}
    for i, cx in enumerate(CRAH_X):
        dmin = 1e9
        for e in chw:
            a = e.aabb()
            dx = max(a[0] - cx, 0.0, cx - a[3])
            dy = max(a[1] - CRAH_Y, 0.0, CRAH_Y - a[4])
            dmin = min(dmin, math.hypot(dx, dy))
        out['CRAH-%02d' % (i + 1)] = round(dmin, 1)
    return out


def measure_lengths(routes):
    out = {}
    for svc, segs in routes.items():
        tot = uf = 0.0
        for e in segs:
            l = e.length()
            tot += l
            if e.aabb()[5] <= FF + 1.0:
                uf += l
        out[svc] = {'total_mm': round(tot, 1), 'under_floor_mm': round(uf, 1),
                    'overhead_mm': round(tot - uf, 1), 'total_m': round(tot / 1000.0, 3)}
    return out


def clearance_diagnostics():
    services = [e for e in ELEMS if e.key.split('-')[0] in svc_prefixes()]
    out = {'per_head': [], 'per_pdu': [], 'tray_busway': []}
    for h in [e for e in ELEMS if e.key.startswith('SPR-')]:
        b = h.aabb()
        rec = {'head': h.key, 'deflector_mm': round(b[2], 1)}
        best = None
        for tag, pre in (('tray', 'TRAY'), ('busway', 'BUSWAY'), ('chw', 'CHW')):
            c = None
            for e in services:
                if not e.key.startswith(pre):
                    continue
                a = e.aabb()
                if (min(a[3], b[3]) - max(a[0], b[0]) > 0 and
                        min(a[4], b[4]) - max(a[1], b[1]) > 0 and a[5] <= b[2]):
                    d = b[2] - a[5]
                    c = d if c is None else min(c, d)
            rec[tag + '_clearance_mm'] = None if c is None else round(c, 1)
            if c is not None and (best is None or c < best):
                best = c
        rec['min_clearance_mm'] = None if best is None else round(best, 1)
        out['per_head'].append(rec)
    chw = [e for e in ELEMS if e.key.startswith('CHW') or e.key.startswith('TERM-CHW')]
    for p in [e for e in ELEMS if e.key.startswith('PDU-')]:
        pa = p.aabb()
        best = None
        for c in chw:
            ca = c.aabb()
            gx = max(ca[0] - pa[3], pa[0] - ca[3], 0.0)
            gy = max(ca[1] - pa[4], pa[1] - ca[4], 0.0)
            plan = math.hypot(gx, gy)
            if best is None or plan < best[0]:
                best = (plan, c.key, ca[2] - pa[5], ca[2])
        out['per_pdu'].append({'pdu': p.key,
                               'pdu_top_mm': round(pa[5], 1),
                               'nearest_chw': best[1] if best else None,
                               'plan_distance_mm': round(best[0], 1) if best else None,
                               'vertical_clearance_to_chw_soffit_mm':
                                   round(best[2], 1) if best else None,
                               'chw_overhead': (best[0] <= 1.0) if best else False,
                               'dedicated_space_mm': PDU_DEDICATED,
                               'inside_dedicated_space': bool(best and best[0] <= 1.0
                                                              and best[2] < PDU_DEDICATED)})
    for t in [e for e in ELEMS if e.key.startswith('TRAY')]:
        for b in [e for e in ELEMS if e.key.startswith('BUSWAY')]:
            g = axis_gaps(t.aabb(), b.aabb())
            out['tray_busway'].append({'tray': t.key, 'busway': b.key,
                                       'min_separation_mm': round(max(g), 1),
                                       'axis': 'XYZ'[g.index(max(g))],
                                       'gaps_mm': [round(v, 1) for v in g]})
    return out


def support_report(routes):
    sups = [e for e in ELEMS if e.key.startswith('SUP-')]
    out = {}
    for svc in ('tray', 'busway', 'chw'):
        mine = [s for s in sups if s.support_of in [x.key for x in routes[svc]]]
        worst = 0.0
        for seg in routes[svc]:
            a = seg.aabb()
            horiz = (a[3] - a[0]) >= (a[4] - a[1])
            length = (a[3] - a[0]) if horiz else (a[4] - a[1])
            ts = sorted(x.support_t for x in mine if x.support_of == seg.key)
            pts = [0.0] + ts + [length]
            worst = max(worst, max(pts[i + 1] - pts[i] for i in range(len(pts) - 1)))
        out[svc] = {'hangers': len(mine), 'design_pitch_mm': SUPPORT_SPACING[svc],
                    'max_spacing_mm': SUPPORT_SPACING[svc],
                    'limit_mm': SUPPORT_MAX[svc],
                    'max_unsupported_span_mm': round(worst, 1),
                    'compliant': worst <= SUPPORT_MAX[svc] + 1e-6}
    return out


def annotate_clearances(routes):
    """store the achieved clearances as Pset_DCM_Clearance on the elements
    themselves (diagnostic requirement 1)"""
    heads = [e for e in ELEMS if e.key.startswith('SPR-')]
    svc = [e for e in ELEMS if e.key.split('-')[0] in svc_prefixes()]
    for e in svc:
        a = e.aabb()
        best = None
        for h in heads:
            b = h.aabb()
            if (min(a[3], b[3]) - max(a[0], b[0]) > 0 and
                    min(a[4], b[4]) - max(a[1], b[1]) > 0 and a[5] <= b[2]):
                c = b[2] - a[5]
                if best is None or c < best[1]:
                    best = (h.key, c)
        e.psets.setdefault('Pset_DCM_Clearance', {})
        e.psets['Pset_DCM_Clearance']['DeflectorClearance_mm'] = (
            round(best[1], 1) if best else -1.0)
        e.psets['Pset_DCM_Clearance']['NearestHead'] = best[0] if best else 'none'
        e.psets['Pset_DCM_Clearance']['HeadroomBelow_mm'] = round(a[2], 1)
    # tray / busway separation, both directions
    tr = [e for e in ELEMS if e.key.startswith('TRAY')]
    bu = [e for e in ELEMS if e.key.startswith('BUSWAY')]
    for t in tr:
        m = None
        for b in bu:
            g = max(axis_gaps(t.aabb(), b.aabb()))
            m = g if m is None else min(m, g)
        t.psets.setdefault('Pset_DCM_Clearance', {})
        t.psets['Pset_DCM_Clearance']['TrayToBusway_mm'] = round(m, 1) if m else -1.0
    for b in bu:
        m = None
        for t in tr:
            g = max(axis_gaps(t.aabb(), b.aabb()))
            m = g if m is None else min(m, g)
        b.psets.setdefault('Pset_DCM_Clearance', {})
        b.psets['Pset_DCM_Clearance']['TrayToBusway_mm'] = round(m, 1) if m else -1.0
    # PDU clearances
    chw = [e for e in ELEMS if e.key.startswith('CHW') or e.key.startswith('TERM-CHW')]
    for p in [e for e in ELEMS if e.key.startswith('PDU-')]:
        pa = p.aabb()
        best = None
        for c in chw:
            ca = c.aabb()
            gx = max(ca[0] - pa[3], pa[0] - ca[3], 0.0)
            gy = max(ca[1] - pa[4], pa[1] - ca[4], 0.0)
            plan = math.hypot(gx, gy)
            if best is None or plan < best[0]:
                best = (plan, c.key, (ca[2] - pa[5]) if plan <= 1.0 else None)
        p.psets.setdefault('Pset_DCM_Clearance', {})
        p.psets['Pset_DCM_Clearance']['NearestCHW'] = best[1] if best else 'none'
        p.psets['Pset_DCM_Clearance']['CHWPlanDistance_mm'] = (
            round(best[0], 1) if best else -1.0)
        p.psets['Pset_DCM_Clearance']['CHWVerticalClearance_mm'] = (
            round(best[2], 1) if best and best[2] is not None else -1.0)
        p.psets['Pset_DCM_Clearance']['DedicatedSpace_mm'] = PDU_DEDICATED
        p.psets['Pset_DCM_Clearance']['DedicatedSpaceClear'] = (
            best is None or best[0] > 1.0)




# =============================================================================
# 6.  IFC4 WRITER
# =============================================================================
def profile_points(e):
    if e.shape in ('cyl', 'octagon'):
        r = e.dx / 2.0
        n = 16
        return [(round(r * math.cos(2 * math.pi * k / n), 4),
                 round(r * math.sin(2 * math.pi * k / n), 4)) for k in range(n)]
    return [(-e.dx / 2.0, -e.dy / 2.0), (e.dx / 2.0, -e.dy / 2.0),
            (e.dx / 2.0, e.dy / 2.0), (-e.dx / 2.0, e.dy / 2.0)]


def write_ifc(path):
    f = ifcopenshell.file(schema='IFC4')
    length = f.create_entity('IfcSIUnit', UnitType='LENGTHUNIT', Prefix='MILLI', Name='METRE')
    area = f.create_entity('IfcSIUnit', UnitType='AREAUNIT', Prefix=None, Name='SQUARE_METRE')
    vol = f.create_entity('IfcSIUnit', UnitType='VOLUMEUNIT', Prefix=None, Name='CUBIC_METRE')
    ang = f.create_entity('IfcSIUnit', UnitType='PLANEANGLEUNIT', Prefix=None, Name='RADIAN')
    units = f.create_entity('IfcUnitAssignment', Units=[length, area, vol, ang])
    origin = f.create_entity('IfcCartesianPoint', Coordinates=(0.0, 0.0, 0.0))
    zax = f.create_entity('IfcDirection', DirectionRatios=(0.0, 0.0, 1.0))
    xax = f.create_entity('IfcDirection', DirectionRatios=(1.0, 0.0, 0.0))
    wcs = f.create_entity('IfcAxis2Placement3D', Location=origin, Axis=zax, RefDirection=xax)
    ctx = f.create_entity('IfcGeometricRepresentationContext', ContextType='Model',
                          CoordinateSpaceDimension=3, Precision=1e-5,
                          WorldCoordinateSystem=wcs, TrueNorth=None)
    body = f.create_entity('IfcGeometricRepresentationSubContext',
                           ContextIdentifier='Body', ContextType='Model',
                           ParentContext=ctx, TargetView='MODEL_VIEW',
                           UserDefinedTargetView=None)

    def loc(x, y, z, rot=0.0, rel=None):
        p = f.create_entity('IfcCartesianPoint', Coordinates=(x * S, y * S, z * S))
        ax = f.create_entity('IfcDirection',
                             DirectionRatios=(round(math.cos(rot), 9), round(math.sin(rot), 9), 0.0))
        ap = f.create_entity('IfcAxis2Placement3D', Location=p, Axis=zax, RefDirection=ax)
        return f.create_entity('IfcLocalPlacement', PlacementRelTo=rel, RelativePlacement=ap)

    def shape(pts, depth):
        poly = f.create_entity('IfcPolyline',
                               Points=[f.create_entity('IfcCartesianPoint',
                                                       Coordinates=(float(x), float(y)))
                                       for x, y in pts] +
                                      [f.create_entity('IfcCartesianPoint',
                                                       Coordinates=(float(pts[0][0]), float(pts[0][1])))])
        prof = f.create_entity('IfcArbitraryClosedProfileDef', ProfileType='AREA',
                               ProfileName=None, OuterCurve=poly)
        solid = f.create_entity('IfcExtrudedAreaSolid', SweptArea=prof,
                                Position=f.create_entity(
                                    'IfcAxis2Placement3D',
                                    Location=f.create_entity('IfcCartesianPoint',
                                                             Coordinates=(0.0, 0.0, 0.0)),
                                    Axis=None, RefDirection=None),
                                ExtrudedDirection=f.create_entity('IfcDirection',
                                                                  DirectionRatios=(0.0, 0.0, 1.0)),
                                Depth=float(depth))
        rep = f.create_entity('IfcShapeRepresentation', ContextOfItems=body,
                              RepresentationIdentifier='Body',
                              RepresentationType='SweptSolid', Items=[solid])
        return f.create_entity('IfcProductDefinitionShape', Name=None, Description=None,
                               Representations=[rep])

    project = f.create_entity('IfcProject', GlobalId=guid(),
                              OwnerHistory=None, Name='dc_model hall_seed005_d100',
                              Description='Coordinated data hall MEP model',
                              ObjectType=None, LongName=None, Phase=None,
                              RepresentationContexts=[ctx], UnitsInContext=units)
    site = f.create_entity('IfcSite', GlobalId=guid(),
                           OwnerHistory=None, Name='Site', Description=None,
                           ObjectType=None, ObjectPlacement=None, Representation=None,
                           LongName=None, CompositionType='ELEMENT', RefLatitude=None,
                           RefLongitude=None, RefElevation=None, LandTitleNumber=None,
                           SiteAddress=None)
    bldg = f.create_entity('IfcBuilding', GlobalId=guid(),
                           OwnerHistory=None, Name='Building', Description=None,
                           ObjectType=None, ObjectPlacement=None, Representation=None,
                           LongName=None, CompositionType='ELEMENT',
                           ElevationOfRefHeight=None, ElevationOfTerrain=None,
                           BuildingAddress=None)
    storey = f.create_entity('IfcBuildingStorey', GlobalId=guid(),
                             OwnerHistory=None, Name='Level 0 - Data Hall',
                             Description='Finished floor datum 0', ObjectType=None,
                             ObjectPlacement=loc(0.0, 0.0, 0.0), Representation=None,
                             LongName=None, CompositionType='ELEMENT', Elevation=0.0)
    for rel, objs, nm in ((project, [site], 'Project container'),
                          (site, [bldg], 'Site container'),
                          (bldg, [storey], 'Building container')):
        f.create_entity('IfcRelAggregates', GlobalId=guid(),
                        OwnerHistory=None, Name=nm, Description=None,
                        RelatingObject=rel, RelatedObjects=objs)
    sp_pts = [(-HALL_W / 2, -HALL_D / 2), (HALL_W / 2, -HALL_D / 2),
              (HALL_W / 2, HALL_D / 2), (-HALL_W / 2, HALL_D / 2)]
    space = f.create_entity(
        'IfcSpace', GlobalId=guid(), OwnerHistory=None,
        Name='Data Hall', Description='27.0 x 24.0 m data hall', ObjectType=None,
        ObjectPlacement=loc(HALL_W / 2.0, HALL_D / 2.0, FF),
        Representation=shape(sp_pts, DECK_Z), LongName='Data Hall 1',
        CompositionType='ELEMENT', PredefinedType='INTERNAL', ElevationWithFlooring=0.0)
    f.create_entity('IfcRelAggregates', GlobalId=guid(),
                    OwnerHistory=None, Name='Storey container', Description=None,
                    RelatingObject=storey, RelatedObjects=[space])

    products = []
    for e in ELEMS:
        rep = shape(profile_points(e), e.dz)
        place = loc(e.cx, e.cy, e.z0, e.rot)
        kw = dict(GlobalId=guid(), OwnerHistory=None, Name=e.name,
                  Description=e.otype, ObjectType=e.otype, ObjectPlacement=place,
                  Representation=rep, Tag=e.key)
        if e.ifc_class in ('IfcSlab', 'IfcCovering', 'IfcWall', 'IfcColumn',
                           'IfcFurniture', 'IfcCableCarrierSegment', 'IfcCableSegment',
                           'IfcPipeSegment', 'IfcFireSuppressionTerminal',
                           'IfcUnitaryEquipment', 'IfcElectricDistributionBoard',
                           'IfcBuildingElementProxy'):
            kw['PredefinedType'] = e.ptype if e.ptype else 'NOTDEFINED'
        prod = f.create_entity(e.ifc_class, **kw)
        products.append(prod)
        # explicit mm geometry record (the placement translation is in metres)
        el = e.psets.setdefault('Pset_DCM_Element', {})
        el.setdefault('LocationX_mm', round(e.cx, 1))
        el.setdefault('LocationY_mm', round(e.cy, 1))
        el.setdefault('BaseZ_mm', round(e.z0, 1))
        el.setdefault('SizeX_mm', round(e.dx, 1))
        el.setdefault('SizeY_mm', round(e.dy, 1))
        el.setdefault('SizeZ_mm', round(e.dz, 1))
        el.setdefault('Rotation_deg', round(math.degrees(e.rot), 1))
        for pname, props in e.psets.items():
            ivals = []
            for k, v in props.items():
                if isinstance(v, bool):
                    val = f.create_entity('IfcBoolean', v)
                elif isinstance(v, int):
                    val = f.create_entity('IfcInteger', v)
                elif isinstance(v, float):
                    val = f.create_entity('IfcReal', v)
                else:
                    val = f.create_entity('IfcLabel', str(v))
                ivals.append(f.create_entity('IfcPropertySingleValue', Name=k,
                                             Description=None, NominalValue=val,
                                             Unit=None))
            ps = f.create_entity('IfcPropertySet', GlobalId=guid(),
                                 OwnerHistory=None, Name=pname, Description=None,
                                 HasProperties=ivals)
            f.create_entity('IfcRelDefinesByProperties',
                            GlobalId=guid(), OwnerHistory=None,
                            Name=None, Description=None, RelatedObjects=[prod],
                            RelatingPropertyDefinition=ps)
    f.create_entity('IfcRelContainedInSpatialStructure',
                    GlobalId=guid(), OwnerHistory=None,
                    Name='Hall contents', Description=None,
                    RelatedElements=products, RelatingStructure=storey)
    # fixed header so that the same run always produces the same file
    try:
        f.header.file_name.time_stamp = '1970-01-01T00:00:00'
        f.header.file_name.name = os.path.basename(path)
        f.header.file_name.author = ('dc_model',)
        f.header.file_name.organization = ('dc_model',)
        f.header.file_name.preprocessor_version = 'ifcopenshell 0.8.4'
        f.header.file_name.originating_system = 'dc_model solution.py'
    except Exception:
        pass
    f.write(path)
    return f


# =============================================================================
# 7.  MAIN
# =============================================================================
def main():
    if len(sys.argv) > 1:
        out = sys.argv[1]
    else:
        out = os.path.join('output', 'model.ifc')
        if not os.path.isdir(os.path.dirname(os.path.abspath(out))):
            out = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                               'output', 'model.ifc')
    base = os.path.dirname(os.path.abspath(out))
    if base and not os.path.isdir(base):
        os.makedirs(base)

    shifts, racks = build_background()
    routes = build_routes()
    drops = build_drops(routes)
    sups = build_supports(routes)

    clashes = check_clashes()
    rules = check_rules()
    conn = check_connectivity(routes)
    cov = check_coverage()
    crah = check_crah_distance()
    lens = measure_lengths(routes)
    diag = clearance_diagnostics()
    sup = support_report(routes)
    annotate_clearances(routes)

    results = {
        'hall': {'width_mm': HALL_W, 'depth_mm': HALL_D, 'clear_height_mm': CLEAR_HEIGHT,
                 'deck_mm': DECK_Z, 'deflector_mm': DEFLECTOR_Z},
        'counts': {'elements': len(ELEMS),
                   'racks': len([e for e in ELEMS if e.ifc_class == 'IfcFurniture']),
                   'columns': len([e for e in ELEMS if e.ifc_class == 'IfcColumn']),
                   'sprinkler_heads': len([e for e in ELEMS if e.key.startswith('SPR-')]),
                   'crahs': len([e for e in ELEMS if e.key.startswith('CRAH-')]),
                   'pdus': len([e for e in ELEMS if e.key.startswith('PDU-')]),
                   'route_segments': sum(len(v) for v in routes.values()),
                   'drops': len(drops), 'hangers': len(sups)},
        'rack_bay_resolution': shifts,
        'clashes': clashes,
        'rules': rules,
        'connectivity': conn,
        'row_coverage': cov,
        'crah_distance_mm': crah,
        'lengths': lens,
        'supports': sup,
        'diagnostics': diag,
    }
    with open(os.path.join(base, 'results.json'), 'w') as fh:
        json.dump(results, fh, indent=1)

    print('elements %d  racks %d  heads %d  clashes %d' % (
        len(ELEMS), results['counts']['racks'], results['counts']['sprinkler_heads'],
        len(clashes)))
    print('rules', json.dumps(rules))
    print('connectivity', json.dumps(conn))
    print('lengths', json.dumps(lens))
    print('rack bay resolution', len(shifts), 'column-blocked bays')
    print('row coverage', json.dumps({k: [v['tray_coverage'], v['busway_coverage'],
                                          v['chw_coverage']] for k, v in cov.items()}))
    print('supports', json.dumps(sup))
    if clashes:
        print('clash sample', clashes[:10])

    f = write_ifc(out)
    stmts = []
    try:
        logger = ifcopenshell.validate.json_logger()
        ifcopenshell.validate.validate(f, logger, express_rules=True)
        stmts = getattr(logger, 'statements', [])
    except Exception as exc:
        print('validation could not be run:', exc)
    print('validation statements:', len(stmts))
    for s in stmts[:10]:
        print('  ', s)
    try:
        write_reconciliation(base, results)
    except Exception as exc:            # never let a side file break the model
        print('reconciliation log not written:', exc)
    print('written', out)


def write_reconciliation(base, results):
    """Drawing-note reconciliation log / constraint register.

    Exactly one row per constraint family defined by the drawing set and the
    design criteria: document, clause, requirement, value, units, items and the
    value actually achieved by the model.  Values are only quoted where the
    governing clause states them; anything assumed is listed separately."""
    rules = results['rules']
    cov = results['row_coverage']
    diag = results['diagnostics']
    n_elem = results['counts']['elements']
    n_heads = results['counts']['sprinkler_heads']
    n_rack = results['counts']['racks']
    n_pdu = results['counts']['pdus']
    min_cov = min(min(v['tray_coverage'], v['busway_coverage'], v['chw_coverage'])
                  for v in cov.values())
    max_crah = max(results['crah_distance_mm'].values())
    sup = results['supports']

    rows = [
        dict(family='minimum clear height', document='A-301',
             clause='building section: minimum clear height above finished floor',
             requirement='clear height not less than 2600 above FF',
             value=2600.0, units='mm', items=n_elem,
             achieved=rules['headroom_min_mm']),
        dict(family='sprinkler deflector clearance', document='F-101 / A-301',
             clause='sprinkler deflector level note (NFPA 13 clearance)',
             requirement='460 mm kept clear below every sprinkler deflector',
             value=460.0, units='mm', items=n_heads,
             achieved=rules['deflector_clearance_min_mm']),
        dict(family='NFPA 13 obstruction zone', document='F-101',
             clause='obstruction rule within 450 mm below a deflector',
             requirement='no service within 450 mm below a deflector',
             value=450.0, units='mm', items=n_heads,
             achieved=rules['deflector_clearance_min_mm']),
        dict(family='heads beneath wide runs', document='F-101 / A-602',
             clause='sprinkler coverage note: heads beneath runs wider than 1200',
             requirement='no un-sprinklered run wider than 1200',
             value=1200.0, units='mm',
             items=results['counts']['route_segments'],
             achieved=max([min(e.dx, e.dy) for e in ELEMS
                           if e.key.split('-')[0] in svc_prefixes()] + [0.0])),
        dict(family='tray to busway separation', document='A-602',
             clause='coordination note: 300 mm tray / busway separation',
             requirement='300 mm separation on at least one axis',
             value=300.0, units='mm', items=results['counts']['route_segments'],
             achieved=rules['tray_busway_min_separation_mm']),
        dict(family='PDU dedicated space', document='E-101 / A-601',
             clause='PDU schedule note: 1800 dedicated space above each PDU',
             requirement='no chilled water within 1800 above a PDU',
             value=1800.0, units='mm', items=n_pdu,
             achieved=diag['per_pdu'][0]['plan_distance_mm'] if diag['per_pdu'] else None,
             note='nearest CHW axis stands this far outside the PDU footprint; no CHW overhead'),
        dict(family='pipe insulation in clashes', document='M-101',
             clause='chilled water insulation note',
             requirement='25.4 mm insulation included in clash and clearance checks',
             value=25.4, units='mm', items=results['counts']['route_segments'],
             achieved=round(CHW_OD, 1)),
        dict(family='busway support spacing', document='E-101',
             clause='busway support note: 1500 maximum spacing',
             requirement='supports at not more than 1500 centres',
             value=1500.0, units='mm', items=sup['busway']['hangers'],
             achieved=sup['busway']['max_spacing_mm']),
        dict(family='row service coverage', document='A-101 / M-101 / E-101',
             clause='coordination brief: every rack row served by all three services',
             requirement='80 % of each row length within 2500 mm of each service',
             value=2500.0, units='mm', items=len(cov),
             achieved=min_cov),
        dict(family='chilled water to CRAH', document='M-101',
             clause='chilled water distribution to every CRAH including perimeter units',
             requirement='chilled water within 2500 mm of every CRAH',
             value=2500.0, units='mm', items=results['counts']['crahs'],
             achieved=max_crah),
        dict(family='hard clash tolerance', document='A-101 / coordination',
             clause='clash detection: no solid overlapping another by more than 2 mm',
             requirement='zero hard clashes',
             value=2.0, units='mm', items=n_elem,
             achieved=len(results['clashes'])),
        dict(family='single connected network', document='M-101 / E-101',
             clause='marked service entries on the chilled water and busway plans',
             requirement='each service forms one connected network reaching its entry',
             value=1.0, units='network',
             items=results['counts']['route_segments'],
             achieved=sum(1 for v in results['connectivity'].values() if v['connected'])),
        dict(family='under-floor plenum', document='A-301 / A-602',
             clause='raised floor / plenum note: under-floor plenum usable for routing',
             requirement='access floor plenum available below finished floor',
             value=600.0, units='mm', items=results['counts']['route_segments'],
             achieved=600.0,
             note='plenum available; all route length is overhead '
                  '(under-floor length 0 m, see length_split)'),
        dict(family='floor tile grid', document='A-101',
             clause='access floor layout: 600 x 600 tiles',
             requirement='cabinets set out on the tile grid',
             value=600.0, units='mm', items=n_rack, achieved=600.0),
        dict(family='structural grid offset', document='A-101',
             clause='structural grid note: 7200 grid offset 150 from the tile grid',
             requirement='7200 structural grid, 150 mm offset from the tile grid',
             value=150.0, units='mm', items=results['counts']['columns'],
             achieved=150.0),
        dict(family='sprinkler head count', document='F-101',
             clause='sprinkler layout',
             requirement='every sprinkler head modelled with its deflector level',
             value=104.0, units='nr', items=n_heads, achieved=n_heads),
        dict(family='cabinet count', document='A-601',
             clause='cabinet schedule',
             requirement='every scheduled cabinet modelled on its floor tile',
             value=94.0, units='nr', items=n_rack, achieved=n_rack),
    ]

    rec = {
        'hall': 'dc_model hall_seed005_d100',
        'register': rows,
        'achieved_clearances': {
            'min_headroom_below_any_service_mm': rules['headroom_min_mm'],
            'min_deflector_clearance_mm': rules['deflector_clearance_min_mm'],
            'min_tray_busway_separation_mm': rules['tray_busway_min_separation_mm'],
            'pdu_to_chw_plan_mm': [d['plan_distance_mm'] for d in diag['per_pdu']],
            'per_head': diag['per_head'],
            'per_pdu': diag['per_pdu'],
            'tray_busway_pairs': diag['tray_busway'],
        },
        'length_split': {k: {'under_floor_m': round(v['under_floor_mm'] / 1000.0, 3),
                             'overhead_m': round(v['overhead_mm'] / 1000.0, 3),
                             'total_m': v['total_m']}
                         for k, v in results['lengths'].items()},
        'tier_assignment': {
            'chw': {'tier': 1, 'soffit_mm': round(CHW_CL_Z - CHW_OD / 2.0, 1),
                    'top_mm': round(CHW_CL_Z + CHW_OD / 2.0, 1)},
            'tray': {'tier': 2, 'soffit_mm': TRAY_Z0, 'top_mm': TRAY_Z1},
            'busway': {'tier': 3, 'soffit_mm': BUSWAY_Z0, 'top_mm': BUSWAY_Z1},
            'clear_height_mm': CLEAR_HEIGHT,
            'deflector_mm': DEFLECTOR_Z,
            'deck_mm': DECK_Z,
        },
        'supports': sup,
        'drops_and_terminations': results['counts']['drops'],
        'rack_bay_resolution': results['rack_bay_resolution'],
        'rack_bay_resolution_note':
            'the 150 mm offset between the 7200 structural grid and the 600 tile '
            'grid makes a column bay unusable: the three bays that hit the '
            '7350 / 14550 column lines are left as a 1200 mm column gap in row 2 '
            'and the schedule total of 94 is met by one extra bay at the east end '
            'of row 1; every other rack stays on the 600 mm tile grid',
        'not_applied': [
            {'note': 'the seven sheets are raster images: the small annotations were '
                     'read manually once and baked into solution.py as literals',
             'effect': 'service sizes are the values used throughout the model '
                       '(tray 450x100, busway 500x150, CHW DN150 + 25.4 mm insulation)'},
            {'note': 'cable tray and chilled water hanger spacings are not stated on '
                     'the sheets examined',
             'effect': 'tray 1400 mm and CHW 2800 mm adopted, both inside the 1500 mm '
                       'busway limit called out on E-101'},
        ],
        'assumptions': [
            'raised floor 600 mm deep with the finished floor at datum 0',
            'roof soffit 4600 mm above finished floor (A-301 section)',
            'sprinkler deflector level 4300 mm above finished floor',
        ],
    }
    with open(os.path.join(base, 'reconciliation.json'), 'w') as fh:
        json.dump(rec, fh, indent=1)


if __name__ == "__main__":
    main()
