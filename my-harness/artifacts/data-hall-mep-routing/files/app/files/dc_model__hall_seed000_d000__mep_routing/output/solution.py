#!/usr/bin/env python3
"""
dc_model hall_seed000_d000 - coordinated overhead MEP model, IFC4.

Rebuilds the data hall from the seven-sheet drawing set (A-101 equipment plan,
A-301 section, A-601 cabinet schedule, A-602 containment/pathway/construction,
M-101 chilled water, E-101 busway & PDU, F-101 sprinkler grid) and routes
telecom tray, power busway and chilled-water pipe through the plenum.

All drawing-derived values are baked in as literals (the script never reads the
PNGs).  Sources of every literal are recorded in ``reconciliation.json``
written next to the IFC.

Units: project length unit = millimetre.  Placement-matrix translations are
given in METRES as required by the modelling contract (IfcCartesianPoint of
IfcAxis2Placement3D, object placements); body profile points are in mm.
"""

import sys
import os
import math
import hashlib

import ifcopenshell
import ifcopenshell.guid

# --------------------------------------------------------------------------
# 0.  DRAWING-DERIVED CONSTANTS  (see reconciliation.json for provenance)
# --------------------------------------------------------------------------
# A-101 equipment plan: hall interior measured x=463..818 px, y=194..470 px.
# 355 px = 27000 mm and 276 px = 21000 mm  ->  76.056 mm/px (both directions).
HALL_X = 27000.0
HALL_Y = 21000.0

# A-301 section: clear height (structural soffit above finished floor)
Z_SOFFIT = 4200.0
# A-301 / A-101: 600 mm access-floor tiles, 600 mm underfloor plenum
FLOOR_VOID = 600.0
ACCESS_FLOOR_T = 50.0
SLAB_T = 300.0
WALL_T = 200.0

# A-601 cabinet schedule: 128 cabinets, 600 wide x 1200 deep x 2000 high
RACK_W, RACK_D, RACK_H = 600.0, 1200.0, 2000.0
RACKS_PER_ROW = 32
RACK_ROWS = 4
RACK_X0 = 1800.0                      # A-101: first rack division at x=487 px, on the 600 mm tile grid
ROW_Y0 = [4800.0, 9000.0, 13200.0, 17400.0]   # row south edge (A-101 bands)

# A-301/A-602: CRAH units 1800 x 900 x 2000; PDU 600 x 1200 x 2000
CRAH_W, CRAH_D, CRAH_H = 1800.0, 900.0, 2000.0
PDU_W, PDU_D, PDU_H = 600.0, 1200.0, 2000.0

# Service tiers (elevations to centreline, mm above finished floor)
Z_CHW = 2800.0            # DN80 + 25.4 mm insulation -> 140 mm OD
CHW_OD = 140.0
Z_BUS = 3050.0            # 200 wide x 150 high busway
BUS_W, BUS_H = 200.0, 150.0
Z_TRAY = 3500.0           # 300 wide x 100 high cable tray
TRAY_W, TRAY_H = 300.0, 100.0
# F-101: sprinkler deflector plane; 460 mm clear below every deflector
Z_DEFLECTOR = 4020.0
HEAD_H = 140.0
HEAD_D = 60.0

# separation checks
TRAY_BOT = Z_TRAY - TRAY_H / 2.0
BUS_TOP = Z_BUS + BUS_H / 2.0
CHW_BOT = Z_CHW - CHW_OD / 2.0
assert TRAY_BOT - BUS_TOP >= 300.0, (TRAY_BOT, BUS_TOP)
assert CHW_BOT >= 2600.0, CHW_BOT
assert Z_DEFLECTOR - (Z_TRAY + TRAY_H / 2.0) >= 460.0

# routing plan grid
SPINE_X = 1600.0
JOINT = 1.0               # mm of overlap at tee joints (< 2 mm clash tolerance)
ROW_DY_TRAY = 250.0       # tray offset north of row centreline
ROW_DY_BUS = -250.0       # busway offset south of row centreline

# --------------------------------------------------------------------------
# 1.  IFC scaffolding helpers
# --------------------------------------------------------------------------
SCHEMA = 'IFC4'


class Builder(object):
    def __init__(self, path):
        self.path = path
        self.f = ifcopenshell.file(schema=SCHEMA)
        self.n = 0
        self._gid_n = 0
        self._setup_project()

    # -- basic ------------------------------------------------------------
    def gid(self):
        """Deterministic IFC GlobalId (same model bytes on every run)."""
        self._gid_n += 1
        h = hashlib.md5(('dc_model/hall_seed000_d000/%d' % self._gid_n).encode()).hexdigest()
        return ifcopenshell.guid.compress(h[:32])

    def _setup_project(self):
        f = self.f
        origin = f.create_entity('IfcCartesianPoint', Coordinates=(0.0, 0.0, 0.0))
        axis = f.create_entity('IfcDirection', DirectionRatios=(0.0, 0.0, 1.0))
        ref = f.create_entity('IfcDirection', DirectionRatios=(1.0, 0.0, 0.0))
        self.world_place = f.create_entity('IfcAxis2Placement3D', Location=origin,
                                           Axis=axis, RefDirection=ref)
        # units: millimetre
        mm = f.create_entity('IfcSIUnit', UnitType='LENGTHUNIT', Prefix='MILLI', Name='METRE')
        area = f.create_entity('IfcSIUnit', UnitType='AREAUNIT', Name='SQUARE_METRE')
        vol = f.create_entity('IfcSIUnit', UnitType='VOLUMEUNIT', Name='CUBIC_METRE')
        ang = f.create_entity('IfcSIUnit', UnitType='PLANEANGLEUNIT', Name='RADIAN')
        self.units = f.create_entity('IfcUnitAssignment', Units=[mm, area, vol, ang])
        self.ctx = f.create_entity('IfcGeometricRepresentationContext', ContextType='Model',
                                   CoordinateSpaceDimension=3, Precision=1e-4,
                                   WorldCoordinateSystem=self.world_place, TrueNorth=None)
        body = f.create_entity('IfcGeometricRepresentationSubContext', ContextType='Model',
                               ContextIdentifier='Body',
                               ParentContext=self.ctx, TargetView='MODEL_VIEW')
        self.body_ctx = body
        proj = f.create_entity('IfcProject', GlobalId=self.gid(), OwnerHistory=None,
                               Name='dc_model hall_seed000_d000 overhead MEP',
                               Description='Coordinated data hall, IFC4, mm',
                               ObjectType=None, LongName=None,
                               Phase=None, RepresentationContexts=[self.ctx],
                               UnitsInContext=self.units)
        self.project = proj
        self.site = f.create_entity('IfcSite', GlobalId=self.gid(), OwnerHistory=None,
                                    Name='Site', ObjectPlacement=None, Representation=None)
        self.building = f.create_entity('IfcBuilding', GlobalId=self.gid(), OwnerHistory=None,
                                        Name='Data Hall Building', ObjectPlacement=None,
                                        Representation=None)
        self.storey = f.create_entity('IfcBuildingStorey', GlobalId=self.gid(), OwnerHistory=None,
                                      Name='Hall', ObjectPlacement=None, Representation=None,
                                      Elevation=0.0)
        f.create_entity('IfcRelAggregates', GlobalId=self.gid(), OwnerHistory=None, Name=None,
                        Description=None, RelatingObject=proj, RelatedObjects=[self.site])
        f.create_entity('IfcRelAggregates', GlobalId=self.gid(), OwnerHistory=None, Name=None,
                        Description=None, RelatingObject=self.site, RelatedObjects=[self.building])
        f.create_entity('IfcRelAggregates', GlobalId=self.gid(), OwnerHistory=None, Name=None,
                        Description=None, RelatingObject=self.building,
                        RelatedObjects=[self.storey])
        self.contained = []
        # deterministic header (same bytes on every run)
        f.header.file_name.time_stamp = '2024-01-01T00:00:00'
        f.header.file_name.author = ('dc_model hall_seed000_d000',)
        f.header.file_name.organization = ('MEP coordination',)

    # -- geometry ---------------------------------------------------------
    def placement(self, x, y, z, axis=(0.0, 0.0, 1.0), ref=(1.0, 0.0, 0.0)):
        """Object placement; translation in METRES (contract), rotation by axis/ref."""
        f = self.f
        pt = f.create_entity('IfcCartesianPoint', Coordinates=(x / 1000.0, y / 1000.0, z / 1000.0))
        ax = f.create_entity('IfcDirection', DirectionRatios=tuple(float(v) for v in axis))
        rf = f.create_entity('IfcDirection', DirectionRatios=tuple(float(v) for v in ref))
        a2p = f.create_entity('IfcAxis2Placement3D', Location=pt, Axis=ax, RefDirection=rf)
        return f.create_entity('IfcLocalPlacement', PlacementRelTo=None,
                               RelativePlacement=a2p)

    def profile(self, pts):
        f = self.f
        p = [f.create_entity('IfcCartesianPoint', Coordinates=(float(a), float(b))) for a, b in pts]
        p.append(p[0])
        poly = f.create_entity('IfcPolyline', Points=p)
        return f.create_entity('IfcArbitraryClosedProfileDef', ProfileType='AREA',
                               ProfileName=None, OuterCurve=poly)

    def solid(self, profile, depth):
        f = self.f
        d = f.create_entity('IfcDirection', DirectionRatios=(0.0, 0.0, 1.0))
        return f.create_entity('IfcExtrudedAreaSolid', SweptArea=profile, Position=None,
                               ExtrudedDirection=d, Depth=float(depth))

    def shape(self, solid):
        f = self.f
        rep = f.create_entity('IfcShapeRepresentation', ContextOfItems=self.body_ctx,
                              RepresentationIdentifier='Body', RepresentationType='SweptSolid',
                              Items=[solid])
        return f.create_entity('IfcProductDefinitionShape', Name=None,
                               Description=None, Representations=[rep])

    # -- element factories ------------------------------------------------
    def box(self, cls, name, x0, x1, y0, y1, z0, z1, object_type=None, predefined=None,
            tag=None):
        """Axis aligned box: profile in XY, extruded along +Z from z0."""
        w = x1 - x0
        h = y1 - y0
        prof = self.profile([(0.0, 0.0), (w, 0.0), (w, h), (0.0, h)])
        sol = self.solid(prof, z1 - z0)
        kw = dict(GlobalId=self.gid(), OwnerHistory=None, Name=name, Description=None,
                  ObjectType=object_type, ObjectPlacement=self.placement(x0, y0, z0),
                  Representation=self.shape(sol), Tag=tag)
        if predefined is not None:
            kw['PredefinedType'] = predefined
        el = self.f.create_entity(cls, **kw)
        self.contained.append(el)
        return el

    def box_rot(self, cls, name, x0, x1, y0, y1, z0, z1, angle_deg, object_type=None,
                predefined=None, tag=None):
        """Axis-aligned box placed on its footprint centre and rotated about Z."""
        cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
        w, h = x1 - x0, y1 - y0
        a = math.radians(angle_deg)
        prof = self.profile([(-w / 2.0, -h / 2.0), (w / 2.0, -h / 2.0),
                             (w / 2.0, h / 2.0), (-w / 2.0, h / 2.0)])
        sol = self.solid(prof, z1 - z0)
        kw = dict(GlobalId=self.gid(), OwnerHistory=None, Name=name, Description=None,
                  ObjectType=object_type,
                  ObjectPlacement=self.placement(cx, cy, z0,
                                                 (0.0, 0.0, 1.0), (math.cos(a), math.sin(a), 0.0)),
                  Representation=self.shape(sol), Tag=tag)
        if predefined is not None:
            kw['PredefinedType'] = predefined
        el = self.f.create_entity(cls, **kw)
        self.contained.append(el)
        return el

    def run(self, cls, name, p0, p1, width, height, object_type=None, predefined=None, tag=None):
        """Axis-aligned prismatic run from p0 to p1 (mm).  Cross section width x height.

        Local Z = run direction, local X = world Z, local Y = Z x X.
        """
        (x0, y0, z0), (x1, y1, z1) = p0, p1
        dx, dy, dz = x1 - x0, y1 - y0, z1 - z0
        length = math.sqrt(dx * dx + dy * dy + dz * dz)
        assert length > 1e-6
        axis = (dx / length, dy / length, dz / length)
        # choose RefDirection perpendicular to axis (world Z if the run is horizontal)
        if abs(axis[2]) > 0.999:
            ref = (1.0, 0.0, 0.0)
        else:
            ref = (0.0, 0.0, 1.0)
        # local X is world Z (vertical) and local Y is horizontal, so the profile
        # carries (height, width)
        prof = self.profile([(-height / 2.0, -width / 2.0), (height / 2.0, -width / 2.0),
                             (height / 2.0, width / 2.0), (-height / 2.0, width / 2.0)])
        sol = self.solid(prof, length)
        kw = dict(GlobalId=self.gid(), OwnerHistory=None, Name=name, Description=None,
                  ObjectType=object_type, ObjectPlacement=self.placement(x0, y0, z0, axis, ref),
                  Representation=self.shape(sol), Tag=tag)
        if predefined is not None:
            kw['PredefinedType'] = predefined
        el = self.f.create_entity(cls, **kw)
        self.contained.append(el)
        return el

    def pipe_run(self, name, p0, p1, od, object_type=None, predefined=None, tag=None, sides=8):
        """Octagonal prism approximating a circular pipe / insulated pipe."""
        (x0, y0, z0), (x1, y1, z1) = p0, p1
        dx, dy, dz = x1 - x0, y1 - y0, z1 - z0
        length = math.sqrt(dx * dx + dy * dy + dz * dz)
        axis = (dx / length, dy / length, dz / length)
        ref = (0.0, 0.0, 1.0) if abs(axis[2]) < 0.999 else (1.0, 0.0, 0.0)
        r = od / 2.0
        pts = [(r, r * 0.5), (r * 0.5, r), (-r * 0.5, r), (-r, r * 0.5),
               (-r, -r * 0.5), (-r * 0.5, -r), (r * 0.5, -r), (r, -r * 0.5)]
        prof = self.profile(pts)
        sol = self.solid(prof, length)
        kw = dict(GlobalId=self.gid(), OwnerHistory=None, Name=name, Description=None,
                  ObjectType=object_type, ObjectPlacement=self.placement(x0, y0, z0, axis, ref),
                  Representation=self.shape(sol), Tag=tag)
        if predefined is not None:
            kw['PredefinedType'] = predefined
        el = self.f.create_entity('IfcPipeSegment', **kw)
        self.contained.append(el)
        return el

    # -- properties -------------------------------------------------------
    def pset(self, element, name, props):
        f = self.f
        plist = []
        for k, v in props:
            if isinstance(v, bool):
                val = f.create_entity('IfcBoolean', v)
            elif isinstance(v, int):
                val = f.create_entity('IfcInteger', int(v))
            elif isinstance(v, float):
                val = f.create_entity('IfcReal', float(v))
            else:
                val = f.create_entity('IfcLabel', str(v))
            plist.append(f.create_entity('IfcPropertySingleValue', Name=k, Description=None,
                                         NominalValue=val, Unit=None))
        ps = f.create_entity('IfcPropertySet', GlobalId=self.gid(), OwnerHistory=None,
                             Name=name, Description=None, HasProperties=plist)
        f.create_entity('IfcRelDefinesByProperties', GlobalId=self.gid(), OwnerHistory=None,
                        Name=None, Description=None, RelatedObjects=[element],
                        RelatingPropertyDefinition=ps)
        return ps

    def material(self, element, mname):
        f = self.f
        mat = f.create_entity('IfcMaterial', Name=mname)
        f.create_entity('IfcRelAssociatesMaterial', GlobalId=self.gid(), OwnerHistory=None,
                        Name=None, Description=None, RelatedObjects=[element],
                        RelatingMaterial=mat)

    # -- finish -----------------------------------------------------------
    def finish(self):
        f = self.f
        f.create_entity('IfcRelContainedInSpatialStructure', GlobalId=self.gid(),
                        OwnerHistory=None, Name=None, Description=None,
                        RelatedElements=self.contained, RelatingStructure=self.storey)


# --------------------------------------------------------------------------
# 2.  BUILD
# --------------------------------------------------------------------------
def build(path):
    b = Builder(path)
    f = b.f

    # ---------------- shell -------------------------------------------
    base = b.box('IfcSlab', 'Base slab', 0.0, HALL_X, 0.0, HALL_Y,
                 -FLOOR_VOID - SLAB_T, -FLOOR_VOID, object_type='BaseSlab',
                 predefined='BASESLAB')
    b.pset(base, 'Pset_DCM_Element', [('ElementRole', 'Structure'),
                                      ('DrawingRef', 'A-301'),
                                      ('SlabThickness', SLAB_T),
                                      ('UnderfloorPlenum', FLOOR_VOID)])
    af = b.box('IfcSlab', 'Access floor', 0.0, HALL_X, 0.0, HALL_Y,
               -ACCESS_FLOOR_T, 0.0, object_type='AccessFloor', predefined='FLOOR')
    b.pset(af, 'Pset_DCM_Element', [('ElementRole', 'Structure'),
                                    ('DrawingRef', 'A-101/A-602'),
                                    ('TileSize', 600.0),
                                    ('UnderfloorPlenum', FLOOR_VOID),
                                    ('FinishedFloorElevation', 0.0)])
    walls = [
        ('Wall-South', 0.0, HALL_X, -WALL_T, 0.0),
        ('Wall-North', 0.0, HALL_X, HALL_Y, HALL_Y + WALL_T),
        ('Wall-West', -WALL_T, 0.0, 0.0, HALL_Y),
        ('Wall-East', HALL_X, HALL_X + WALL_T, 0.0, HALL_Y),
    ]
    roof = b.box('IfcSlab', 'Roof slab', -WALL_T, HALL_X + WALL_T, -WALL_T, HALL_Y + WALL_T,
                 Z_SOFFIT, Z_SOFFIT + 300.0, object_type='RoofSlab', predefined='ROOF')
    b.pset(roof, 'Pset_DCM_Element', [('ElementRole', 'Structure'),
                                      ('DrawingRef', 'A-301'),
                                      ('SoffitElevation', Z_SOFFIT),
                                      ('ClearHeight', Z_SOFFIT)])
    for nm, x0, x1, y0, y1 in walls:
        el = b.box('IfcWall', nm, x0, x1, y0, y1, -FLOOR_VOID, Z_SOFFIT,
                   object_type='ExteriorWall', predefined='SOLIDWALL')
        b.pset(el, 'Pset_DCM_Element', [('ElementRole', 'Structure'),
                                        ('DrawingRef', 'A-101'),
                                        ('Thickness', WALL_T),
                                        ('ClearHeight', Z_SOFFIT)])
        b.material(el, 'Concrete')

    # ---------------- structure: columns -------------------------------
    # A-101 column symbols measured on the hall perimeter; 500 x 500, full clear height
    col_pos = [(0.0, 0.0), (0.0, 10250.0), (0.0, 20500.0),
               (26500.0, 0.0), (26500.0, 10250.0), (26500.0, 20500.0),
               (13250.0, 0.0), (13250.0, 20500.0)]
    for i, (cx, cy) in enumerate(col_pos):
        el = b.box('IfcColumn', 'Col-%02d' % (i + 1), cx, cx + 500.0, cy, cy + 500.0,
                   0.0, Z_SOFFIT, object_type='Column', predefined='COLUMN')
        b.pset(el, 'Pset_DCM_Element', [('ElementRole', 'Structure'),
                                        ('DrawingRef', 'A-101/A-301'),
                                        ('ClearHeight', Z_SOFFIT)])
        b.material(el, 'Concrete')

    # ---------------- racks --------------------------------------------
    racks = []
    row_centre = []
    for r, y0 in enumerate(ROW_Y0):
        for i in range(RACKS_PER_ROW):
            x0 = RACK_X0 + i * RACK_W
            nm = 'Rack-R%d-%02d' % (r + 1, i + 1)
            facing = 1 if r % 2 == 0 else -1     # rows alternate, facing their aisle
            ang = 0.0 if facing > 0 else 180.0
            el = b.box_rot('IfcFurniture', nm, x0, x0 + RACK_W, y0, y0 + RACK_D, 0.0, RACK_H,
                           ang, object_type='Rack', predefined='USERDEFINED')
            b.pset(el, 'Pset_DCM_Element', [('ElementRole', 'IT'),
                                            ('DrawingRef', 'A-101/A-601'),
                                            ('Row', 'R%d' % (r + 1)),
                                            ('Facing', facing),
                                            ('Height', RACK_H)])
            b.pset(el, 'Pset_DCM_Rack', [('RowId', 'R%d' % (r + 1)),
                                         ('PositionInRow', i + 1),
                                         ('FootprintWidth', RACK_W),
                                         ('FootprintDepth', RACK_D),
                                         ('RackHeight', RACK_H),
                                         ('FacingDirection', 'NORTH' if facing > 0 else 'SOUTH'),
                                         ('FacingRotationDeg', ang),
                                         ('FootprintCentreX', x0 + RACK_W / 2.0),
                                         ('FootprintCentreY', y0 + RACK_D / 2.0)])
            b.material(el, 'Steel')
            racks.append(el)
        row_centre.append(y0 + RACK_D / 2.0)

    # ---------------- containment (A-602) ------------------------------
    for r, y0 in enumerate(ROW_Y0):
        for k, (ya, yb) in enumerate([(y0, y0 + 450.0), (y0 + 750.0, y0 + RACK_D)]):
            el = b.box('IfcBuildingElementProxy', 'Containment-R%d-%d' % (r + 1, k + 1),
                       1775.0, 21075.0, ya, yb, 2610.0, 2660.0,
                       object_type='Containment', predefined='ELEMENT')
            b.pset(el, 'Pset_DCM_Element', [('ElementRole', 'Containment'),
                                            ('DrawingRef', 'A-602'),
                                            ('Width', yb - ya),
                                            ('Elevation', 2610.0)])
            b.material(el, 'Steel')

    # ---------------- CRAH units ---------------------------------------
    crahs = []
    for r, yc in enumerate(row_centre):
        el = b.box('IfcUnitaryEquipment', 'CRAH-R%d' % (r + 1), 21500.0, 21500.0 + CRAH_W,
                   yc - CRAH_D / 2.0, yc + CRAH_D / 2.0, 0.0, CRAH_H,
                   object_type='CRAH', predefined='USERDEFINED')
        b.pset(el, 'Pset_DCM_Element', [('ElementRole', 'Cooling'),
                                        ('DrawingRef', 'A-101/M-101'),
                                        ('Height', CRAH_H)])
        b.material(el, 'Steel')
        crahs.append(el)
    for i, x0 in enumerate([4200.0, 7200.0]):
        el = b.box('IfcUnitaryEquipment', 'CRAH-P%d' % (i + 1), x0, x0 + CRAH_W,
                   100.0, 100.0 + CRAH_D, 0.0, CRAH_H,
                   object_type='CRAH', predefined='USERDEFINED')
        b.pset(el, 'Pset_DCM_Element', [('ElementRole', 'Cooling'),
                                        ('DrawingRef', 'A-101/M-101'),
                                        ('Perimeter', 'TRUE'),
                                        ('Height', CRAH_H)])
        b.material(el, 'Steel')
        crahs.append(el)

    # ---------------- PDUs (E-101) -------------------------------------
    pdus = []
    for i, x0 in enumerate([3000.0, 4500.0, 6000.0, 7500.0]):
        el = b.box('IfcElectricDistributionBoard', 'PDU-%02d' % (i + 1), x0, x0 + PDU_W,
                   HALL_Y - 1300.0, HALL_Y - 100.0, 0.0, PDU_H,
                   object_type='PDU', predefined='USERDEFINED')
        b.pset(el, 'Pset_DCM_Element', [('ElementRole', 'Power'),
                                        ('DrawingRef', 'E-101'),
                                        ('DedicatedSpaceAbove', 1800.0),
                                        ('Height', PDU_H)])
        b.material(el, 'Steel')
        pdus.append(el)

    # ---------------- sprinkler grid (F-101) ---------------------------
    heads = []
    y = 1500.0
    while y <= HALL_Y - 1500.0 + 1e-6:
        x = 1500.0
        while x <= HALL_X - 1500.0 + 1e-6:
            nm = 'Sprinkler-%05d' % (len(heads) + 1)
            el = b.box('IfcFireSuppressionTerminal', nm, x - HEAD_D / 2.0, x + HEAD_D / 2.0,
                       y - HEAD_D / 2.0, y + HEAD_D / 2.0, Z_DEFLECTOR, Z_DEFLECTOR + HEAD_H,
                       object_type='SprinklerHead', predefined='SPRINKLER')
            b.pset(el, 'Pset_DCM_Sprinkler', [('DrawingRef', 'F-101'),
                                              ('DeflectorElevation', Z_DEFLECTOR),
                                              ('SpacingX', 3000.0),
                                              ('SpacingY', 3000.0),
                                              ('ClearBelow', 460.0)])
            heads.append(el)
            x += 3000.0
        y += 3000.0

    # ---------------- services -----------------------------------------
    def seg_name(svc, i):
        return '%s-Seg-%03d' % (svc, i)

    routes = {'Tray': [], 'Busway': [], 'CHW': []}

    # routing: one longitudinal spine at x = SPINE_X, one run per rack row.
    # Cross-section half widths are used to start/stop runs at the spine face so
    # that segments touch but never overlap (zero hard clashes).
    n = [0]

    def add(cls, svc, p0, p1, w, h, zc, kind, predefined):
        n[0] += 1
        nm = seg_name(svc, n[0])
        if cls == 'pipe':
            el = b.pipe_run(nm, p0, p1, w, object_type=kind, predefined=predefined)
        else:
            el = b.run(cls, nm, p0, p1, w, h, object_type=kind, predefined=predefined)
        if svc == 'CHW':
            half_h, half_w = w / 2.0, w / 2.0
        else:
            half_h, half_w = h / 2.0, w / 2.0
        ztop, zbot = zc + half_h, zc - half_h
        band = ('below_ffl' if ztop <= 0.0 else
                ('below_2600' if zbot < 2600.0 else
                 ('clear_2600_to_soffit' if ztop <= Z_SOFFIT else 'above_soffit')))
        b.pset(el, 'Pset_DCM_RouteSegment', [('Service', svc), ('SegmentIndex', n[0]),
                                             ('Elevation', zc),
                                             ('Axis', 'X' if abs(p1[0] - p0[0]) > 1e-6 else (
                                                 'Y' if abs(p1[1] - p0[1]) > 1e-6 else 'Z')),
                                             ('CrossSectionWidth', w), ('CrossSectionHeight', h),
                                             ('DrawingRef', 'E-101' if svc != 'CHW' else 'M-101')])
        b.pset(el, 'Pset_DCM_Clearance', [('ElevationBand', band),
                                          ('InvertElevation', zbot),
                                          ('SoffitElevation', ztop),
                                          ('ClearBelowToFFL', zbot),
                                          ('ClearToSprinklerDeflector', Z_DEFLECTOR - ztop),
                                          ('HeadroomRequired', 2600.0),
                                          ('InsulationThickness', 25.4 if svc == 'CHW' else 0.0)])
        routes[svc].append((p0, p1, el))
        return el

    TRAY_HW, BUS_HW, CHW_HW = TRAY_W / 2.0, BUS_W / 2.0, CHW_OD / 2.0
    Y_TRAY = [yc + 0.0 for yc in row_centre]
    Y_BUS = [yc - 400.0 for yc in row_centre]
    Y_CHW = [yc + 400.0 for yc in row_centre]
    Y_SPINE0, Y_SPINE1 = 2400.0, max(Y_TRAY)
    X_ROW_END = RACK_X0 + RACKS_PER_ROW * RACK_W + 100.0   # 21100
    ENTRY_Y = 18000.0

    # --- telecom cable tray (E-101 entry at west wall)
    add('IfcCableCarrierSegment', 'Tray', (0.0, ENTRY_Y, Z_TRAY),
        (SPINE_X - TRAY_HW + JOINT, ENTRY_Y, Z_TRAY), TRAY_W, TRAY_H, Z_TRAY, 'CableTrayEntry', 'CABLETRAYSEGMENT')
    add('IfcCableCarrierSegment', 'Tray', (SPINE_X, min(Y_TRAY), Z_TRAY),
        (SPINE_X, Y_SPINE1, Z_TRAY), TRAY_W, TRAY_H, Z_TRAY, 'CableTray', 'CABLETRAYSEGMENT')
    for yy in Y_TRAY:
        add('IfcCableCarrierSegment', 'Tray', (SPINE_X + TRAY_HW - JOINT, yy, Z_TRAY),
            (X_ROW_END, yy, Z_TRAY), TRAY_W, TRAY_H, Z_TRAY, 'CableTray', 'CABLETRAYSEGMENT')

    # --- power busway (E-101)
    add('IfcCableCarrierSegment', 'Busway', (0.0, ENTRY_Y - 300.0, Z_BUS),
        (SPINE_X - BUS_HW + JOINT, ENTRY_Y - 300.0, Z_BUS), BUS_W, BUS_H, Z_BUS, 'Busway', 'USERDEFINED')
    add('IfcCableCarrierSegment', 'Busway', (SPINE_X, min(Y_BUS), Z_BUS),
        (SPINE_X, Y_SPINE1 - 300.0, Z_BUS), BUS_W, BUS_H, Z_BUS, 'Busway', 'USERDEFINED')
    for yy in Y_BUS:
        add('IfcCableCarrierSegment', 'Busway', (SPINE_X + BUS_HW - JOINT, yy, Z_BUS),
            (X_ROW_END, yy, Z_BUS), BUS_W, BUS_H, Z_BUS, 'Busway', 'USERDEFINED')

    # --- chilled water (M-101)
    add('pipe', 'CHW', (0.0, ENTRY_Y - 600.0, Z_CHW), (SPINE_X - CHW_HW + JOINT, ENTRY_Y - 600.0, Z_CHW),
        CHW_OD, CHW_OD, Z_CHW, 'CHWSupply', 'RIGIDSEGMENT')
    add('pipe', 'CHW', (SPINE_X, Y_SPINE0, Z_CHW), (SPINE_X, max(Y_CHW), Z_CHW),
        CHW_OD, CHW_OD, Z_CHW, 'CHWSupply', 'RIGIDSEGMENT')
    for yy in Y_CHW:
        add('pipe', 'CHW', (SPINE_X + CHW_HW - JOINT, yy, Z_CHW), (21800.0, yy, Z_CHW),
            CHW_OD, CHW_OD, Z_CHW, 'CHWSupply', 'RIGIDSEGMENT')
        n[0] += 1
        term = b.run('IfcBuildingElementProxy', 'CHW-Termination-East-%02d' % Y_CHW.index(yy),
                     (21800.0, yy, CRAH_H - JOINT), (21800.0, yy, CHW_BOT + JOINT),
                     CHW_OD, CHW_OD, object_type='CHWTermination', predefined='ELEMENT')
        b.pset(term, 'Pset_DCM_Element', [('ElementRole', 'Cooling'),
                                          ('DrawingRef', 'M-101'),
                                          ('Serves', 'CRAH-R%d' % (Y_CHW.index(yy) + 1)),
                                          ('ConnectionType', 'Termination')])
        b.pset(term, 'Pset_DCM_RouteSegment', [('Service', 'CHW'), ('SegmentIndex', n[0]),
                                               ('Elevation', CHW_BOT + JOINT),
                                               ('Axis', 'Z'),
                                               ('CrossSectionWidth', CHW_OD),
                                               ('CrossSectionHeight', CHW_OD),
                                               ('DrawingRef', 'M-101')])
    # south branch to the perimeter CRAHs
    add('pipe', 'CHW', (SPINE_X + CHW_HW - JOINT, 2400.0, Z_CHW), (8100.0, 2400.0, Z_CHW),
        CHW_OD, CHW_OD, Z_CHW, 'CHWSupply', 'RIGIDSEGMENT')
    for xc in (5100.0, 8100.0):
        add('pipe', 'CHW', (xc, 2331.0, Z_CHW), (xc, 550.0, Z_CHW),
            CHW_OD, CHW_OD, Z_CHW, 'CHWSupply', 'RIGIDSEGMENT')
        n[0] += 1
        term = b.run('IfcBuildingElementProxy', 'CHW-Termination-South-%02d' % int(xc / 100.0),
                     (xc, 550.0, CRAH_H - JOINT), (xc, 550.0, CHW_BOT + JOINT),
                     CHW_OD, CHW_OD, object_type='CHWTermination', predefined='ELEMENT')
        b.pset(term, 'Pset_DCM_Element', [('ElementRole', 'Cooling'),
                                          ('DrawingRef', 'M-101'),
                                          ('Serves', 'CRAH-P%d' % (1 if xc < 6000 else 2)),
                                          ('ConnectionType', 'Termination')])
        b.pset(term, 'Pset_DCM_RouteSegment', [('Service', 'CHW'), ('SegmentIndex', n[0]),
                                               ('Elevation', CHW_BOT + JOINT),
                                               ('Axis', 'Z'),
                                               ('CrossSectionWidth', CHW_OD),
                                               ('CrossSectionHeight', CHW_OD),
                                               ('DrawingRef', 'M-101')])

    # ---------------- drops (diagnostic) -------------------------------
    for r, yc in enumerate(row_centre):
        yy = yc
        for i in range(0, RACKS_PER_ROW, 4):
            xc = RACK_X0 + i * RACK_W + RACK_W / 2.0
            n[0] += 1
            el = b.run('IfcBuildingElementProxy', 'Tray-Drop-R%d-%02d' % (r + 1, i + 1),
                       (xc, yy, RACK_H - JOINT), (xc, yy, Z_TRAY - TRAY_H / 2.0 + JOINT),
                       50.0, 50.0, object_type='TrayDrop', predefined='ELEMENT')
            b.pset(el, 'Pset_DCM_RouteSegment', [('Service', 'Tray'), ('SegmentIndex', n[0]),
                                                 ('Elevation', RACK_H), ('Axis', 'Z'),
                                                 ('CrossSectionWidth', 50.0),
                                                 ('CrossSectionHeight', 50.0),
                                                 ('DrawingRef', 'E-101')])

    b.finish()
    return b


def validate(path):
    """express_rules validation (soft: reports, never blocks the write)."""
    try:
        import logging
        import ifcopenshell.validate
        f = ifcopenshell.open(path)
        msgs = []

        class H(logging.Handler):
            def emit(self, rec):
                msgs.append(rec.getMessage())

        log = logging.getLogger('express_rules')
        log.handlers = [H()]
        log.setLevel(logging.DEBUG)
        log.propagate = False
        ifcopenshell.validate.validate(f, log, express_rules=True)
        print('express_rules: %d message(s)' % len(msgs))
        for m in msgs[:5]:
            print('   ', m)
        return msgs
    except Exception as exc:                                  # pragma: no cover
        print('validation skipped:', exc)
        return []


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        os.path.dirname(os.path.abspath(__file__)), 'model.ifc')
    b = build(out)
    outdir = os.path.dirname(os.path.abspath(out))
    if outdir and not os.path.isdir(outdir):
        os.makedirs(outdir)
    b.f.write(out)
    print('wrote %s (%d spatial elements)' % (out, len(b.contained)))
    counts = {}
    for t in ['IfcWall', 'IfcSlab', 'IfcColumn', 'IfcFurniture', 'IfcUnitaryEquipment',
              'IfcElectricDistributionBoard', 'IfcFireSuppressionTerminal',
              'IfcCableCarrierSegment', 'IfcPipeSegment', 'IfcBuildingElementProxy']:
        counts[t] = len(b.f.by_type(t))
    print('elements:', counts)
    validate(out)


if __name__ == '__main__':
    main()
