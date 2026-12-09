# -*- coding: utf-8 -*-
"""Pipe sleeves, for any tool that draws pipes: where a pipe passes through a wall, roof, floor or ceiling (an
insulated panel is one of these), a sleeve is modelled round it.

    from odishared import sleeves
    made, count = sleeves.place(doc, pipes)        # inside your transaction
    # made: [(element, description)], count: {"wall": 2, "roof": 1, ...}

A sleeve is a hollow cylinder (a DirectShape in Pipe Accessories) along the pipe: its bore is the pipe with its
insulation plus CLEAR_IN, rounded up to the next 1/2 in; it reaches PAST_IN out of each face of what it passes through
and ROOF_UP_IN above a roof. It does not cut the host: the opening is the builder's, the sleeve shows where and how
big. The caller marks the sleeves as its own and deletes them with its pipes. Nothing here knows about a
particular tool."""
import math

from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BoundingBoxIntersectsFilter,
    BuiltInCategory,
    BuiltInParameter,
    Arc,
    CurveLoop,
    DirectShape,
    ElementId,
    ElementMulticategoryFilter,
    FilteredElementCollector,
    GeometryCreationUtilities,
    GeometryInstance,
    GeometryObject,
    InsulationLiningBase,
    Line,
    Options,
    Outline,
    Plane,
    Solid,
    SolidCurveIntersectionMode,
    SolidCurveIntersectionOptions,
    XYZ,
)
from Autodesk.Revit.DB.Plumbing import Pipe

IN = 1.0 / 12.0
CLEAR_IN = 1.0              # bore: 1/2 in all round the insulated pipe
WALL_IN = 0.125             # sleeve wall
PAST_IN = 1.0               # beyond each face
ROOF_UP_IN = 8.0            # above the roof, for the flashing or boot
MIN_THROUGH_FT = 0.5 * IN   # less than this inside a host is a pipe touching it
HOSTS = (BuiltInCategory.OST_Walls, BuiltInCategory.OST_Roofs, BuiltInCategory.OST_Floors,
         BuiltInCategory.OST_Ceilings)
NAMES = {BuiltInCategory.OST_Walls: u"wall", BuiltInCategory.OST_Roofs: u"roof", BuiltInCategory.OST_Floors: u"floor",
         BuiltInCategory.OST_Ceilings: u"ceiling"}


def bore_in(od_in, insulation_in):
    """Sleeve bore for a pipe: its insulated diameter plus the clearance, up to the next 1/2 in."""
    return math.ceil((od_in + 2.0 * insulation_in + CLEAR_IN) * 2.0 - 1e-9) / 2.0


def span(a, b, is_roof):
    """(start, end) along the pipe of a sleeve for the piece a..b inside a host; z grows from start to end when
    `is_roof` asks for the longer end above (the caller orders a, b upward)."""
    return a - PAST_IN * IN, b + (ROOF_UP_IN if is_roof else PAST_IN) * IN


def _solids(el):
    out = []

    def walk(geom):
        for g in geom or ():
            if isinstance(g, GeometryInstance):
                walk(g.GetInstanceGeometry())
            elif isinstance(g, Solid) and g.Volume > 1e-9:
                out.append(g)
    try:
        walk(el.get_Geometry(Options()))
    except Exception:
        pass
    return out


def _insulation_ft(doc, pipe):
    try:
        for i in InsulationLiningBase.GetInsulationIds(doc, pipe.Id):
            return doc.GetElement(i).Thickness
    except Exception:
        pass
    return 0.0


def _kind(el):
    c = el.Category
    for bic, name in NAMES.items():
        if c is not None and c.Id == ElementId(bic):
            return bic, name
    return None, u"panel"


def passes(doc, pipe):
    """[(host element, kind, t0, t1)]: the pieces of the pipe's centre line inside a wall, roof, floor or ceiling,
    as distances along it."""
    curve = pipe.Location.Curve
    if not isinstance(curve, Line) or curve.Length < 1e-6:
        return []
    p0, p1 = curve.GetEndPoint(0), curve.GetEndPoint(1)
    box = Outline(XYZ(min(p0.X, p1.X) - 0.1, min(p0.Y, p1.Y) - 0.1, min(p0.Z, p1.Z) - 0.1),
                  XYZ(max(p0.X, p1.X) + 0.1, max(p0.Y, p1.Y) + 0.1, max(p0.Z, p1.Z) + 0.1))
    cats = List[BuiltInCategory]()
    for c in HOSTS:
        cats.Add(c)
    opt = SolidCurveIntersectionOptions()
    opt.ResultType = SolidCurveIntersectionMode.CurveSegmentsInside
    out = []
    for host in FilteredElementCollector(doc).WhereElementIsNotElementType().WherePasses(
            ElementMulticategoryFilter(cats)).WherePasses(BoundingBoxIntersectsFilter(box)):
        for s in _solids(host):
            try:
                res = s.IntersectWithCurve(curve, opt)
            except Exception:
                continue
            for k in range(res.SegmentCount):
                seg = res.GetCurveSegment(k)
                t0, t1 = sorted((seg.GetEndPoint(0).DistanceTo(p0), seg.GetEndPoint(1).DistanceTo(p0)))
                if t1 - t0 >= MIN_THROUGH_FT and t1 - t0 < curve.Length - 1e-6:      # through it, not along inside it
                    out.append((host, _kind(host), t0, t1))
    return out


def _tube(p, axis, length, r_in, r_out):
    """Solid of a tube starting at p, along axis."""
    plane = Plane.CreateByNormalAndOrigin(axis, p)
    loops = List[CurveLoop]()
    for rad in (r_out, r_in):
        loop = CurveLoop()
        loop.Append(Arc.Create(plane, rad, 0.0, math.pi))
        loop.Append(Arc.Create(plane, rad, math.pi, 2.0 * math.pi))
        loops.Add(loop)
    return GeometryCreationUtilities.CreateExtrusionGeometry(loops, axis, length)


def place(doc, pipes):
    """Sleeves for the pipes, inside the caller's transaction. Returns ([sleeve elements], {kind: how many})."""
    made, count = [], {}
    cat = ElementId(BuiltInCategory.OST_PipeAccessory)
    if not DirectShape.IsValidCategoryId(cat, doc):
        cat = ElementId(BuiltInCategory.OST_GenericModel)
    for pipe in pipes:
        if not isinstance(pipe, Pipe) or not pipe.IsValidObject:
            continue
        curve = pipe.Location.Curve
        p0 = curve.GetEndPoint(0)
        axis = (curve.GetEndPoint(1) - p0).Normalize()
        od = pipe.get_Parameter(BuiltInParameter.RBS_PIPE_OUTER_DIAMETER).AsDouble() / IN
        bore = bore_in(od, _insulation_ft(doc, pipe) / IN)
        seen = []
        for host, (bic, kind), t0, t1 in passes(doc, pipe):
            if any(abs(t0 - a) < 0.02 and abs(t1 - b) < 0.02 for a, b in seen):
                continue                                    # two solids of one panel
            seen.append((t0, t1))
            is_roof = bic == BuiltInCategory.OST_Roofs
            up = axis.Z >= 0.0                              # the long end of a roof sleeve is the upper one
            if is_roof and not up:
                a, b = t0 - ROOF_UP_IN * IN, t1 + PAST_IN * IN
            else:
                a, b = span(t0, t1, is_roof)
            try:
                solid = _tube(p0 + axis.Multiply(a), axis, b - a, 0.5 * bore * IN, (0.5 * bore + WALL_IN) * IN)
                ds = DirectShape.CreateElement(doc, cat)
                shape = List[GeometryObject]()
                shape.Add(solid)
                ds.SetShape(shape)
                ds.Name = u"Pipe sleeve {0:g} in".format(bore)
                p = ds.get_Parameter(BuiltInParameter.ALL_MODEL_MARK)
                if p is not None and not p.IsReadOnly:
                    p.Set(u"SLV {0:g}\"".format(bore))
            except Exception:
                continue
            made.append((ds, u"Pipe sleeve {0:g}\" x {1:.0f}\" through {2}".format(bore, (b - a) / IN, kind)))
            count[kind] = count.get(kind, 0) + 1
    return made, count
