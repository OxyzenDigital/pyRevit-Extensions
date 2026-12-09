# -*- coding: utf-8 -*-
"""Pipe sleeves, for any tool that draws pipes: where a pipe passes through a wall, roof, floor or ceiling (an
insulated panel is one of these), a sleeve is modelled round it.

    from odishared import sleeves
    made, count = sleeves.place(doc, pipes)        # inside your transaction
    # made: [(element, description)], count: {"wall": 2, "roof": 1, ...}

A sleeve is a hollow cylinder (a DirectShape in Pipe Accessories) along the pipe: its bore is the pipe with its
insulation plus CLEAR_IN, rounded up to the next 1/2 in; it reaches PAST_IN out of each face of what it passes through
and ROOF_UP_IN above a roof. It does not cut the host: the opening is the builder's, the sleeve shows where and how
big. A tool that draws pipes marks the sleeves as its own (odishared.params.stamp_unit) and deletes them with its
pipes. Nothing here knows about a particular tool.

For pipes no tool owns there is `refresh` (the "Pipe Sleeves" button): it replaces the sleeves of the given pipes and
removes the ones whose pipe is gone, and leaves a unit's sleeves to the unit's tool. Every sleeve carries APP_ID and
its pipe's id (DirectShape.ApplicationId, ApplicationDataId), which is how they are found again."""
import math

from System import Int64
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

from odishared import params as PM

APP_ID = "ODI.Sleeves"

IN = 1.0 / 12.0
CLEAR_IN = 1.0              # bore: 1/2 in all round the insulated pipe
WALL_IN = 0.125             # sleeve wall
PAST_IN = 1.0               # beyond each face
ROOF_UP_IN = 8.0            # above the roof, for the flashing or boot
MIN_THROUGH_FT = 0.5 * IN   # less than this inside a host is a pipe touching it
MAX_THROUGH_FT = 3.0        # more than this inside a host (or 3 x a wall's thickness) is a pipe run inside it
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
        limit = MAX_THROUGH_FT
        try:
            limit = min(limit, 3.0 * host.Width)            # a wall
        except Exception:
            pass
        for s in _solids(host):
            try:
                res = s.IntersectWithCurve(curve, opt)
            except Exception:
                continue
            for k in range(res.SegmentCount):
                seg = res.GetCurveSegment(k)
                t0, t1 = sorted((seg.GetEndPoint(0).DistanceTo(p0), seg.GetEndPoint(1).DistanceTo(p0)))
                if MIN_THROUGH_FT <= t1 - t0 <= limit and t1 - t0 < curve.Length - 1e-6:   # through, not along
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


def _idv(eid):
    v = getattr(eid, "Value", None)
    return v if v is not None else eid.IntegerValue


def all_sleeves(doc):
    """Every sleeve in the project made by this module."""
    return [e for e in FilteredElementCollector(doc).OfClass(DirectShape) if e.ApplicationId == APP_ID]


def of_unit(sleeve):
    """The sleeve belongs to a unit some tool placed (that tool draws and deletes it)."""
    try:
        return bool(PM.get_text(sleeve, PM.UNIT_ID))
    except Exception:
        return False


def refresh(doc, pipes, remove_only=False):
    """Sleeves for pipes no tool owns, inside the caller's transaction: the old ones of these pipes go, new ones are
    placed; sleeves whose pipe is gone go too. A pipe whose sleeves belong to a unit is left alone.
    Returns {"placed", "count" {kind: n}, "removed", "kept" (pipes left to their unit's tool), "pipes"}."""
    pipes = [p for p in pipes if isinstance(p, Pipe) and p.IsValidObject]
    by_pipe, stale = {}, []
    for s in all_sleeves(doc):
        if of_unit(s):
            by_pipe.setdefault(s.ApplicationDataId, []).append(None)
            continue
        try:
            alive = doc.GetElement(ElementId(Int64(int(s.ApplicationDataId)))) is not None
        except Exception:
            alive = False
        if alive:
            by_pipe.setdefault(s.ApplicationDataId, []).append(s)
        else:
            stale.append(s)
    todo, old, kept = [], list(stale), 0
    for p in pipes:
        have = by_pipe.get(str(_idv(p.Id)), [])
        if None in have:
            kept += 1
            continue
        old += have
        todo.append(p)
    removed = len(old)
    if old:
        ids = List[ElementId]()
        for s in old:
            ids.Add(s.Id)
        doc.Delete(ids)
    made, count = ([], {}) if remove_only else place(doc, todo)
    return {"placed": len(made), "count": count, "removed": removed, "kept": kept, "pipes": len(todo)}


def summary(res, remove_only=False):
    """One or two sentences on what `refresh` did."""
    out = []
    if remove_only:
        out.append(u"{0} sleeve(s) removed.".format(res["removed"]))
    elif res["placed"]:
        out.append(u"{0} sleeve(s) on {1} pipe(s): {2}.".format(res["placed"], res["pipes"], u", ".join(
            u"{0} {1}".format(n, k) for k, n in sorted(res["count"].items()))))
        if res["removed"]:
            out.append(u"{0} old sleeve(s) replaced or removed.".format(res["removed"]))
    else:
        out.append(u"No pipe of the {0} passes through a wall, roof, floor or ceiling of this project.".format(
            res["pipes"]) if res["pipes"] else u"No pipes to work on.")
        if res["removed"]:
            out.append(u"{0} old sleeve(s) removed.".format(res["removed"]))
    if res["kept"]:
        out.append(u"{0} pipe(s) belong to a unit: its own tool draws their sleeves.".format(res["kept"]))
    return u" ".join(out)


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
                ds.ApplicationId = APP_ID
                ds.ApplicationDataId = str(_idv(pipe.Id))
                p = ds.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
                if p is not None and not p.IsReadOnly:      # a tool that owns the sleeve writes its own tag here
                    p.Set(u"Pipe sleeve {0:g}\" x {1:.0f}\" through {2}".format(bore, (b - a) / IN, kind))
            except Exception:
                continue
            made.append((ds, u"Pipe sleeve {0:g}\" x {1:.0f}\" through {2}".format(bore, (b - a) / IN, kind)))
            count[kind] = count.get(kind, 0) + 1
    return made, count
