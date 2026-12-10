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
its pipe's id with its place and size (DirectShape.ApplicationId, ApplicationDataId): that is how they are found
again, and how a sleeve that is still right is left as it is."""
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


def _hosts_filter():
    cats = List[BuiltInCategory]()
    for c in HOSTS:
        cats.Add(c)
    return ElementMulticategoryFilter(cats)


def passes(doc, pipe, cache=None):
    """[(host element, kind, t0, t1)]: the pieces of the pipe's centre line inside a wall, roof, floor or ceiling,
    as distances along it. `cache` (a dict the caller keeps for one run) saves reading a host's geometry again for
    every pipe that comes near it."""
    cache = cache if cache is not None else {}
    curve = pipe.Location.Curve
    if not isinstance(curve, Line) or curve.Length < 1e-6:
        return []
    p0, p1 = curve.GetEndPoint(0), curve.GetEndPoint(1)
    box = Outline(XYZ(min(p0.X, p1.X) - 0.1, min(p0.Y, p1.Y) - 0.1, min(p0.Z, p1.Z) - 0.1),
                  XYZ(max(p0.X, p1.X) + 0.1, max(p0.Y, p1.Y) + 0.1, max(p0.Z, p1.Z) + 0.1))
    flt = cache.get("filter")
    if flt is None:
        flt = cache["filter"] = _hosts_filter()
        opt = cache["opt"] = SolidCurveIntersectionOptions()
        opt.ResultType = SolidCurveIntersectionMode.CurveSegmentsInside
    opt, length, out = cache["opt"], curve.Length, []
    for host in FilteredElementCollector(doc).WhereElementIsNotElementType().WherePasses(flt).WherePasses(
            BoundingBoxIntersectsFilter(box)):
        hid = _idv(host.Id)
        info = cache.get(hid)
        if info is None:
            limit = MAX_THROUGH_FT
            try:
                limit = min(limit, 3.0 * host.Width)        # a wall
            except Exception:
                pass
            info = cache[hid] = (_solids(host), limit, _kind(host))
        solids, limit, kind = info
        for s in solids:
            try:
                res = s.IntersectWithCurve(curve, opt)
            except Exception:
                continue
            for k in range(res.SegmentCount):
                seg = res.GetCurveSegment(k)
                t0, t1 = sorted((seg.GetEndPoint(0).DistanceTo(p0), seg.GetEndPoint(1).DistanceTo(p0)))
                if MIN_THROUGH_FT <= t1 - t0 <= limit and t1 - t0 < length - 1e-6:      # through, not along
                    out.append((host, kind, t0, t1))
    return out


class Spec(object):
    """One sleeve that is due: where, how big, and `sig`, the text that tells it from any other."""
    __slots__ = ("pipe", "kind", "bore", "start", "axis", "length", "sig")


def specs(doc, pipes, cache=None):
    """The sleeves the pipes need, as Spec objects (nothing is drawn)."""
    cache = cache if cache is not None else {}
    out = []
    for pipe in pipes:
        if not isinstance(pipe, Pipe) or not pipe.IsValidObject:
            continue
        found = passes(doc, pipe, cache)
        if not found:
            continue
        curve = pipe.Location.Curve
        p0 = curve.GetEndPoint(0)
        axis = (curve.GetEndPoint(1) - p0).Normalize()
        od = pipe.get_Parameter(BuiltInParameter.RBS_PIPE_OUTER_DIAMETER).AsDouble() / IN
        bore = bore_in(od, _insulation_ft(doc, pipe) / IN)
        pid, seen = _idv(pipe.Id), []
        for _host, (bic, kind), t0, t1 in found:
            if any(abs(t0 - a) < 0.02 and abs(t1 - b) < 0.02 for a, b in seen):
                continue                                    # two solids of one panel
            seen.append((t0, t1))
            is_roof = bic == BuiltInCategory.OST_Roofs
            if is_roof and axis.Z < 0.0:                    # the long end of a roof sleeve is the upper one
                a, b = t0 - ROOF_UP_IN * IN, t1 + PAST_IN * IN
            else:
                a, b = span(t0, t1, is_roof)
            sp = Spec()
            sp.pipe, sp.kind, sp.bore, sp.axis, sp.length = pipe, kind, bore, axis, b - a
            sp.start = q = p0 + axis.Multiply(a)
            sp.sig = "{0}|{1:.3f},{2:.3f},{3:.3f}|{4:.3f},{5:.3f},{6:.3f}|{7:.3f}|{8:g}".format(
                pid, q.X, q.Y, q.Z, axis.X, axis.Y, axis.Z, b - a, bore)
            out.append(sp)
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


def text_of(sp):
    return u"Pipe sleeve {0:g}\" x {1:.0f}\" through {2}".format(sp.bore, sp.length / IN, sp.kind)


def draw(doc, wanted):
    """Model the Specs, inside the caller's transaction. Returns [(sleeve element, description)]."""
    made = []
    if not wanted:
        return made
    cat = ElementId(BuiltInCategory.OST_PipeAccessory)
    if not DirectShape.IsValidCategoryId(cat, doc):
        cat = ElementId(BuiltInCategory.OST_GenericModel)
    for sp in wanted:
        try:
            solid = _tube(sp.start, sp.axis, sp.length, 0.5 * sp.bore * IN, (0.5 * sp.bore + WALL_IN) * IN)
            ds = DirectShape.CreateElement(doc, cat)
            shape = List[GeometryObject]()
            shape.Add(solid)
            ds.SetShape(shape)
            ds.Name = u"Pipe sleeve {0:g} in".format(sp.bore)
            ds.ApplicationId = APP_ID
            ds.ApplicationDataId = sp.sig
            text = text_of(sp)
            p = ds.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
            if p is not None and not p.IsReadOnly:          # a tool that owns the sleeve writes its own tag here
                p.Set(text)
        except Exception:
            continue
        made.append((ds, text))
    return made


def _kinds(wanted):
    count = {}
    for sp in wanted:
        count[sp.kind] = count.get(sp.kind, 0) + 1
    return count


def place(doc, pipes):
    """Sleeves for the pipes, inside the caller's transaction. Returns ([(sleeve element, description)],
    {kind: how many})."""
    wanted = specs(doc, pipes)
    made = draw(doc, wanted)
    return made, _kinds(wanted)


def _idv(eid):
    v = getattr(eid, "Value", None)
    return v if v is not None else eid.IntegerValue


def pipe_id_of(sleeve):
    """Id (as text) of the pipe a sleeve was made for."""
    return (sleeve.ApplicationDataId or "").split("|")[0]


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
    """Sleeves for pipes no tool owns, inside the caller's transaction. A sleeve that is still right stays as it is;
    one that is not is deleted, a missing one is made; sleeves whose pipe is gone go too. A pipe whose sleeves belong
    to a unit is left alone.
    Returns {"placed" (new), "same" (left as they were), "count" {kind: n} of all the pipes' sleeves, "removed",
    "kept" (pipes left to their unit's tool), "pipes"}."""
    pipes = [p for p in pipes if isinstance(p, Pipe) and p.IsValidObject]
    by_pipe, old = {}, []
    for s in all_sleeves(doc):
        pid = pipe_id_of(s)
        if of_unit(s):
            by_pipe.setdefault(pid, []).append(None)
            continue
        try:
            alive = doc.GetElement(ElementId(Int64(int(pid)))) is not None
        except Exception:
            alive = False
        if alive:
            by_pipe.setdefault(pid, []).append(s)
        else:
            old.append(s)
    todo, kept, same, cache, new, count = [], 0, 0, {}, [], {}
    for p in pipes:
        have = by_pipe.get(str(_idv(p.Id)), [])
        if None in have:
            kept += 1
            continue
        todo.append(p)
        if remove_only:
            old += have
            continue
        want = dict((sp.sig, sp) for sp in specs(doc, [p], cache))
        for sp in want.values():
            count[sp.kind] = count.get(sp.kind, 0) + 1
        for s in have:
            if want.pop(s.ApplicationDataId, None) is None:
                old.append(s)
            else:
                same += 1
        new += want.values()
    if old:
        ids = List[ElementId]()
        for s in old:
            ids.Add(s.Id)
        doc.Delete(ids)
    made = draw(doc, new)
    return {"placed": len(made), "same": same, "count": count, "removed": len(old), "kept": kept,
            "pipes": len(todo)}


def summary(res, remove_only=False):
    """One or two sentences on what `refresh` did."""
    out = []
    total = res["placed"] + res.get("same", 0)
    if remove_only:
        out.append(u"{0} sleeve(s) removed.".format(res["removed"]))
    elif total:
        out.append(u"{0} sleeve(s) on {1} pipe(s): {2}.".format(total, res["pipes"], u", ".join(
            u"{0} {1}".format(n, k) for k, n in sorted(res["count"].items()))))
        if res.get("same") or res["removed"]:
            out.append(u"{0} new, {1} already right, {2} old removed.".format(
                res["placed"], res.get("same", 0), res["removed"]))
    else:
        out.append(u"No pipe of the {0} passes through a wall, roof, floor or ceiling of this project.".format(
            res["pipes"]) if res["pipes"] else u"No pipes to work on.")
        if res["removed"]:
            out.append(u"{0} old sleeve(s) removed.".format(res["removed"]))
    if res["kept"]:
        out.append(u"{0} pipe(s) belong to a unit: its own tool draws their sleeves.".format(res["kept"]))
    return u" ".join(out)
