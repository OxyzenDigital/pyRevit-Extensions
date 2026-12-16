# -*- coding: utf-8 -*-
"""Vents that stand already, drawn by an earlier version or by you: an update never deletes or moves one. This finds
them, says which the drain no longer reaches, and gives them to the planner as something in the way. The rough-in draws
no vents itself. (Revit / IronPython.)

A vent and its drain meet at the top of a tee: the vent's end stands on it, joined or just touching (earlier versions
left it unjoined on purpose, as the boundary between the two systems). Both count as joined here."""

from System import Int64

from Autodesk.Revit.DB import BuiltInCategory, ElementId, FamilyInstance, FilteredElementCollector

from adarestroom import builder as B
from adarestroom import dwv as DWV
from adarestroom import rules as RU
from adarestroom import tiein as TI
from adarestroom import track as TR

IN = B.IN
TOL = 0.02                                               # feet: two ends at one place (1/4")
ROLES = ("dwv_vent", "vent_")
CLEANOUT = "dwv_cleanout"
CATS = (BuiltInCategory.OST_PipeCurves, BuiltInCategory.OST_PipeFitting, BuiltInCategory.OST_PipeAccessory,
        BuiltInCategory.OST_FlexPipeCurves)


def _role(e):
    return B.parse_tag(e)[1] or ""


def _near(c):
    """The pieces joined at connector c."""
    out = []
    try:
        for r in c.AllRefs:
            o = r.Owner
            if o is not None and o.Id != c.Owner.Id and not TI.is_system(o):
                out.append(o)
    except Exception:
        pass
    return out


def _piping(doc, rids):
    from adarestroom import roughread as RR
    return [e for e in FilteredElementCollector(doc).WherePasses(RR.multi(CATS)).WhereElementIsNotElementType()
            if B.parse_tag(e)[0] in rids]


def kept(doc, rids):
    """{id: element} of what an update leaves as it is: the row's vents with the fittings in them, and cleanouts that
    are not in the drain main."""
    mine = _piping(doc, rids)
    out = dict((B.eid_val(e.Id), e) for e in mine if _role(e).startswith(ROLES))
    for e in list(out.values()):                         # reducers Revit put in: tagged as a drain's, or not at all
        for c in TI._pipe_conns(e):
            for o in _near(c):
                if isinstance(o, FamilyInstance) and _role(o) in ("", "dwv_reducer") and \
                        TI._kind(o, ()) == "fitting":
                    out[B.eid_val(o.Id)] = o
    for grp in _cleanouts(mine):
        if not _in_main(grp):
            out.update(grp)
    return out


def _cleanouts(mine):
    """[{id: element}]: the cleanouts among these pieces, each with all its pieces."""
    left = dict((B.eid_val(e.Id), e) for e in mine if _role(e) == CLEANOUT)
    out = []
    while left:
        i, e = left.popitem()
        grp, todo = {i: e}, [e]
        while todo:
            for c in TI._pipe_conns(todo.pop()):
                for o in _near(c):
                    k = B.eid_val(o.Id)
                    if k in left:
                        grp[k] = left.pop(k)
                        todo.append(o)
        out.append(grp)
    return out


def _in_main(grp):
    return any(_role(o).startswith("dwv_") and _role(o) != CLEANOUT
               for e in grp.values() for c in TI._pipe_conns(e) for o in _near(c))


def cleanouts_in_main(doc, rids):
    """How many cleanouts sit in the row's drain main: they go out with it."""
    return len([g for g in _cleanouts(_piping(doc, rids)) if _in_main(g)])


# ---------------------------------------------------------------------------
# Where the vents meet the drain
# ---------------------------------------------------------------------------
def _open(c):
    return not _near(c)


def _at(c, others):
    return any(c.Origin.DistanceTo(o.Origin) < TOL for o in others)


def ends(doc, rids, drain):
    """[[element id, connector id]] of the vents' ends that meet the drain, or should: of the row's own vents, those
    joined to it, standing on it or open downward; and of yours, what rises out of it. drain: the row's drain pieces,
    before they are taken out."""
    mine = set(B.eid_val(e.Id) for e in drain)
    keep, out = kept(doc, rids), set()
    tops = [c for e in drain for c in TI._pipe_conns(e) if _open(c)]
    for i, e in keep.items():
        for c in TI._pipe_conns(e):
            near = [B.eid_val(o.Id) for o in _near(c)]
            if any(k in mine for k in near) or not near and (_at(c, tops) or c.CoordinateSystem.BasisZ.Z < -0.7):
                out.add((i, c.Id))
    for e in drain:
        for c in TI._pipe_conns(e):
            for o in _near(c):
                k = B.eid_val(o.Id)
                if k in mine or k in keep or B.parse_tag(o)[0] or TI._kind(o, ()) not in ("pipe", "fitting", "accessory"):
                    continue
                for q in TI._pipe_conns(o):
                    if q.Origin.DistanceTo(c.Origin) < TOL and (c.CoordinateSystem.BasisZ.Z > 0.7 or
                                                               TI.conn_sys(q) == "vent"):
                        out.add((k, q.Id))
    for c in tops:                                       # yours, standing on a tee without being joined
        if c.CoordinateSystem.BasisZ.Z < 0.7:
            continue
        for o in _at_point(doc, c.Origin):
            k = B.eid_val(o.Id)
            if k not in mine and k not in keep and not B.parse_tag(o)[0]:
                out.update((k, q.Id) for q in TI._pipe_conns(o) if q.Origin.DistanceTo(c.Origin) < TOL)
    return sorted([int(i), int(c)] for i, c in out)


def _at_point(doc, p):
    from Autodesk.Revit.DB import BoundingBoxIntersectsFilter, Outline, XYZ
    from adarestroom import roughread as RR
    d = XYZ(TOL, TOL, TOL)
    return list(FilteredElementCollector(doc).WherePasses(RR.multi(CATS)).WhereElementIsNotElementType()
                .WherePasses(BoundingBoxIntersectsFilter(Outline(p.Subtract(d), p.Add(d)))))


def _connector(doc, end):
    e = doc.GetElement(ElementId(Int64(end[0])))
    return next((c for c in TI._pipe_conns(e) if c.Id == end[1]), None) if e is not None else None


def stored(row):
    m = row.marker()
    return [list(x) for x in (TR.record(m) or {}).get("vents") or ()] if m is not None else []


def store(row, found):
    """Inside a transaction. Keep which vent ends to look at, with those kept before."""
    m = row.marker()
    if m is None:
        return
    rec = dict(TR.record(m) or {})
    now = [x for x in stored(row) if _connector(row.doc, x) is not None]
    rec["vents"] = now + [x for x in found if x not in now]
    TR.set_record(m, rec)


def unjoined(doc, row):
    """[(id, connector)] of the vents the row's drain no longer reaches."""
    found = [(x, _connector(doc, x)) for x in stored(row)]
    found = [(x, c) for x, c in found if c is not None and _open(c)]
    if not found:
        return []
    keep = kept(doc, row.rids)
    tops = [c for e in _piping(doc, row.rids) if B.eid_val(e.Id) not in keep and TI.role_sys(_role(e)) != "vent" and
            _role(e).startswith("dwv_") for c in TI._pipe_conns(e) if _open(c)]
    return [(x[0], c) for x, c in found if not _at(c, tops)]


def checks(doc, row):
    """rules.Check, one per vent (or cleanout) to look at; clicking it selects the piece."""
    out = []
    for i, _c in unjoined(doc, row):
        what = u"Cleanout" if _role(doc.GetElement(ElementId(Int64(i)))) == CLEANOUT else u"Vent"
        ck = RU.Check(False, u"Pipes", u"{0} not joined to the new drain: check it (pipe {1})".format(what, i), "warn")
        ck.element_id = i
        out.append(ck)
    return out


# ---------------------------------------------------------------------------
# For the planner (row inches)
# ---------------------------------------------------------------------------
LIFT = 6.0                                               # in: the foot of a vent that the new tee takes the place of


def line_up(doc, rf, found, points):
    """Stand each wall drain's riser under the vent that stands over it, where one does within the wall: then a tee can
    take the vent's end. Returns the ends (ids of the vents) that line up."""
    out = set()
    for x in found:
        c = _connector(doc, x)
        if c is None or c.CoordinateSystem.BasisZ.Z > -0.99:
            continue
        a, p, z = rf.apz(c.Origin)
        for pt in points:
            if pt.sys != "san" or not pt.in_wall or not 0.0 < z - pt.at[2] < 12.0:
                continue
            d = (a - pt.at[0], p - pt.at[1])
            depth = d[0] * pt.out[0] + d[1] * pt.out[1]
            if abs(d[0] * pt.out[1] - d[1] * pt.out[0]) < 0.12 and abs(depth - pt.depth) < 2.5 and depth > 2.0:
                pt.depth = depth
                out.add(x[0])
    return out


def in_the_way(rf, keep):
    """Planner obstacles of the fittings of kept pieces (roughread.around has the pipes)."""
    out = []
    for i, e in keep.items():
        if TI._kind(e, ()) == "pipe":
            continue
        cons = TI._pipe_conns(e)
        mid = [sum(v) / len(cons) for v in zip(*[rf.apz(c.Origin) for c in cons])] if cons else None
        for c in cons:
            out.append((rf.apz(c.Origin), tuple(mid), c.Radius * 24.0 + 0.5, "vent", "yours:{0}".format(i)))
    return out


def is_vent(doc, i):
    """A pipe of yours in a vent system."""
    e = doc.GetElement(ElementId(Int64(i)))
    return e is not None and any(TI.conn_sys(c) == "vent" for c in TI._pipe_conns(e))


def foot_off(doc, near, keep, over):
    """The obstacles with the vents marked as such (kept: ids; yours by their system), and LIFT off the foot of those in `over` (ids)."""
    vents, names, out = set("yours:{0}".format(i) for i in keep), set("yours:{0}".format(i) for i in over), []
    for a, b, od, s, own in near:
        if own in vents or own.startswith("yours:") and is_vent(doc, int(own[6:])):
            s = "vent"
        if own in names:
            lo, hi = (a, b) if a[2] < b[2] else (b, a)
            if hi[2] - lo[2] <= LIFT + 0.5:
                continue
            a, b = (lo[0], lo[1], lo[2] + LIFT), hi
        out.append((a, b, od, s, own))
    return out


def over(doc, rf, found, at):
    """The open vent end that stands right above a bend at `at` (row inches), or None."""
    p = rf.xyz(at)
    for x in found:
        c = _connector(doc, x)
        if c is None or not _open(c) or c.CoordinateSystem.BasisZ.Z > -0.99:
            continue
        d = c.Origin.Subtract(p)
        if abs(d.X) < TOL and abs(d.Y) < TOL and 0.0 < d.Z < 1.0:
            return c
    return None
