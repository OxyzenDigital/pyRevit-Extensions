# -*- coding: utf-8 -*-
"""Which walls of a Room can move out, how far, and moving them: for any tool that has to make a room larger
(docs/LAYOUT_STANDARD.md, step 5).

read()  the room's sides, each with why it cannot move, or how far it can and what that does next door.
move()  moves sides out in a transaction of its own, then reads the room again: anything but the planned outline, or any
        error from Revit, undoes it. Call it only after the user confirmed, inside the tool's TransactionGroup, so that the
        walls and what is placed are one undo step.

An exterior wall never moves: the one limit by rule (the user's). Others stay because Revit or someone holds them: linked,
pinned, in a group, part of another ODI unit, taken by someone else in a shared model. Revit takes along the wall that is
joined end to end in the same line (Side.along), so what holds that one holds the side too; an exterior wall there stays
where it is. A structural wall or one that exists from an earlier phase can move, and Side.ask says so for the question.
Feet. Call in Revit's API context."""

from Autodesk.Revit.DB import (
    BoundingBoxIntersectsFilter,
    BuiltInCategory,
    BuiltInParameter,
    CategoryType,
    CheckoutStatus,
    DirectShape,
    ElementId,
    ElementOnPhaseStatus,
    ElementTransformUtils,
    FailureProcessingResult,
    FailureSeverity,
    FamilyInstance,
    FilteredElementCollector,
    IFailuresPreprocessor,
    MEPCurve,
    Outline,
    SpatialElementBoundaryLocation,
    SpatialElementBoundaryOptions,
    Transaction,
    TransactionStatus,
    Wall,
    WallFunction,
    WorksharingUtils,
    XYZ,
)
from Autodesk.Revit.DB.Architecture import Railing, Stairs
from Autodesk.Revit.DB.Structure import StructuralWallUsage

from odishared import clearance as CL
from odishared import params as P
from odishared import roomoutline as RO
from odishared.ui.fmt import ft_in

LOOK = 12.0                     # ft past a wall that is looked at
KEEP_IN = 44.0                  # least width left in the room next door, inches (IBC 1020.3, corridor)
HIGH = 8.0                      # ft above the floor: what is over it is not in the way
WAYS = ((1.0, 0.0, u"East"), (0.0, 1.0, u"North"), (-1.0, 0.0, u"West"), (0.0, -1.0, u"South"))


class Side(object):
    """One side of a room. a, b: its ends at the finish face (x, y); out: unit vector out of the room; ids: the walls on
    it; along: the walls beyond the room in line with them, which Revit moves too; fixed: why it cannot move, or None;
    limit: how far it can, or None when nothing was found behind it; why: what sets the limit; next: the rooms behind it, which get smaller; grows: other rooms on this side of the same wall, which
    get larger; left: what stands in the wall and does not go with it (pipes, devices that are not hosted); ask: what the
    user has to know about the wall itself (structural, existing)."""

    def __init__(self, index, a, b, ids):
        self.index, self.a, self.b, self.ids = index, a, b, ids
        self.out = RO.outward(a, b)
        self.label = max(WAYS, key=lambda w: w[0] * self.out[0] + w[1] * self.out[1])[2] + u" wall"
        self.fixed, self.limit, self.why = None, None, u""
        self.next, self.grows, self.left, self.ask, self.along = [], [], [], [], []

    def can(self, feet):
        return self.fixed is None and (self.limit is None or feet <= self.limit + 1e-6)

    def effects(self):
        """What else its move does, for the question to the user."""
        out = list(self.ask)
        if self.along:
            out.append(u"the wall in line with it, beyond this room, moves too")
        if self.next:
            out.append(u"{0} gets smaller".format(u", ".join(self.next)))
        if self.grows:
            out.append(u"{0} gets larger too".format(u", ".join(self.grows)))
        if self.left:
            out.append(u"in the wall, and not moved with it: {0}".format(u", ".join(self.left)))
        return u"; ".join(out)


def _val(i):
    return i.Value if hasattr(i, "Value") else i.IntegerValue


def name_of(room):
    p = room.get_Parameter(BuiltInParameter.ROOM_NAME)
    return u"{0} {1}".format(room.Number or u"", (p.AsString() if p is not None else None) or u"").strip() or u"the room"


def _phase(room):
    p = room.get_Parameter(BuiltInParameter.ROOM_PHASE)
    i = p.AsElementId() if p is not None else None
    return i if i is not None and i != ElementId.InvalidElementId else None


def _stands(e, phase):
    if phase is None:
        return True
    try:
        return e.GetPhaseStatus(phase) in (ElementOnPhaseStatus.New, ElementOnPhaseStatus.Existing,
                                           getattr(ElementOnPhaseStatus, "None"))
    except Exception:
        return True


def _loops(room):
    """The room's outlines at the finish faces, [((x, y), ElementId)...], the outer one first. None: one is curved."""
    opt = SpatialElementBoundaryOptions()
    opt.SpatialElementBoundaryLocation = SpatialElementBoundaryLocation.Finish
    out = []
    for loop in room.GetBoundarySegments(opt) or []:
        row = []
        for seg in loop:
            c = seg.GetCurve()
            if c.GetType().Name != "Line":
                return None
            p = c.GetEndPoint(0)
            row.append(((p.X, p.Y), seg.ElementId))
        if len(row) > 2:
            out.append(row)
    out.sort(key=lambda l: -abs(RO.area([p for p, _i in l])))
    return out


def _outline(room):
    """(corners, [ids of each side]). Raises ValueError with a message for the user."""
    if room is None or not room.IsValidObject or room.Area <= 0:
        raise ValueError(u"The room is not enclosed.")
    loops = _loops(room)
    if loops is None:
        raise ValueError(u"The room has a curved wall.")
    got = RO.outline(loops[0]) if loops else None
    if got is None:
        raise ValueError(u"The room's corners are not all square.")
    return got


def _line(w):
    """((x, y), (x, y)): the ends of a straight wall's location line, or None."""
    c = getattr(w.Location, "Curve", None)
    if c is None or c.GetType().Name != "Line":
        return None
    return tuple((c.GetEndPoint(k).X, c.GetEndPoint(k).Y) for k in (0, 1))


def _sideways(line, p):
    """How far p is from the endless line."""
    (x0, y0), (x1, y1) = line
    return abs((p[0] - x0) * (y1 - y0) - (p[1] - y0) * (x1 - x0)) / max(((x1 - x0) ** 2 + (y1 - y0) ** 2) ** 0.5, 1e-9)


def _in_line(doc, ids):
    """The walls joined end to end to these in the same line, and to those in turn: Revit moves them along, but
    for an exterior one (tried in Revit 2027; move() undoes it when any other wall moves)."""
    seen, todo, out = set(_val(i) for i in ids), [doc.GetElement(i) for i in ids], []
    while todo:
        w = todo.pop()
        line = _line(w) if isinstance(w, Wall) else None
        if line is None:
            continue
        for k in (0, 1):
            for e in w.Location.ElementsAtJoin[k] or []:
                if not isinstance(e, Wall) or _val(e.Id) in seen or e.WallType.Function == WallFunction.Exterior:
                    continue
                other = _line(e)
                if other is None or max(_sideways(line, q) for q in other) > (w.Width + e.Width) / 2.0:
                    continue
                seen.add(_val(e.Id))
                out.append(e.Id)
                todo.append(e)
    return out


def _fixed(doc, ids, own):
    """Why a side cannot be moved, or None."""
    for i in ids:
        e = doc.GetElement(i)
        if not isinstance(e, Wall):
            return u"it is in a linked model or is not a wall"
        if e.Pinned:
            return u"it is pinned"
        if e.GroupId != ElementId.InvalidElementId:
            return u"it is in a group"
        if e.WallType.Function == WallFunction.Exterior:
            return u"its type is an exterior wall"
        unit = P.get_text(e, P.UNIT_ID)
        if unit and unit not in own:
            return u"it is part of {0}".format(P.get_text(e, P.UNIT_NAME) or unit)
        if doc.IsWorkshared and WorksharingUtils.GetCheckoutStatus(doc, e.Id) == CheckoutStatus.OwnedByOtherUser:
            return u"someone else is working on it"
    return None


def _ask(doc, ids, phase):
    out = []
    walls = [doc.GetElement(i) for i in ids]
    if [w for w in walls if w.StructuralUsage != StructuralWallUsage.NonBearing]:
        out.append(u"it is a structural wall: check with the engineer")
    if phase is not None:
        old = [w for w in walls if w.CreatedPhaseId != ElementId.InvalidElementId and w.CreatedPhaseId != phase]
        if old:
            out.append(u"it is an existing wall (phase {0})".format(doc.GetElement(old[0].CreatedPhaseId).Name))
    return out


def _corners(bb):
    return [(x, y) for x in (bb.Min.X, bb.Max.X) for y in (bb.Min.Y, bb.Max.Y)]


def _things(doc, pts, z, phase):
    """What stands round the room: [(element, name)]. No doors or windows (they are in walls) and no clearance zones."""
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    box = Outline(XYZ(min(xs) - LOOK, min(ys) - LOOK, z + 0.1), XYZ(max(xs) + LOOK, max(ys) + LOOK, z + HIGH))
    skip = set(_val(ElementId(c)) for c in (BuiltInCategory.OST_Doors, BuiltInCategory.OST_Windows,
                                            BuiltInCategory.OST_CurtainWallPanels, BuiltInCategory.OST_CurtainWallMullions))
    out = []
    for e in FilteredElementCollector(doc).WhereElementIsNotElementType().WherePasses(BoundingBoxIntersectsFilter(box)):
        if not isinstance(e, (FamilyInstance, Wall, MEPCurve, DirectShape, Stairs, Railing)) or e.ViewSpecific:
            continue
        if e.Category is None or e.Category.CategoryType != CategoryType.Model or _val(e.Category.Id) in skip:
            continue
        if getattr(e, "SuperComponent", None) is not None or CL.is_zone(e) or not _stands(e, phase):
            continue
        if e.get_BoundingBox(None) is not None:
            out.append((e, u"a wall" if isinstance(e, Wall) else e.Category.Name.lower()))
    return out


def _tighter(side, feet, why):
    feet = max(0.0, feet)
    if side.limit is None or feet < side.limit:
        side.limit, side.why = feet, why


def _behind(doc, room, side, phase, things, z, keep):
    """Fills in limit, why, next, grows and left: what is behind the side's walls, along all their length."""
    ph = doc.GetElement(phase) if phase is not None else None
    a, o, along = side.a, side.out, (-side.out[1], side.out[0])
    ids = list(side.ids) + side.along
    mine = set(_val(i) for i in ids)
    for i in ids:
        w = doc.GetElement(i)
        th, c = w.Width, w.Location.Curve
        _f, (s0, s1) = RO.span([(c.GetEndPoint(k).X, c.GetEndPoint(k).Y) for k in (0, 1)], a, o)
        n = max(3, int((s1 - s0) / 2.0))
        for k in range(n):
            s = s0 + (s1 - s0) * (k + 0.5) / n
            for f, row in ((th + 0.1, side.next), (-0.1, side.grows)):
                p = XYZ(a[0] + o[0] * f + along[0] * s, a[1] + o[1] * f + along[1] * s, z + 3.0)
                r = doc.GetRoomAtPoint(p, ph) if ph is not None else doc.GetRoomAtPoint(p)
                if r is None or r.Id == room.Id:
                    continue
                if name_of(r) not in row:
                    row.append(name_of(r))
                if f < 0:
                    continue
                free = [x for x in (RO.ray([q for q, _i in l], p.X, p.Y, o[0], o[1]) for l in _loops(r) or []) if x is not None]
                if free:
                    deep = min(free) + 0.1
                    _tighter(side, deep - keep / 12.0, u"{0} behind it is {1} wide and keeps {2}".format(
                        name_of(r), ft_in(deep * 12.0), ft_in(keep)))
        for e, name in things:
            if _val(e.Id) in mine:
                continue
            host = getattr(e, "Host", None)
            if host is not None and _val(host.Id) in mine:
                continue                                    # hosted: goes along
            (f0, f1), (t0, t1) = RO.span(_corners(e.get_BoundingBox(None)), a, o)
            if min(s1, t1) - max(s0, t0) < 0.05 or f1 <= 0.02:
                continue                                    # beside it, or in the room
            if isinstance(e, Wall):
                d = getattr(getattr(e.Location, "Curve", None), "Direction", None)
                if d is not None and abs(d.X * o[0] + d.Y * o[1]) > 0.05:
                    continue                                # runs into it: Revit trims or extends it
                if f0 >= th - 0.05:
                    _tighter(side, f0 - th - keep / 12.0, u"a wall behind it is {0} away".format(ft_in((f0 - th) * 12.0)))
                continue
            if f0 < th - 0.02:
                if name not in side.left:
                    side.left.append(name)
                if f1 > th + 0.02:
                    _tighter(side, 0.0, u"{0} stand through it".format(name))
                continue
            _tighter(side, f0 - th, u"{0} behind it, {1} away".format(name, ft_in((f0 - th) * 12.0)))


def read(doc, room, keep=KEEP_IN, own=()):
    """[Side] of the room, counter-clockwise. keep: least width left next door, inches. own: ODI Unit IDs whose walls may
    move (the unit that is being edited). Raises ValueError with a message for the user."""
    pts, ids = _outline(room)
    phase, z = _phase(room), room.Level.Elevation
    sides = [Side(i, pts[i], pts[(i + 1) % len(pts)], row) for i, row in enumerate(ids)]
    things = _things(doc, pts, z, phase)
    for s in sides:
        s.fixed = _fixed(doc, s.ids, own)
        if s.fixed is None:
            s.along = _in_line(doc, s.ids)
            why = _fixed(doc, s.along, own)
            if why is not None:
                s.fixed = u"the wall in line with it would move too, and {0}".format(why)
        if s.fixed is None:
            s.ask = _ask(doc, list(s.ids) + s.along, phase)
            _behind(doc, room, s, phase, things, z, keep)
    for s in sides:                                          # two sides may be one wall, or face the same way
        alike = [x for x in sides if x is not s and x.out == s.out]
        if alike:
            s.label += u", {0} long".format(ft_in(12.0 * abs((s.b[0] - s.a[0]) * s.out[1] - (s.b[1] - s.a[1]) * s.out[0])))
    return sides


class _AllOrNothing(IFailuresPreprocessor):
    """Warnings are dismissed; an error undoes the move instead of deleting what fails."""

    def PreprocessFailures(self, fa):
        bad = False
        for f in list(fa.GetFailureMessages()):
            if f.GetSeverity() == FailureSeverity.Warning:
                fa.DeleteWarning(f)
            else:
                bad = True
        return FailureProcessingResult.ProceedWithRollBack if bad else FailureProcessingResult.Continue


def move(doc, room, moves, keep=KEEP_IN, own=(), name=u"Move room walls"):
    """moves: [(Side of read(), feet out)]. Returns the sides read again. ValueError (nothing moved) says why not."""
    if doc.IsModifiable:
        raise ValueError(u"The walls were not moved: another change is open.")
    now = read(doc, room, keep, own)                         # as it stands at this moment, not when it was planned
    by = {}
    for s, feet in moves:
        n = now[s.index] if s.index < len(now) else None
        if n is None or not RO.same([s.a, s.b], [n.a, n.b]):
            raise ValueError(u"The walls were not moved: the room has changed. Look at the plan again.")
        if feet <= 0 or not n.can(feet):
            raise ValueError(u"The {0} was not moved {1}: {2}.".format(n.label, ft_in(feet * 12.0), n.fixed or n.why or
                                                                       u"it only moves out"))
        by[n.index] = feet
    if not by:
        return now
    pts = [s.a for s in now]
    want, vec = RO.moved(pts, by), {}
    for i, feet in by.items():
        o = now[i].out
        for eid in now[i].ids:
            if _val(eid) in vec:
                raise ValueError(u"The walls were not moved: one wall is on two sides of the room.")
            vec[_val(eid)] = (eid, XYZ(o[0] * feet, o[1] * feet, 0.0))
    ours = set(vec) | set(_val(x) for i in by for x in now[i].along)
    rest = [(w, _line(w)) for w in FilteredElementCollector(doc).OfClass(Wall) if _val(w.Id) not in ours]
    why = None
    with Transaction(doc, name) as t:
        t.Start()
        opts = t.GetFailureHandlingOptions()
        opts.SetFailuresPreprocessor(_AllOrNothing())
        opts.SetClearAfterRollback(True)
        t.SetFailureHandlingOptions(opts)
        try:
            for eid, v in vec.values():
                ElementTransformUtils.MoveElement(doc, eid, v)
            doc.Regenerate()
            if not RO.same(want, _outline(room)[0]):
                why = u"the other walls did not follow as planned"
            elif [w for w, was in rest if was is not None and (_line(w) is None or max(
                    _sideways(was, q) for q in _line(w)) > 0.01)]:
                why = u"a wall that is not part of it would move too"      # longer or shorter is fine, sideways is not
        except Exception as ex:
            why = u"{0}".format(getattr(ex, "Message", None) or ex)
        if why is not None:
            t.RollBack()
        elif t.Commit() != TransactionStatus.Committed:
            why = u"Revit reported an error"
    if why is not None:
        raise ValueError(u"The walls were not moved: {0}. Move them by hand; the layout follows.".format(why.rstrip(u".")))
    return read(doc, room, keep, own)
