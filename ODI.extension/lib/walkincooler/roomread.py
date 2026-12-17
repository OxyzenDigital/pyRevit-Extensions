# -*- coding: utf-8 -*-
"""The room a walk-in cooler goes in, read from the model for roomfit.py, and its walls moved when the user allows it.

pick()   the Room and the wall that stays (the reference).
read()   the outline between the wall faces, what stands in the room, its doors, the ceiling, and for every wall
         whether it can move and how far (exterior, bearing, pinned and grouped walls stay; the next room keeps its
         least width; nothing is pushed into).
move()   moves the walls of a roomfit.Fit, then reads the room again: anything but the planned size undoes it.

Call in Revit's API context after builder.bind(). (Revit / IronPython.)"""

import math

from Autodesk.Revit.Exceptions import OperationCanceledException
from Autodesk.Revit.DB import (
    BoundingBoxIntersectsFilter,
    BuiltInCategory,
    BuiltInParameter,
    CategoryType,
    Ceiling,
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
    RevitLinkInstance,
    SpatialElementBoundaryLocation,
    SpatialElementBoundaryOptions,
    Transaction,
    TransactionStatus,
    Wall,
    WallFunction,
    WallKind,
    XYZ,
)
from Autodesk.Revit.DB.Architecture import Railing, Room, RoomTag, Stairs
from Autodesk.Revit.DB.Structure import StructuralWallUsage
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType

from pyrevit import forms

from odishared import clearance as CL
from odishared import placing

from walkincooler import builder as B
from walkincooler import catalog as C
from walkincooler import roomfit as RO

IN = 1.0 / 12.0
AROUND_FT = 6.0                 # how far outside the room is looked at
SOLID = (FamilyInstance, Wall, MEPCurve, DirectShape, Stairs, Railing)
SKIP = (BuiltInCategory.OST_Windows, BuiltInCategory.OST_CurtainWallPanels, BuiltInCategory.OST_CurtainWallMullions,
        BuiltInCategory.OST_StructuralFoundation)
ROUND = ((1.0, 0.0, u"East"), (0.0, 1.0, u"North"), (-1.0, 0.0, u"West"), (0.0, -1.0, u"South"))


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


class _Only(ISelectionFilter):
    def __init__(self, *types):
        self.types = types

    def AllowElement(self, e):
        return isinstance(e, self.types)

    def AllowReference(self, ref, pt):
        return False


def pick(second=False):
    """(Room, reference wall, wall of wing 2 or None) picked in the model; a Room (or its tag) already selected is taken as it is.
    second: the cooler is an L, ask for the wall of wing 2 too. None: Esc at the room, to pick the line of the back
    wall instead (Esc at a wall raises OperationCanceledException)."""
    doc, sel, n = B.doc, B.uidoc.Selection, "3" if second else "2"
    room = placing.selected_room(B.uidoc)
    if room is None:
        with forms.WarningBar(title="1/" + n + "  Pick the ROOM (or its tag) the cooler goes in  -  Esc: pick the line of "
                                    "its back wall instead"):
            try:
                room = doc.GetElement(sel.PickObject(ObjectType.Element, _Only(Room, RoomTag), "Pick the room").ElementId)
            except OperationCanceledException:
                return None
        if isinstance(room, RoomTag):
            room = room.Room
    with forms.WarningBar(title="2/" + n + "  Pick the REFERENCE WALL: it stays, and the cooler's back stands against it"):
        wall = doc.GetElement(sel.PickObject(ObjectType.Element, _Only(Wall), "Pick the reference wall").ElementId)
    if not second:
        return room, wall, None
    with forms.WarningBar(title="3/3  Pick the WALL OF WING 2: it meets the reference wall in the corner the L goes round"):
        other = doc.GetElement(sel.PickObject(ObjectType.Element, _Only(Wall), "Pick the wall of wing 2").ElementId)
    return room, wall, other


def selected():
    """Read of the Room that is selected, its longest wall as the reference; None: no room is selected."""
    room = placing.selected_room(B.uidoc)
    if room is None:
        return None
    rd = read(room)
    sp = rd.space
    on = [i for i, e in enumerate(sp.edges) if e.solid]
    if not on:
        raise ValueError(u"{0} has no wall for the cooler's back.".format(sp.name))
    p = sp.pts
    sp.ref = max(on, key=lambda i: (round(math.hypot(p[(i + 1) % len(p)][0] - p[i][0], p[(i + 1) % len(p)][1] - p[i][1]), 2), -i))
    return rd


def _phase(room):
    try:
        i = room.get_Parameter(BuiltInParameter.ROOM_PHASE).AsElementId()
        return i if i != ElementId.InvalidElementId else None
    except Exception:
        return None


def _stands(e, phase):
    if phase is None:
        return True
    try:
        return e.GetPhaseStatus(phase) in (ElementOnPhaseStatus.New, ElementOnPhaseStatus.Existing,
                                           getattr(ElementOnPhaseStatus, "None"))
    except Exception:
        return True


def _loops(room):
    """[[((x, y), element id)...]...] of the room's outline at the finish faces, the outer loop first. None: curved."""
    opt = SpatialElementBoundaryOptions()
    opt.SpatialElementBoundaryLocation = SpatialElementBoundaryLocation.Finish
    out = []
    for loop in room.GetBoundarySegments(opt) or []:
        pts = []
        for seg in loop:
            c = seg.GetCurve()
            if c.GetType().Name != "Line":
                return None
            p = c.GetEndPoint(0)
            pts.append(((p.X, p.Y), seg.ElementId))
        if len(pts) > 2:
            out.append(pts)
    out.sort(key=lambda l: -abs(_area([p for p, _i in l])))
    return out


def _area(pts):
    return 0.5 * sum(a[0] * b[1] - b[0] * a[1] for a, b in zip(pts, pts[1:] + pts[:1]))


def name_of(room):
    p = room.get_Parameter(BuiltInParameter.ROOM_NAME)
    return u"{0} {1}".format(room.Number or u"", (p.AsString() if p is not None else None) or u"").strip() or u"the room"


class Read(object):
    """space (roomfit.Space), its base frame, and what to watch for changes."""

    def __init__(self):
        self.space = self.room = self.level = None
        self.o = self.ex = self.ey = None
        self.uids = []                  # UniqueId of the first wall of each side, for reference()
        self.watch = set()
        self.box = None

    def to_world(self, p, z=None):
        z = self.level.Elevation if z is None else z
        return XYZ(self.o[0] + p[0] * self.ex[0] + p[1] * self.ey[0], self.o[1] + p[0] * self.ex[1] + p[1] * self.ey[1], z)

    def base(self, x, y):
        v = (x - self.o[0], y - self.o[1])
        return v[0] * self.ex[0] + v[1] * self.ex[1], v[0] * self.ey[0] + v[1] * self.ey[1]

    def vec(self, d):
        return XYZ(d[0] * self.ex[0] + d[1] * self.ey[0], d[0] * self.ex[1] + d[1] * self.ey[1], 0.0)

    def frame(self, fit):
        """(front-left corner, right, back) of the cooler of a Fit, in the model."""
        v = fit.view
        x0, _y0, _x1, y1 = fit.box
        return self.to_world(v.to_base(x0, y1)), self.vec(v.X), self.vec((-v.Y[0], -v.Y[1]))

    def touched(self, doc, changed, gone):
        if any(B.get_id_val(i) in self.watch for i in gone):
            return True
        x0, y0, x1, y1 = self.box
        for i in changed:
            if B.get_id_val(i) in self.watch:
                return True
            e = doc.GetElement(i)
            bb = e.get_BoundingBox(None) if e is not None and e.Category is not None else None
            if bb is not None and bb.Max.X > x0 and bb.Min.X < x1 and bb.Max.Y > y0 and bb.Min.Y < y1:
                return True
        return False


def _rect_of(rd, e):
    """(rect in the base frame, z0, z1 above the level) of an element, tight when it is a rotated family."""
    from walkincooler import reader as RD
    fr = B.CoolerFrame(rd.to_world((0.0, 0.0)), rd.vec((1.0, 0.0)), rd.vec((0.0, 1.0)))
    ext = RD._extents(e, fr)
    if ext is None:
        return None
    q, z0, z1 = ext
    return (q.u0, q.v0, q.u1, q.v1), z0, z1


def _stays(doc, ids):
    """Why the elements of one side cannot be moved, or None."""
    for i in ids:
        e = doc.GetElement(i)
        if e is None or isinstance(e, RevitLinkInstance):
            return u"it is in a linked model"
        if e.Pinned:
            return u"it is pinned"
        if e.GroupId != ElementId.InvalidElementId:
            return u"it is in a group"
        if isinstance(e, Wall):
            if B._parse_cooler_tag(e)[0]:
                return u"it is part of a cooler"
            if e.WallType.Function == WallFunction.Exterior:
                return u"it is an exterior wall"
            if e.StructuralUsage != StructuralWallUsage.NonBearing:
                return u"it is a structural wall"
            if e.WallType.Kind == WallKind.Curtain:
                return u"it is a curtain wall"
        elif e.Category is None or e.Category.Id != ElementId(BuiltInCategory.OST_RoomSeparationLines):
            return u"it is not a wall"
    return None


def _ray(pts, x, y, dx, dy):
    """Distance from (x, y) along (dx, dy) to the nearest side of the closed outline pts, or None."""
    best = None
    for a, b in zip(pts, pts[1:] + pts[:1]):
        ex, ey = b[0] - a[0], b[1] - a[1]
        det = ex * dy - ey * dx
        if abs(det) < 1e-9:
            continue
        ax, ay = a[0] - x, a[1] - y
        t = (ex * ay - ey * ax) / det
        s = (dx * ay - dy * ax) / det
        if t > 0 and -1e-6 <= s <= 1 + 1e-6 and (best is None or t < best):
            best = t
    return best


def _behind(doc, rd, phase, a, b, out, ids, things):
    """(how far the side a-b can move out, why) from the rooms and things behind its walls."""
    z = rd.level.Elevation + 3.0
    limit, why = None, u""
    ph = doc.GetElement(phase) if phase is not None else None
    spans = []
    for i in ids:
        e = doc.GetElement(i)
        th = e.Width if isinstance(e, Wall) else 0.0
        p, q = a, b
        if isinstance(e, Wall) and hasattr(e.Location, "Curve"):                         # the whole wall moves
            p, q = [rd.base(c.X, c.Y) for c in (e.Location.Curve.GetEndPoint(0), e.Location.Curve.GetEndPoint(1))]
            k = 0 if abs(out[0]) > 0.5 else 1
            p = tuple(a[j] if j == k else p[j] for j in (0, 1))
            q = tuple(a[j] if j == k else q[j] for j in (0, 1))
        spans.append((p, q, th))
    for p, q, th in spans:
        ln = math.hypot(q[0] - p[0], q[1] - p[1])
        n = max(3, int(ln / 2.0))
        for j in range(n):
            f = (j + 0.5) / n
            s = (p[0] + (q[0] - p[0]) * f + out[0] * (th + 0.1), p[1] + (q[1] - p[1]) * f + out[1] * (th + 0.1))
            w = rd.to_world(s, z)
            try:
                nb = doc.GetRoomAtPoint(w, ph) if ph is not None else doc.GetRoomAtPoint(w)
            except Exception:
                nb = None
            if nb is None or nb.Id == rd.room.Id:
                continue
            rd.watch.add(B.get_id_val(nb.Id))
            loops = _loops(nb)
            d = rd.vec(out)
            free = min([x for x in (_ray([c for c, _i in l], w.X, w.Y, d.X, d.Y) for l in loops or []) if x is not None] or [1e9])
            if free < 1e8:
                can = max(0.0, free + 0.1 - C.NEIGHBOR_MIN_IN * IN)
                if limit is None or can < limit:
                    limit, why = can, u"{0} behind it is {1} wide and must keep {2:.0f}\"".format(
                        name_of(nb), RO.ft_in(free + 0.1), C.NEIGHBOR_MIN_IN)
        k = 0 if abs(out[0]) > 0.5 else 1
        lo, hi = sorted((p[1 - k], q[1 - k]))
        sgn = out[k]
        face = a[k] + sgn * th
        for name, r in things:
            if min(hi, r[3 - k]) - max(lo, r[1 - k]) < 0.05:
                continue
            near_, far_ = (r[k], r[k + 2]) if sgn > 0 else (-r[k + 2], -r[k])
            if far_ <= sgn * a[k] + 0.02:                                                # on our side of the wall
                continue
            can = near_ - sgn * face
            if -th - 0.05 < can < 0.15:                                                  # on or in the wall: goes with it
                continue
            can = max(0.0, can)
            if limit is None or can < limit:
                limit, why = can, u"{0} behind it is {1} away".format(name, RO.ft_in(can))
    return limit, why


def read(room, wall=None, skip=(), direction=None):
    """Read of the room with `wall` as the reference (direction: its outward (x, y) when the room has the wall on two
    sides). skip: ids (ints) of the cooler's own elements. Raises ValueError with a message for the user."""
    doc = B.doc
    if room is None or not room.IsValidObject or room.Area <= 0:
        raise ValueError(u"The room is not enclosed. Close its walls, then pick it again.")
    loops = _loops(room)
    if loops is None:
        raise ValueError(u"The room has a curved wall. Place the cooler there without a room: draw the line of its back wall.")
    if not loops:
        raise ValueError(u"The room has no boundary.")
    outer = loops[0]
    if _area([p for p, _i in outer]) < 0:
        outer = [(outer[(i + 1) % len(outer)][0], outer[i][1]) for i in range(len(outer) - 1, -1, -1)]
    pts = [p for p, _i in outer]
    keep = RO.square_outline(pts)
    if keep is None:
        raise ValueError(u"The room's corners are not all square. Place the cooler there without a room: draw the line of its back wall.")
    rd = Read()
    rd.room, rd.level = room, room.Level
    a, b = max(((keep[i][0], keep[(i + 1) % len(keep)][0]) for i in range(len(keep))),
               key=lambda s: math.hypot(s[1][0] - s[0][0], s[1][1] - s[0][1]))
    ln = math.hypot(b[0] - a[0], b[1] - a[1])
    ex = ((b[0] - a[0]) / ln, (b[1] - a[1]) / ln)
    ex = max((ex, (-ex[1], ex[0]), (-ex[0], -ex[1]), (ex[1], -ex[0])), key=lambda d: (round(d[0], 4), d[1]))  # nearest to east
    rd.o, rd.ex, rd.ey = keep[0][0], ex, (-ex[1], ex[0])
    base = [rd.base(*p) for p, _i in keep]
    for i in range(len(base)):                                                           # square to the last digit
        j = (i + 1) % len(base)
        k = 0 if abs(base[i][0] - base[j][0]) < abs(base[i][1] - base[j][1]) else 1
        base[j] = tuple(base[i][m] if m == k else base[j][m] for m in (0, 1)) if j else base[j]
    p0, pn = base[0], base[-1]
    k = 0 if abs(p0[0] - pn[0]) < abs(p0[1] - pn[1]) else 1
    base[-1] = tuple(p0[m] if m == k else pn[m] for m in (0, 1))
    n = len(outer)
    sides = []
    for m, (_p, i) in enumerate(keep):
        j, ids = i, []
        while True:
            if outer[j][1] not in ids:
                ids.append(outer[j][1])
            j = (j + 1) % n
            if j == keep[(m + 1) % len(keep)][1]:
                break
        sides.append(ids)

    skip, phase = set(skip), _phase(room)
    rd.watch = set([B.get_id_val(room.Id)]) | set(B.get_id_val(i) for s in sides for i in s)
    ws = [rd.to_world(p) for p in base]
    rd.box = (min(p.X for p in ws) - AROUND_FT, min(p.Y for p in ws) - AROUND_FT,
              max(p.X for p in ws) + AROUND_FT, max(p.Y for p in ws) + AROUND_FT)
    z0 = rd.level.Elevation
    outline = Outline(XYZ(rd.box[0], rd.box[1], z0 + 0.1), XYZ(rd.box[2], rd.box[3], z0 + 12.0))
    skip_cats = set(B.get_id_val(ElementId(c)) for c in SKIP)
    room_rect = (min(p[0] for p in base), min(p[1] for p in base), max(p[0] for p in base), max(p[1] for p in base))
    things, doors, ceil = [], [], None
    bounding = set(i for s in sides for i in s)
    for e in FilteredElementCollector(doc).WhereElementIsNotElementType().WherePasses(BoundingBoxIntersectsFilter(outline)):
        cat, val = e.Category, B.get_id_val(e.Id)
        if cat is None or cat.CategoryType != CategoryType.Model or val in skip or e.ViewSpecific or not _stands(e, phase):
            continue
        cid = B.get_id_val(cat.Id)
        if isinstance(e, Ceiling):
            bb = e.get_BoundingBox(None)
            r = _rect_of(rd, e)
            if r is not None and RO._hit(r[0], room_rect, 0.5) and bb.Min.Z - z0 > 4.0:
                ceil = bb.Min.Z - z0 if ceil is None else min(ceil, bb.Min.Z - z0)
                rd.watch.add(val)
            continue
        if cid == B.get_id_val(ElementId(BuiltInCategory.OST_Doors)) and isinstance(e, FamilyInstance):
            doors.append(e)
            continue
        if not isinstance(e, SOLID) or cid in skip_cats or CL.is_zone(e) or getattr(e, "SuperComponent", None) is not None or e.Id in bounding:
            continue
        r = _rect_of(rd, e)
        if r is None or r[2] < 0.1 or max(r[0][2] - r[0][0], r[0][3] - r[0][1]) < 0.5 * IN:
            continue
        things.append((e, r[0], r[1], r[2]))
    solid = []
    for ids in sides:
        solid.append(any(isinstance(doc.GetElement(i), (Wall, RevitLinkInstance, FamilyInstance)) for i in ids))
    beh = [(u"{0} ({1})".format(e.Category.Name, B.get_element_name(doc.GetElement(e.GetTypeId())) or B.get_id_val(e.Id)), r)
           for e, r, z_a, z_b in things if not isinstance(e, Wall) and z_a < 8.0]

    edges = []
    for m, ids in enumerate(sides):
        p, q = base[m], base[(m + 1) % len(base)]
        l2 = math.hypot(q[0] - p[0], q[1] - p[1])
        out = ((q[1] - p[1]) / l2, -(q[0] - p[0]) / l2)
        w = rd.vec(out)
        label = max(ROUND, key=lambda c: c[0] * w.X + c[1] * w.Y)[2] + (u" wall" if solid[m] else u" side")
        fixed = _stays(doc, ids)
        limit, why = (None, u"") if fixed else _behind(doc, rd, phase, p, q, out, ids, beh)
        edges.append(RO.Edge([B.get_id_val(i) for i in ids], label, fixed, limit, why, solid[m]))
    for e in edges:                                                                      # two north walls: say which
        if len([x for x in edges if x.label.split(u",")[0] == e.label.split(u",")[0]]) > 1:
            m = edges.index(e)
            p, q = base[m], base[(m + 1) % len(base)]
            e.label = u"{0}, {1} long".format(e.label, RO.ft_in(math.hypot(q[0] - p[0], q[1] - p[1])))

    blocks = []
    for e, r, z_a, z_b in things:
        nm = u"{0} ({1})".format(e.Category.Name, B.get_element_name(doc.GetElement(e.GetTypeId())) or B.get_id_val(e.Id))
        r = tuple(x + s * 0.02 for x, s in zip(r, (1, 1, -1, -1)))
        if r[2] > r[0] and r[3] > r[1]:
            blocks.append(RO.Block(nm, r, z_a, z_b, B.get_id_val(e.Id)))
    for l in loops[1:]:                                                                  # islands: columns, shafts
        q = [rd.base(*p) for p, _i in l]
        blocks.append(RO.Block(u"An enclosure in the room", (min(x for x, _y in q), min(y for _x, y in q),
                                                             max(x for x, _y in q), max(y for _x, y in q))))
        rd.watch |= set(B.get_id_val(i) for _p, i in l)
    for d in doors:
        blk = _door_space(doc, rd, d, base, edges)
        if blk is not None:
            blocks.append(blk)
            rd.watch.add(blk.id)
    sp = RO.Space(base, edges, (), name_of(room), ceil)
    v = sp.view(0)
    for b in blocks:                                                                     # only what is in the room
        q = v._rect(b.rect)
        if v.cut_by(q) or v.has(0.5 * (q[0] + q[2]), 0.5 * (q[1] + q[3])) or any(
                q[0] < x < q[2] and q[1] < y < q[3] for x, y in v.pts):
            sp.blocks.append(b)
            if b.id is not None:
                rd.watch.add(b.id)
    rd.space = sp
    rd.uids = [doc.GetElement(ids[0]).UniqueId if doc.GetElement(ids[0]) is not None else None for ids in sides]
    rd.uid = room.UniqueId
    if wall is not None:
        val = B.get_id_val(wall.Id)
        on = [i for i, e in enumerate(edges) if val in e.ids]
        if not on:
            raise ValueError(u"That wall is not a wall of {0}.".format(sp.name))

        def facing(i):
            p, q = base[i], base[(i + 1) % len(base)]
            l2 = math.hypot(q[0] - p[0], q[1] - p[1])
            w = rd.vec(((q[1] - p[1]) / l2, -(q[0] - p[0]) / l2))
            return (round(w.X * direction[0] + w.Y * direction[1], 2) if direction else 0.0, l2)
        sp.ref = max(on, key=facing)
    return rd


def _door_space(doc, rd, d, base, edges):
    """The space in front of one of the room's doors, as a Block; None for a door of another room."""
    host = d.Host
    loc = getattr(d.Location, "Point", None)
    if host is None or loc is None:
        return None
    val = B.get_id_val(host.Id)
    u, v = rd.base(loc.X, loc.Y)
    wid = None
    for el in (d, doc.GetElement(d.GetTypeId())):
        for bip in (BuiltInParameter.DOOR_WIDTH, BuiltInParameter.FAMILY_WIDTH_PARAM):
            p = el.get_Parameter(bip) if el is not None else None
            if wid is None and p is not None and p.AsDouble() > 1.0:
                wid = p.AsDouble()
    wid = wid or 3.0
    for m, e in enumerate(edges):
        if val not in e.ids:
            continue
        p, q = base[m], base[(m + 1) % len(base)]
        k = 0 if abs(p[0] - q[0]) < abs(p[1] - q[1]) else 1
        at = (u, v)
        lo, hi = sorted((p[1 - k], q[1 - k]))
        if abs(at[k] - p[k]) > host.Width + 0.5 or not lo - 0.1 <= at[1 - k] <= hi + 0.1:
            continue
        inward = -(q[1] - p[1]) if k == 0 else (q[0] - p[0])
        deep = max(wid, C.ENTRY_MIN_IN * IN) * (1.0 if inward > 0 else -1.0)
        r = [0.0] * 4
        r[k], r[k + 2] = sorted((p[k], p[k] + deep))
        r[1 - k], r[3 - k] = at[1 - k] - 0.5 * wid, at[1 - k] + 0.5 * wid
        return RO.Block(u"The space at the room's door ({0})".format(e.label), tuple(r), 0.0, 7.0, B.get_id_val(d.Id), True)
    return None


def reference(rd):
    """What is stored with the cooler to find its room and reference wall again. Reads nothing from the model."""
    sp = rd.space
    v = sp.view()
    w = rd.vec((-v.Y[0], -v.Y[1]))
    return {"room": rd.uid, "wall": rd.uids[sp.ref], "dir": [round(w.X, 4), round(w.Y, 4)]}


def _eid(i):
    import System
    try:
        return ElementId(System.Int64(i))
    except Exception:
        return ElementId(int(i))


def find(ref, skip=()):
    """Read of the room stored with a cooler (reference())."""
    room, wall = B.doc.GetElement(ref["room"]), B.doc.GetElement(ref["wall"])
    if not isinstance(room, Room) or wall is None:
        raise ValueError(u"The cooler's room or its reference wall was deleted. Pick the room again.")
    return read(room, wall, skip, ref.get("dir"))


def move(rd, fit, skip=()):
    """Move the walls of fit (its own transaction). Returns the room read again; on any surprise nothing is moved and
    ValueError says why."""
    doc = B.doc
    ref = reference(rd)
    by = {}
    for i, d in fit.moves.items():
        _ax, _c, _lo, _hi, out = fit.view.side(i)
        vec = (fit.view.X if _ax == 0 else fit.view.Y)
        w = rd.vec((vec[0] * out * d, vec[1] * out * d))
        for eid in rd.space.edges[i].ids:
            old = by.get(eid)
            by[eid] = w if old is None or w.GetLength() > old.GetLength() else old
    want = sorted(_lengths(fit.after.pts))
    with Transaction(doc, "Walk-In Cooler: move room walls") as t:
        t.Start()
        opts = t.GetFailureHandlingOptions()
        opts.SetFailuresPreprocessor(_AllOrNothing())
        opts.SetClearAfterRollback(True)
        t.SetFailureHandlingOptions(opts)
        for eid, w in by.items():
            ElementTransformUtils.MoveElement(doc, _eid(eid), w)
        doc.Regenerate()
        try:
            new = find(ref, skip)
        except ValueError as ex:
            t.RollBack()
            raise ValueError(u"The walls were not moved: {0}".format(ex))
        got = sorted(_lengths(new.space.view().pts))
        if len(got) != len(want) or any(abs(a - b) > 0.02 for a, b in zip(got, want)):
            t.RollBack()
            raise ValueError(u"The walls were not moved: the other walls did not follow as planned. Move them by hand; "
                             u"the window follows.")
        if t.Commit() != TransactionStatus.Committed:
            raise ValueError(u"The walls were not moved: Revit reported an error. Move them by hand; the window follows.")
    return find(ref, skip)


def _lengths(pts):
    return [math.hypot(b[0] - a[0], b[1] - a[1]) for a, b in zip(pts, pts[1:] + pts[:1])]
