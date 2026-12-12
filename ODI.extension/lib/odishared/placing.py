# -*- coding: utf-8 -*-
"""Where a laid-out space goes in the model, asked the same way by every tool that places one.

A room is best: the tool reads its size, fits the layout to it and asks nothing more (selected_room, pick_room).
With no room the base line is picked (pick_base): a reference plane, a wall or a model or detail line already in the
view - drawn with Revit's own Reference Plane tool, it has every alignment and orthogonal snap Revit offers
(start_reference_plane opens that tool) - or, on Esc, two points picked with Revit's snaps. Two picked points are kept
as a reference plane in the view (Base.plane), so the line stays visible to align to and to pick again. Then the user
picks the side of the line the space is on. The line keeps to the wall it is drawn on, or to the horizontal and
vertical of the view when it is within a few degrees of them. Where it is drawn on a wall the space starts at that
wall's face.

pick_* run in Revit's API context. base() holds the geometry and has no picks in it."""

import math

from Autodesk.Revit.DB import (CurveElement, FilteredElementCollector, Line, ReferencePlane, Transaction, Wall,
                               XYZ)
from Autodesk.Revit.DB.Architecture import Room, RoomTag
from Autodesk.Revit.Exceptions import OperationCanceledException
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectSnapTypes, ObjectType

from pyrevit import forms

STRAIGHT = 4.0                # degrees: a line this close to a wall or the view's axes is meant to follow it
REACH = 1.0 / 12.0            # feet: a point this close to a wall is on it
PLANE = u"ODI {0} line"       # name of the reference plane two picked points leave in the view


class Base(object):
    """origin: the insertion point; along: the way the line was drawn; into: to the space's side (unit, level);
    length: feet from origin along the line to its far end (None when only a direction is known), at the face of a
    wall that crosses the line there; end: that far end."""

    def __init__(self, origin, along, into, length=None):
        self.origin, self.along, self.into = origin, along, into
        self.length = length if length is None or length > 0.01 else None
        self.plane = None                                # ElementId of the reference plane the line was drawn as

    @property
    def end(self):
        return None if self.length is None else self.origin + self.along * self.length

    def frame(self, length):
        """(origin, U, V) of a space `length` feet long with U x V up, never the mirror image: when the line was drawn
        with the space on its right, the origin is the far end."""
        o, a, v = self.origin, self.along, self.into
        if a.X * v.Y - a.Y * v.X < 0.0:
            o, a = o + a * length, a.Negate()
        return o, a, v


class _Rooms(ISelectionFilter):
    def AllowElement(self, e):
        return isinstance(e, (Room, RoomTag))

    def AllowReference(self, r, p):
        return False


def selected_room(uidoc):
    """The one room (or room tag) that is selected, or None."""
    got = {}
    for i in uidoc.Selection.GetElementIds():
        e = uidoc.Document.GetElement(i)
        r = e.Room if isinstance(e, RoomTag) else e
        if isinstance(r, Room):
            got[r.Id] = r
    return list(got.values())[0] if len(got) == 1 else None


def pick_room(uidoc, what):
    """The room the user picks, or None: Esc, to draw a line instead."""
    with forms.WarningBar(title=u"Pick the ROOM the {0} goes in, or press Esc to draw its line".format(what)):
        try:
            e = uidoc.Document.GetElement(uidoc.Selection.PickObject(ObjectType.Element, _Rooms(), "Pick the room").ElementId)
        except OperationCanceledException:
            return None
    return e.Room if isinstance(e, RoomTag) else e


class _Lines(ISelectionFilter):
    """What a base line can be picked as: a reference plane, a straight wall or a straight model or detail line."""
    def AllowElement(self, e):
        return ends_of(e) is not None

    def AllowReference(self, r, p):
        return False


def ends_of(e):
    """(p, q) of a reference plane, straight wall or straight model or detail line, at z 0; None for anything else."""
    try:
        if isinstance(e, ReferencePlane):
            a, b = e.BubbleEnd, e.FreeEnd
        elif isinstance(e, Wall):
            c = getattr(e.Location, "Curve", None)
            if not isinstance(c, Line):
                return None
            a, b = c.GetEndPoint(0), c.GetEndPoint(1)
        elif isinstance(e, CurveElement) and isinstance(e.GeometryCurve, Line):
            a, b = e.GeometryCurve.GetEndPoint(0), e.GeometryCurve.GetEndPoint(1)
        else:
            return None
    except Exception:
        return None
    if math.hypot(b.X - a.X, b.Y - a.Y) < 0.01:                 # seen end on: a plane square to the plan
        return None
    return XYZ(a.X, a.Y, 0.0), XYZ(b.X, b.Y, 0.0)


def start_reference_plane(uiapp):
    """Open Revit's own Reference Plane tool (it runs once the calling command ends). Draw the line with it, then pick
    the plane at pick_base's first prompt. False when Revit cannot open it now."""
    from Autodesk.Revit.UI import PostableCommand, RevitCommandId
    try:
        cid = RevitCommandId.LookupPostableCommandId(PostableCommand.ReferencePlane)
        if cid is None or not uiapp.CanPostCommand(cid):
            return False
        uiapp.PostCommand(cid)
        return True
    except Exception:
        return False


def pick_base(uidoc, what, line):
    """Base of a `what` from its `line` ("hood wall"): insertion point, direction, side. A reference plane, wall or line
    is picked first; Esc there picks two points instead, kept as a reference plane (Base.plane). Esc at a point
    raises OperationCanceledException. The active view has to be a plan."""
    sel, view, T, doc = uidoc.Selection, uidoc.ActiveView, ObjectSnapTypes, uidoc.Document
    snaps = T.Endpoints | T.Midpoints | T.Intersections | T.Nearest | T.Perpendicular | T.Centers | T.Points
    pq, drawn = None, None
    with forms.WarningBar(title=u"1/2  {0}: pick the REFERENCE PLANE, wall or line of the {1}  -  Esc: pick two points "
                                u"instead".format(what.capitalize(), line)):
        try:
            drawn = doc.GetElement(sel.PickObject(ObjectType.Element, _Lines(), u"The {0}".format(line)).ElementId)
            pq = ends_of(drawn)
        except OperationCanceledException:
            pass
    if pq is None:
        with forms.WarningBar(title=u"1/3  {0}: pick the insertion point, one end of the {1}".format(what.capitalize(),
                                                                                                    line)):
            p = sel.PickPoint(snaps, u"Insertion point: one end of the {0}".format(line))
        with forms.WarningBar(title=u"2/3  Pick a second point ALONG the {0}".format(line)):
            q = sel.PickPoint(snaps, u"A second point along the {0}".format(line))
        pq = (p, q)
    step = u"2/2" if drawn is not None else u"3/3"
    with forms.WarningBar(title=u"{0}  Pick the SIDE of that line the {1} is on".format(step, what)):
        s = sel.PickPoint(getattr(T, "None"), u"The side the {0} is on".format(what))
    level = getattr(view, "GenLevel", None)
    walls = straight_walls(doc, level.Id if level is not None else None)
    b = base(pq[0], pq[1], s, walls, (view.RightDirection, view.UpDirection))
    if drawn is None:
        b.plane = keep_line(doc, view, pq[0], pq[1], what)
    elif isinstance(drawn, ReferencePlane):
        b.plane = drawn.Id
    return b


def keep_line(doc, view, p, q, what):
    """Leave the line p-q in the view as a reference plane named for `what`; its ElementId, or None when it could not
    be made. Opens its own transaction unless one is open."""
    def make():
        # a name in use fails the transaction, not the assignment: choose a free one first
        used = set(e.Name for e in FilteredElementCollector(doc).OfClass(ReferencePlane))
        name, k = PLANE.format(what), 2
        while name in used:
            name, k = u"{0} {1}".format(PLANE.format(what), k), k + 1
        rp = doc.Create.NewReferencePlane(XYZ(p.X, p.Y, 0.0), XYZ(q.X, q.Y, 0.0), XYZ.BasisZ, view)
        rp.Name = name
        return rp.Id
    try:
        if doc.IsModifiable:
            return make()
        t = Transaction(doc, u"ODI - {0} line".format(what))
        t.Start()
        try:
            i = make()
            t.Commit()
            return i
        except Exception:
            t.RollBack()
            raise
    except Exception:
        return None


def straight_walls(doc, level_id=None):
    """[(end, end, half thickness)] of the straight walls on a level, as centre lines."""
    out = []
    for w in FilteredElementCollector(doc).OfClass(Wall).WhereElementIsNotElementType():
        c = getattr(w.Location, "Curve", None)
        if isinstance(c, Line) and (level_id is None or w.LevelId == level_id):
            out.append((c.GetEndPoint(0), c.GetEndPoint(1), w.Width / 2.0))
    return out


def base(p, q, s, walls=(), axes=()):
    """Base of the line p-q with the space on the side of s."""
    d = XYZ(q.X - p.X, q.Y - p.Y, 0.0)
    if d.GetLength() < 0.01:
        raise ValueError(u"The two points of the line are the same.")
    d = d.Normalize()
    on = [w for w in walls if _off(w, p) is not None]
    for v in [_dir(w) for w in on] + list(axes):
        for e in (v, XYZ(-v.Y, v.X, 0.0)):
            e = XYZ(e.X, e.Y, 0.0)
            if e.GetLength() > 0.5 and abs(_cross(d, e)) < math.sin(math.radians(STRAIGHT)):
                d = e.Normalize() if _dot(d, e) > 0.0 else e.Normalize().Negate()
                break
        else:
            continue
        break
    n = XYZ(-d.Y, d.X, 0.0)
    if _dot(XYZ(s.X - p.X, s.Y - p.Y, 0.0), n) < 0.0:
        n = n.Negate()
    o = XYZ(p.X, p.Y, 0.0)
    for k in (n, d):                                # the wall the line is on, then the one it starts at: to their faces
        for w in on:
            if abs(_cross(_dir(w), k)) > 0.999:     # it runs square to k
                c = _dot(XYZ(w[0].X - o.X, w[0].Y - o.Y, 0.0), k)
                if abs(c) <= w[2] + REACH:
                    o = o + k * (c + w[2])
                    break
    return Base(o, d, n, _far(o, d, _dot(XYZ(q.X - o.X, q.Y - o.Y, 0.0), d), walls))


def _far(o, d, t, walls):
    """t (feet along d from o to the line's far end), brought back to the face of a wall that crosses the line there:
    a line drawn on a wall ends at the centre of the wall across its end, and a space or the corner of an L belongs at
    that wall's face."""
    for w in walls:
        e = _dir(w)
        if abs(_cross(e, d)) < 0.999:                           # not square to the line
            continue
        r = XYZ(o.X - w[0].X, o.Y - w[0].Y, 0.0)
        s = _dot(r, e)
        if not -1.0 <= s <= math.hypot(w[1].X - w[0].X, w[1].Y - w[0].Y) + 1.0:    # the line does not pass through it
            continue
        at = _dot(XYZ(w[0].X - o.X, w[0].Y - o.Y, 0.0), d)
        if at > 1.0 and abs(t - at) <= w[2] + REACH + 0.5:
            return at - w[2]
    return t


def _dir(w):
    return XYZ(w[1].X - w[0].X, w[1].Y - w[0].Y, 0.0).Normalize()


def _off(w, p):
    """How far p is from the wall's centre line, or None when it is not on the wall."""
    e = _dir(w)
    r = XYZ(p.X - w[0].X, p.Y - w[0].Y, 0.0)
    a, y = _dot(r, e), abs(_cross(r, e))
    ln = math.hypot(w[1].X - w[0].X, w[1].Y - w[0].Y)
    return y if y <= w[2] + REACH and -w[2] - REACH - 0.5 <= a <= ln + w[2] + REACH + 0.5 else None


def _dot(a, b):
    return a.X * b.X + a.Y * b.Y


def _cross(a, b):
    return a.X * b.Y - a.Y * b.X
