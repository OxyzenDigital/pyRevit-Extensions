# -*- coding: utf-8 -*-
"""Where a laid-out space goes in the model, asked the same way by every tool that places one.

A room is best: the tool reads its size, fits the layout to it and asks nothing more (selected_room, pick_room).
With no room the user draws the base line as with Detail Line - an insertion point, then a point along the line, with
Revit's snaps - and picks the side of it the space is on (pick_base). The line keeps to the wall it is drawn on, or to
the horizontal and vertical of the view when it is within a few degrees of them. Where it is drawn on a wall the space
starts at that wall's face.

pick_* run in Revit's API context. base() holds the geometry and has no picks in it."""

import math

from Autodesk.Revit.DB import FilteredElementCollector, Line, Wall, XYZ
from Autodesk.Revit.DB.Architecture import Room, RoomTag
from Autodesk.Revit.Exceptions import OperationCanceledException
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectSnapTypes, ObjectType

from pyrevit import forms

STRAIGHT = 4.0                # degrees: a line this close to a wall or the view's axes is meant to follow it
REACH = 1.0 / 12.0            # feet: a point this close to a wall is on it


class Base(object):
    """origin: the insertion point; along: the way the line was drawn; into: to the space's side (unit, level)."""

    def __init__(self, origin, along, into):
        self.origin, self.along, self.into = origin, along, into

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


def pick_base(uidoc, what, line):
    """Base of a `what` from its `line` ("hood wall"): insertion point, direction, side. Esc raises
    OperationCanceledException. The active view has to be a plan."""
    sel, view, T = uidoc.Selection, uidoc.ActiveView, ObjectSnapTypes
    snaps = T.Endpoints | T.Midpoints | T.Intersections | T.Nearest | T.Perpendicular | T.Centers | T.Points
    with forms.WarningBar(title=u"1/3  {0}: pick the insertion point, one end of the {1}".format(what.capitalize(), line)):
        p = sel.PickPoint(snaps, u"Insertion point: one end of the {0}".format(line))
    with forms.WarningBar(title=u"2/3  Pick a second point ALONG the {0}".format(line)):
        q = sel.PickPoint(snaps, u"A second point along the {0}".format(line))
    with forms.WarningBar(title=u"3/3  Pick the SIDE of that line the {0} is on".format(what)):
        s = sel.PickPoint(getattr(T, "None"), u"The side the {0} is on".format(what))
    level = getattr(view, "GenLevel", None)
    walls = straight_walls(uidoc.Document, level.Id if level is not None else None)
    return base(p, q, s, walls, (view.RightDirection, view.UpDirection))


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
    return Base(o, d, n)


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
