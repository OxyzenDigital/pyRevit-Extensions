# -*- coding: utf-8 -*-
"""Keeping one element beside another: where it sits from its owner, and where it should be now.

An element's place is a pose: (x, y, z, ax, ay, hand) - origin in inches, its X axis in plan, and hand -1 when it
is mirrored. The maths is plain Python; only pose(), move_to() and find() touch Revit.
"""

import math

IN = 1.0 / 12.0
TOL = 0.05              # inches
TOL_DEG = 0.1


def _turn(deg):
    return (deg + 180.0) % 360.0 - 180.0


def _axes(p):
    ax, ay = p[3], p[4]
    n = math.hypot(ax, ay) or 1.0
    return ax / n, ay / n, (p[5] if len(p) > 5 else 1.0)


def offset(parent, child):
    """Where a child sits in its parent's axes: (dx, dy, dz, turn deg)."""
    ax, ay, hand = _axes(parent)
    dx, dy = child[0] - parent[0], child[1] - parent[1]
    turn = math.degrees(math.atan2(child[4], child[3]) - math.atan2(ay, ax))
    return (dx * ax + dy * ay, (-dx * ay + dy * ax) * hand, child[2] - parent[2], _turn(turn * hand))


def from_offset(parent, off):
    """Inverse of offset(): the child's (x, y, z, angle deg of its X axis) beside the parent as it is now."""
    ax, ay, hand = _axes(parent)
    dx, dy, dz, turn = off
    dy, turn = dy * hand, turn * hand
    return (parent[0] + dx * ax - dy * ay, parent[1] + dx * ay + dy * ax, parent[2] + dz,
            math.degrees(math.atan2(ay, ax)) + turn)


def fmt_offset(off):
    return u"{0:.2f}, {1:.2f}, {2:.2f}, {3:.1f}".format(*[float(v) for v in off])


def _floats(text, n):
    try:
        v = [float(x) for x in (text or u"").split(",")]
        return tuple(v) if len(v) == n else None
    except ValueError:
        return None


def parse_offset(text):
    return _floats(text, 4)


# ---------------------------------------------------------------------------
# Link: the offset and the owner's pose when it was recorded
# ---------------------------------------------------------------------------
def make_link(owner, child):
    return u", ".join(u"{0:.4f}".format(float(v)) for v in tuple(offset(owner, child)) + tuple(owner))


def _same(a, b):
    return all(abs(x - y) <= TOL for x, y in zip(a[:3], b[:3])) and abs(_turn(a[3] - b[3])) <= TOL_DEG


def decide(link, owner, child):
    """What to do with a child whose owner is at `owner` now:
    ("ok", None)         it is where it belongs (or both were moved together)
    ("keep", None)       the owner stayed and the child was moved or resized by hand: record the new place
    ("move", target)     the owner moved: target as from_offset()"""
    v = _floats(link, 10)
    if v is None:
        return "keep", None
    off, was = v[:4], v[4:]
    still = _same((was[0], was[1], was[2], math.degrees(math.atan2(was[4], was[3]))),
                  (owner[0], owner[1], owner[2], math.degrees(math.atan2(owner[4], owner[3])))) and \
        was[5] * owner[5] > 0
    if _same(off, offset(owner, child)):
        return "ok" if still else "keep", None
    return ("keep", None) if still else ("move", from_offset(owner, off))


# ---------------------------------------------------------------------------
# Revit
# ---------------------------------------------------------------------------
def find(doc, id_text):
    """The element with this id (text or int), or None."""
    import System
    from Autodesk.Revit.DB import ElementId
    try:
        n = int(id_text)
    except (TypeError, ValueError):
        return None
    try:
        return doc.GetElement(ElementId(System.Int64(n)))
    except Exception:
        return doc.GetElement(ElementId(n))         # Revit 2022 / 2023


def pose(elem):
    """Pose of a family instance or a reference plane; None for anything else."""
    from Autodesk.Revit.DB import FamilyInstance, ReferencePlane
    if isinstance(elem, FamilyInstance):
        tr = elem.GetTransform()
        o, x, y = tr.Origin, tr.BasisX, tr.BasisY
        return (o.X / IN, o.Y / IN, o.Z / IN, x.X, x.Y, 1.0 if x.X * y.Y - x.Y * y.X >= 0.0 else -1.0)
    if isinstance(elem, ReferencePlane):
        o, d = elem.BubbleEnd, elem.FreeEnd.Subtract(elem.BubbleEnd)
        return (o.X / IN, o.Y / IN, o.Z / IN, d.X, d.Y, 1.0)
    return None


def move_to(doc, elem, target):
    """Move and turn an instance to target = (x, y, z inches, angle deg). In the caller's transaction."""
    from Autodesk.Revit.DB import ElementTransformUtils, Line, XYZ
    x, y, z, deg = target
    c = pose(elem)
    ElementTransformUtils.MoveElement(doc, elem.Id, XYZ((x - c[0]) * IN, (y - c[1]) * IN, (z - c[2]) * IN))
    turn = math.radians(_turn(deg - math.degrees(math.atan2(c[4], c[3]))))
    if abs(turn) > 1e-4:
        p = XYZ(x * IN, y * IN, z * IN)
        ElementTransformUtils.RotateElement(doc, elem.Id, Line.CreateBound(p, XYZ(p.X, p.Y, p.Z + 1.0)), turn)
