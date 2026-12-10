# -*- coding: utf-8 -*-
"""Which way the waste water leaves: one direction for every tool that builds a drain (restroom, kitchen, ...).

The direction is kept as a plan angle in the model: degrees counter-clockwise from the project's X axis ("world").
People set it on a compass drawn as the Revit view shows the plan: a bearing, clockwise from the view's up (N = 0,
E = 90). to_world / to_view turn one into the other with the view's right and up directions; a unit's frame (its U and
V in the model) turns it into the unit's own terms:

    row_outlet(world, U, V)      a restroom row: the end of the main it leaves from, and the turn of the leg after it
    exit_wall(world, walls)      a kitchen: the outside wall the sewer leaves through, and the turn outside it

A drain turns with real bends, so a turn is rounded to the fittings there are (snap_turn): 0, 22.5 (1/16 bend),
45 (1/8 bend) or 90 degrees (long sweep). Pure Python: no Revit, no WPF."""

import math

VIEW = [(1.0, 0.0), (0.0, 1.0)]     # the active Revit view's right and up (plan x, y): refresh_view keeps it


def refresh_view(doc):
    """Read the active view's directions (Revit API context). True when they changed."""
    try:
        v = doc.ActiveView
        if abs(v.ViewDirection.Z) < 0.99:           # not a plan: keep the last plan's
            return False
        new = [(v.RightDirection.X, v.RightDirection.Y), (v.UpDirection.X, v.UpDirection.Y)]
    except Exception:
        return False
    if all(abs(a - b) < 1e-6 for p, q in zip(new, VIEW) for a, b in zip(p, q)):
        return False
    VIEW[:] = new
    return True


TURNS = (0.0, 22.5, 45.0, 90.0)          # degrees a drain can turn with one bend
AUTO = None                              # no direction set: the tool decides as before


def norm(deg):
    """An angle in [0, 360)."""
    d = math.fmod(float(deg), 360.0)
    return d + 360.0 if d < 0.0 else (0.0 if d >= 360.0 else d)


def signed(deg):
    """An angle in (-180, 180]."""
    d = norm(deg)
    return d - 360.0 if d > 180.0 else d


def vec(deg):
    a = math.radians(deg)
    return (math.cos(a), math.sin(a))


def angle(x, y):
    """Plan angle of the vector (x, y), degrees CCW from +X."""
    return norm(math.degrees(math.atan2(y, x)))


def _xy(v):
    return (float(v[0]), float(v[1])) if isinstance(v, (tuple, list)) else (float(v.X), float(v.Y))


def to_world(bearing, right, up):
    """Bearing on the compass (clockwise from the view's up) -> world angle. right, up: the view's directions."""
    r, u = _xy(right), _xy(up)
    b = math.radians(bearing)
    x, y = math.sin(b), math.cos(b)                 # in the view: x to the right, y up
    return angle(r[0] * x + u[0] * y, r[1] * x + u[1] * y)


def to_view(world, right, up):
    """World angle -> bearing on the compass of a view with these right and up directions."""
    r, u = _xy(right), _xy(up)
    d = vec(world)
    x, y = d[0] * r[0] + d[1] * r[1], d[0] * u[0] + d[1] * u[1]
    return norm(math.degrees(math.atan2(x, y)))


NAMES = ("N", "NE", "E", "SE", "S", "SW", "W", "NW")


def label(bearing):
    """"NE 45°", or "37°" between the eight points."""
    if bearing is None:
        return u"Auto"
    b = norm(round(bearing, 1))
    k = int(round(b / 45.0)) % 8
    if abs(signed(b - 45.0 * k)) < 0.05:
        return u"{0} {1:g}°".format(NAMES[k], round(b))
    return u"{0:g}°".format(round(b, 1))


def snap_turn(deg):
    """A turn (signed degrees) rounded to the bends there are: (turn, how far it was moved)."""
    s = signed(deg)
    m = min(TURNS, key=lambda t: abs(abs(s) - t))
    t = math.copysign(m, s) if m else 0.0
    return t, s - t


def local(world, U, V):
    """(u, v) components of the world direction in a frame with these U and V."""
    d, u, v = vec(world), _xy(U), _xy(V)
    return (d[0] * u[0] + d[1] * u[1], d[0] * v[0] + d[1] * v[1])


class Exit(object):
    """Where the drain leaves, in a unit's terms.

    side     restroom: 'hi' / 'lo' (the end of the row); kitchen: the wall's name
    turn     degrees the leg turns once out (0: straight on), signed: + toward +along (kitchen), toward +V (restroom)
    off      how far the asked direction is from the one built (degrees, 0: exact)"""

    def __init__(self, side, turn, off):
        self.side, self.turn, self.off = side, turn, off

    def note(self):
        if abs(self.off) < 0.5:
            return None
        return u"The drain leaves {0:g}° off the direction asked: bends turn 22.5°, 45° or 90°.".format(
            round(abs(self.off), 1))

    def __repr__(self):
        return "Exit(%r, %g, %g)" % (self.side, self.turn, self.off)


def row_outlet(world, U, V):
    """A restroom row: the main runs along U. It leaves from the end the direction points to (hi: +U), then turns
    toward the direction in plan; + toward +V (into the rooms), - toward the corridor."""
    a, b = local(world, U, V)
    side = "hi" if a >= 0.0 else "lo"
    along = 1.0 if side == "hi" else -1.0
    want = math.degrees(math.atan2(b * along, a * along))      # from straight on, + toward +V when along is +U
    turn, off = snap_turn(want)
    return Exit(side, turn * along, off)


def exit_wall(world, walls):
    """A kitchen: walls {name: (outward normal (x, y), +along (x, y))} in the model. The wall that faces the
    direction most, then the turn outside it from straight out: + toward the wall's +along."""
    d = vec(world)
    best = max(walls, key=lambda n: d[0] * walls[n][0][0] + d[1] * walls[n][0][1])
    nrm, al = walls[best]
    out = d[0] * nrm[0] + d[1] * nrm[1]
    side = d[0] * al[0] + d[1] * al[1]
    turn, off = snap_turn(math.degrees(math.atan2(side, out)))
    if abs(turn) >= 90.0:                    # never back along the wall it came through
        turn, off = math.copysign(45.0, turn), off + math.copysign(45.0, turn)
    return Exit(best, turn, off)


def turned(dx, dy, nx, ny, turn):
    """Unit vector of a leg turned `turn` degrees from straight out (nx, ny) toward +along (dx, dy)."""
    t = math.radians(turn)
    return (nx * math.cos(t) + dx * math.sin(t), ny * math.cos(t) + dy * math.sin(t))


def row_drain(a0, a1, p, side, turn, ext=18.0, leg=36.0):
    """A restroom row's drain for a plan drawing, in (a, p): the main from a0 to a1 at p falling to `side`, then the
    leg out: ext straight on, one bend of `turn` (+ toward +p), leg toward the sewer. Returns (runs, out)."""
    along = 1.0 if side == "hi" else -1.0
    start, end = (a0, a1) if side == "hi" else (a1, a0)
    e2 = (end + along * ext, p)
    t = math.radians(abs(turn))
    da, dp = along * math.cos(t), (math.copysign(math.sin(t), turn) if turn else 0.0)
    return [[(start, p), (end, p)]], [(end, p), e2, (e2[0] + da * leg, e2[1] + dp * leg)]
