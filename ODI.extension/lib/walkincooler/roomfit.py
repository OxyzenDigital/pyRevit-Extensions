# -*- coding: utf-8 -*-
"""Fit a walk-in cooler into a room: where the box stands, the space people need around it, and why a
size does not fit. Which place to take: standing.py; what makes it fit: offers.py.

The room is any closed outline with square corners (rectangular, L-shaped, with columns or pilasters). One of its
walls is the REFERENCE: the back of the cooler stands against it and the glass doors face away from it.

Kept clear, always inside the room:
  the air gap between the box and the walls,
  the aisle in front of the glass doors (unless the front is open to the next space),
  the space at the entry door and a path from there to the front,
  the space in front of the room's own doors.
Each has a preferred size and a code minimum; only the user switches to the minimum.

An L-shaped cooler wraps a corner at one end of the reference wall: wing 1 along the reference wall, wing 2 along the next
one. A corner of the room takes its back (glass doors on the inside of the L), a corner that sticks into the room has the
glass doors on the outside. LNeed knows its zones; everything else works as for a rectangle.

View frame (feet): x along the reference wall, to the right for someone facing the glass doors; y from the reference
wall into the room. Pure Python (IronPython 2.7 / CPython 3)."""

import math

from odishared import roomoutline as OL

from walkincooler import catalog as C
from walkincooler import refrigerant as RF
from walkincooler import rules as R
from walkincooler import shape as SH

IN = 1.0 / 12.0
EPS = 1e-4
MIN_DEPTH_FT = 7.5
AUTO_DEPTH_FT = 12.0            # deepest clear depth chosen automatically; type more for a deeper box
MAX_DOORS = 50


def ft_in(x):
    n = int(round(abs(x) * 96.0))
    ft, e = n // 96, n % 96
    whole, num = e // 8, e % 8
    den = 8
    while num and num % 2 == 0:
        num, den = num // 2, den // 2
    inch = u"{0}".format(whole) if not num else (u"{0} {1}/{2}".format(whole, num, den) if whole else
                                                 u"{0}/{1}".format(num, den))
    return (u"{0}'-{1}\"".format(ft, inch) if ft else u"{0}\"".format(inch))


class Edge(object):
    """One side of the room outline, from its corner i to the next. ids: the walls (or separation lines) on it."""

    def __init__(self, ids=(), label=u"", fixed=None, limit=None, limit_why=u"", solid=True,
                 side=None):
        self.ids, self.label, self.side = tuple(ids), label, side      # side: the odishared.roomwalls.Side, to move it
        self.fixed = fixed              # why it cannot move, or None
        self.limit = limit              # how far out it can go, ft; None: nothing found behind it
        self.limit_why = limit_why
        self.solid = solid              # False: a separation line, open to the next space


class Block(object):
    """Something in the room. soft: only the box must stay off it (the space in front of a door). side: the side of the
    room the door is in, with which it moves."""

    def __init__(self, name, rect, z0=0.0, z1=99.0, eid=None, soft=False, side=None):
        self.name, self.rect, self.z0, self.z1, self.id, self.soft, self.side = name, rect, z0, z1, eid, soft, side

    def moved(self, dx, dy):
        r = self.rect
        return Block(self.name, (r[0] + dx, r[1] + dy, r[2] + dx, r[3] + dy), self.z0, self.z1, self.id, self.soft, self.side)


class Space(object):
    """A room in its own base frame: pts counter-clockwise, edges[i] from pts[i] to pts[i + 1], rects (x0, y0, x1, y1)."""

    def __init__(self, pts, edges, blocks=(), name=u"", ceiling_z=None):
        self.pts, self.edges, self.blocks = [tuple(p) for p in pts], list(edges), list(blocks)
        self.name, self.ceiling_z = name, ceiling_z
        self.ref = 0

    def view(self, k=None):
        return View(self, self.ref if k is None else k)

    def moved(self, by):
        """The room with side i out by by[i] feet; the doors in it go along."""
        if not by:
            return self
        n, blocks = len(self.pts), []
        for b in self.blocks:
            if b.side in by:
                o = OL.outward(self.pts[b.side], self.pts[(b.side + 1) % n])
                b = b.moved(o[0] * by[b.side], o[1] * by[b.side])
            blocks.append(b)
        out = Space([tuple(p) for p in OL.moved(self.pts, by)], self.edges, blocks, self.name, self.ceiling_z)
        out.ref = self.ref
        return out


def square_outline(pts, tol_deg=0.5):
    """pts cleaned: straight runs joined ([(point, index of the first original side)...]), or None when the corners
    are not square to the first long side."""
    n = len(pts)
    keep = []
    for i in range(n):
        a, b, c = pts[i - 1], pts[i], pts[(i + 1) % n]
        d1, d2 = (b[0] - a[0], b[1] - a[1]), (c[0] - b[0], c[1] - b[1])
        l1, l2 = math.hypot(*d1), math.hypot(*d2)
        if l1 < EPS or l2 < EPS:
            continue
        cr = (d1[0] * d2[1] - d1[1] * d2[0]) / (l1 * l2)
        if abs(cr) < math.sin(math.radians(tol_deg)):
            if d1[0] * d2[0] + d1[1] * d2[1] < 0:
                return None
            continue
        if abs(cr) < math.cos(math.radians(tol_deg)):
            return None
        keep.append((b, i))
    return keep if len(keep) >= 4 and len(keep) % 2 == 0 else None


def _hit(r, q, tol=EPS):
    return min(r[2], q[2]) - max(r[0], q[0]) > tol and min(r[3], q[3]) - max(r[1], q[1]) > tol


class View(object):
    """The room seen with wall k as the reference."""

    def __init__(self, space, k):
        self.space, self.k = space, k
        n = len(space.pts)
        p, q = space.pts[k], space.pts[(k + 1) % n]
        ln = math.hypot(q[0] - p[0], q[1] - p[1])
        d = ((q[0] - p[0]) / ln, (q[1] - p[1]) / ln)
        self.o, self.X, self.Y, self.length = q, (-d[0], -d[1]), (-d[1], d[0]), ln
        self.edges, self.name, self.ceiling_z = space.edges, space.name, space.ceiling_z
        self.pts = [self._in(a) for a in space.pts]
        self._sides = None
        self.blocks = [Block(b.name, self._rect(b.rect), b.z0, b.z1, b.id, b.soft, b.side) for b in space.blocks]

    def _in(self, a):
        v = (a[0] - self.o[0], a[1] - self.o[1])
        return (v[0] * self.X[0] + v[1] * self.X[1], v[0] * self.Y[0] + v[1] * self.Y[1])

    def _rect(self, r):
        a, b = self._in((r[0], r[1])), self._in((r[2], r[3]))
        return (min(a[0], b[0]), min(a[1], b[1]), max(a[0], b[0]), max(a[1], b[1]))

    def to_base(self, x, y):
        return (self.o[0] + x * self.X[0] + y * self.Y[0], self.o[1] + x * self.X[1] + y * self.Y[1])

    def side(self, i):
        """(axis it is constant on: 0 x / 1 y, its value, from, to, outward -1 / 1)."""
        if self._sides is None:
            self._sides = [self._side(j) for j in range(len(self.pts))]
        return self._sides[i]

    def _side(self, i):
        a, b = self.pts[i], self.pts[(i + 1) % len(self.pts)]
        ax = 0 if abs(a[0] - b[0]) < abs(a[1] - b[1]) else 1
        # the outline runs clockwise here, so outside is to the left of each side
        out = (-(b[1] - a[1]) if ax == 0 else (b[0] - a[0]))
        return ax, 0.5 * (a[ax] + b[ax]), min(a[1 - ax], b[1 - ax]), max(a[1 - ax], b[1 - ax]), 1.0 if out > 0 else -1.0

    def has(self, x, y):
        inside = False
        for i in range(len(self.pts)):
            a, b = self.pts[i], self.pts[(i + 1) % len(self.pts)]
            if (a[1] > y) != (b[1] > y) and x < a[0] + (y - a[1]) * (b[0] - a[0]) / (b[1] - a[1]):
                inside = not inside
        return inside

    def cut_by(self, r):
        """Indexes of the sides that run through rectangle r."""
        out = []
        for i in range(len(self.pts)):
            ax, c, lo, hi, _o = self.side(i)
            if r[ax] + EPS < c < r[ax + 2] - EPS and min(hi, r[3 - ax]) - max(lo, r[1 - ax]) > EPS:
                out.append(i)
        return out

    def moved(self, moves):
        """This view with sides moved outward: {index: ft}."""
        v = View.__new__(View)
        v.__dict__.update(self.__dict__)
        pts = [list(p) for p in self.pts]
        for i, d in moves.items():
            ax, c, _lo, _hi, out = self.side(i)
            for j in (i, (i + 1) % len(pts)):
                pts[j][ax] = c + out * d
        v.blocks = []
        for b in self.blocks:
            if b.side in moves:
                ax, _c, _lo, _hi, out = self.side(b.side)
                d = out * moves[b.side]
                b = b.moved(d if ax == 0 else 0.0, 0.0 if ax == 0 else d)
            v.blocks.append(b)
        v.pts, v._sides = [tuple(p) for p in pts], None
        return v


class Need(object):
    """The box and what it needs around it (feet). front None: open to the next space."""
    least = MIN_DEPTH_FT                # the least clear depth chosen by itself (standing.least_depth)

    def __init__(self, width, t, gap, back_gap, front, entry_side, entry, top):
        self.width = width              # callable(door count) -> exterior width
        self.t, self.gap, self.back_gap, self.front = t, gap, back_gap, front
        self.entry_side, self.entry, self.top = entry_side, entry, top

    def zones(self, box):
        """[(what it is, rect, the room's door spaces may overlap it)]; the first is the box with its air gaps."""
        x0, y0, x1, y1 = box
        out = [(u"the box", (x0 - self.gap, y0 - self.back_gap, x1 + self.gap, y1), False)]
        far = y1
        if self.front is not None:
            far = y1 + self.front
            out.append((u"the aisle in front of the doors", (x0, y1, x1, far), True))
        if self.entry_side:
            mid, w = 0.5 * (y0 + y1), 0.5 * C.ENTRY_SPACE_W_IN * IN

            def beside(d, a, b):
                return (x0 - d, a, x0, b) if self.entry_side == "Left" else (x1, a, x1 + d, b)
            out.append((u"the space at the entry door", beside(self.entry, mid - w, mid + w), True))
            if self.front is not None:
                out.append((u"the path to the entry door", beside(C.PATH_MIN_IN * IN, mid, far), True))
        return out


def front_rect(w, front):
    """Local rectangle of the aisle in front of wing w's doors; doors on the outside: it goes round the corner."""
    a0, a1 = w.front_span()
    if w.corner and not w.inside:
        a0, a1 = (a0 - front, a1) if w.corner == "Left" else (a0, a1 + front)
    return SH.Rect(a0, -front, a1, 0.0)


class LNeed(Need):
    """An L: s is the window's settings. sized() gives the need of one size, with its wings; only that has zones."""

    def __init__(self, s, t, gap, back_gap, front, entry, top):
        Need.__init__(self, None, t, gap, back_gap, front, None, entry, top)
        self.s, self.ws, self.size = s, [], _Settings(s)
        self.turn, self.inside = s.SelectedTurn.key, s.SelectedDoorsFace.key == "inside"
        self.entry_end = {"1": 0, "2": 1}.get(s.SelectedEntryEnd.key)
        self.entry_side = None if self.entry_end is None else "end"

    def sized(self, n, d, n2, d2):
        """Raises shape.ShapeError when a wing would not reach past the corner."""
        z = self.size
        z.SelectedTurn.key, z.SelectedDoorsFace.key = self.turn, "inside" if self.inside else "outside"
        z.SelectedEntryEnd.key = "none" if self.entry_end is None else str(self.entry_end + 1)
        ws = SH.wings(z, n, d, n2, d2)
        out = self.like()
        out.ws = ws
        return out

    def like(self):
        """A copy to change."""
        out = LNeed.__new__(LNeed)
        out.__dict__.update(self.__dict__)
        return out

    def box_in(self, view):
        """Wing 1's rectangle in the view: the L stands in the corner at its end of the reference wall."""
        one, two = self.ws
        y0, left = self.back_gap, self.turn == "left"
        if self.inside:
            x0 = self.back_gap if left else view.length - self.back_gap - one.length
        else:
            x0 = -self.back_gap - two.depth if left else view.length + self.back_gap + two.depth - one.length
        return (x0, y0, x0 + one.length, y0 + one.depth)

    def zones(self, box):
        x0, y1 = box[0], box[3]
        parts = []
        for w in self.ws:
            def put(name, r, soft, w=w):
                q = w.rect_uv(r)
                parts.append((name, (x0 + q.u0, y1 - q.v1, x0 + q.u1, y1 - q.v0), soft))
            c, e = (self.back_gap if w.inside else 0.0), self.gap
            a0, a1 = (-c, w.length + e) if w.corner == "Left" else (-e, w.length + c)
            put(u"the box", SH.Rect(a0, 0.0, a1, w.depth + self.back_gap), False)
            n = u" of wing {0}".format(w.i + 1)
            if self.front is not None:
                put(u"the aisle in front of the doors" + n, front_rect(w, self.front), True)
            if w.entry:
                h = 0.5 * C.ENTRY_SPACE_W_IN * IN

                def beside(d, a, b):
                    return SH.Rect(-d, a, 0.0, b) if w.entry == "Left" else SH.Rect(w.length, a, w.length + d, b)
                put(u"the space at the entry door", beside(self.entry, w.entry_b - h, w.entry_b + h), True)
                if self.front is not None:
                    put(u"the path to the entry door", beside(C.PATH_MIN_IN * IN, -self.front, w.entry_b), True)
        return sorted(parts, key=lambda p: p[0] != u"the box")                           # the box first


class _Key(object):
    def __init__(self, key):
        self.key = key


class _Settings(object):
    """What shape.wings needs of the window's settings, as plain values: a search asks for them thousands of times."""

    def __init__(self, s):
        self.SelectedShape, self.SelectedDoorSize = s.SelectedShape, s.SelectedDoorSize
        self.SelectedPanelThickness, self.FrameExtraFt = s.SelectedPanelThickness, s.FrameExtraFt
        self.SelectedHingeSide, self.AddDoorShelving = s.SelectedHingeSide, s.AddDoorShelving
        self.SelectedTurn, self.SelectedDoorsFace, self.SelectedEntryEnd = _Key(""), _Key(""), _Key("")
        self.keep_door_layout = None
        self._shelf = s.get_door_shelf_spec() if s.AddDoorShelving else None

    def get_door_shelf_spec(self):
        return self._shelf


class Fit(object):
    n2 = depth2 = None                  # an L's second wing

    def __init__(self, view, need, n, depth, box, moves=None, why=u""):
        self.view, self.need, self.n, self.depth, self.box = view, need, n, depth, box
        self.moves = moves or {}        # {side index: ft outward}
        self.why = why                  # why it does not fit
        self.ok = not why

    @property
    def after(self):
        """The room with the walls where they will be."""
        return self.view.moved(self.moves) if self.moves else self.view


def problems(view, need, box):
    """[(zone, side index or None, Block or None)] of what is in the way."""
    out = []
    for name, r, soft_ok in need.zones(box):
        cut = view.cut_by(r)
        if not cut and not view.has(0.5 * (r[0] + r[2]), 0.5 * (r[1] + r[3])):
            out.append((name, None, None))
        out += [(name, i, None) for i in cut]
        for b in view.blocks:
            if not (b.soft and soft_ok) and b.z0 < need.top - EPS and _hit(r, b.rect):
                out.append((name, None, b))
    return out


def _fits(view, need, box):
    for _n, r, soft_ok in need.zones(box):
        if view.cut_by(r) or not view.has(0.5 * (r[0] + r[2]), 0.5 * (r[1] + r[3])):
            return False
        if any(not (b.soft and soft_ok) and b.z0 < need.top - EPS and _hit(r, b.rect) for b in view.blocks):
            return False
    return True


def _starts(view, need, w):
    """x where a box w wide can stand: tight to each wall or thing beside it."""
    xs = [view.side(i)[1] for i in range(len(view.pts)) if view.side(i)[0] == 0]
    for b in view.blocks:
        xs += [b.rect[0], b.rect[2]]
    out = set()
    path = C.PATH_MIN_IN * IN
    for x in xs:
        for off in set((0.0, need.gap, need.entry, path)):
            out.add(round(x + off, 6))
            out.add(round(x - off - w, 6))
    return sorted(x for x in out if x >= need.gap - EPS - 1e-6 and x + w <= view.length - need.gap + EPS)


def place(view, need, n, depth, keep="left"):
    """The box for n doors and a clear depth where it fits, or None. keep: which end of the reference wall."""
    w, y0 = need.width(n), need.back_gap
    y1 = y0 + depth + 2 * need.t
    good = [x for x in _starts(view, need, w) if _fits(view, need, (x, y0, x + w, y1))]
    if not good:
        return None
    if keep == "right":
        x = good[-1]
    elif keep == "center":
        x = 0.5 * (good[0] + good[-1])
        if not _fits(view, need, (x, y0, x + w, y1)):
            x = min(good, key=lambda g: abs(g - x))
    else:
        x = good[0]
    return (x, y0, x + w, y1)


def _depths(view, need, deepest):
    lim = [view.side(i)[1] for i in range(len(view.pts)) if view.side(i)[0] == 1]
    lim += [b.rect[1] for b in view.blocks]
    out = set()
    for y in lim:
        for f in (0.0, need.front or 0.0):
            d = y - f - need.back_gap - 2 * need.t
            d = math.floor(min(d, deepest) * 12.0 + 1e-3) / 12.0              # whole inches
            if d >= need.least - EPS:
                out.add(d)
    return sorted(out, reverse=True)


def best(view, need, keep="left", deepest=AUTO_DEPTH_FT):
    """The Fit with the most doors, then the greatest depth; None when not even one door fits."""
    if isinstance(need, LNeed):
        return _l_best(view, need, deepest)
    depths = _depths(view, need, deepest)
    for n in range(MAX_DOORS, 0, -1):
        if need.width(n) + 2 * need.gap > view.length + EPS:
            continue
        for d in depths:
            box = place(view, need, n, d, keep)
            if box is not None:
                return Fit(view, need, n, d, box)
    return None


def _why(view, bad):
    name, i, b = bad[0]
    if b is not None:
        return u"{0} is in {1}".format(b.name, name)
    return u"no room for {0}".format(name) + (u" at the {0}".format(view.edges[i].label) if i is not None else u"")


def corner_kind(view, turn):
    """What is at the turn's end of the reference wall: "inside" a corner of the room, "outside" one that sticks into it."""
    n = len(view.pts)
    i = (view.k + 2) % n if turn == "left" else (view.k - 1) % n
    return "inside" if view.pts[i][1] > 0.0 else "outside"


def corner_side(view, turn):
    """Index of the side wing 2 stands against."""
    return (view.k + (1 if turn == "left" else -1)) % len(view.pts)


def corner_at(view, wall_id):
    """(turn, "inside" / "outside") for wing 2 against this wall; None when it does not meet the reference wall."""
    for turn in ("left", "right"):
        if wall_id in view.edges[corner_side(view, turn)].ids:
            return turn, corner_kind(view, turn)
    return None


def _l_why(view, need):
    """Why the L cannot stand at its corner at all, or None."""
    if not view.edges[corner_side(view, need.turn)].solid:
        return u"there is no wall for wing 2 at the {0} end of the reference wall".format(need.turn)
    if corner_kind(view, need.turn) != ("inside" if need.inside else "outside"):
        return u"the corner at the {0} end of the reference wall {1}".format(
            need.turn, u"sticks into the room: the glass doors go on the outside of the L" if need.inside else
            u"is a corner of the room: the glass doors go on the inside of the L")
    return None


def _l_fit(view, need, n, d, n2, d2):
    """Fit of an L of this size where it stands (not checked), or None when it has no such size."""
    try:
        sized = need.sized(n, d, n2, d2)
    except SH.ShapeError:
        return None
    f = Fit(view, sized, n, d, sized.box_in(view))
    f.n2, f.depth2 = n2, d2
    return f


def _l_best(view, need, deepest):
    """The L with the most doors, then the largest floor."""
    if _l_why(view, need):
        return None
    xs, ys = [p[0] for p in view.pts], [p[1] for p in view.pts]
    span = (max(xs) - min(xs), max(ys) - min(ys))
    dw = need.s.SelectedDoorSize.width_ft
    found, tops = {}, {}

    def d0(i, di, dj):
        return di if i == 0 else dj

    def fits(i, k, di, dj):
        """Wing i with k doors, di deep, beside a wing dj deep (its own zones only)."""
        f = _l_fit(view, need, *((k, di, MAX_DOORS, dj) if i == 0 else (MAX_DOORS, dj, k, di)))
        if f is None:
            return None
        f.need.ws = [f.need.ws[i]]
        return _fits(view, f.need, f.box)

    def blocked(i, k, di, dj):
        """True when its box or its aisle is in the way: they grow with the doors, so more doors are too."""
        f = _l_fit(view, need, *((k, di, MAX_DOORS, dj) if i == 0 else (MAX_DOORS, dj, k, di)))
        if f is None:
            return False
        w = f.need.ws[i]
        f.need.ws, w.entry = [w], None
        for _n, r, soft_ok in f.need.zones(f.box):
            if view.cut_by(r) or any(not (b.soft and soft_ok) and b.z0 < need.top - EPS and _hit(r, b.rect) for b in view.blocks):
                return True
        return False

    def top(i, di, dj):
        """No more doors than this in wing i: what the room's length holds, with the space at its entry door."""
        key = (i, di, dj)
        if key not in tops:
            one = _l_fit(view, need, MAX_DOORS, d0(i, di, dj), MAX_DOORS, d0(1 - i, di, dj)).need.ws[i]
            spare = span[i] - (one.length - MAX_DOORS * dw) - need.gap - (max(need.gap, need.entry) if one.entry else need.gap)
            if not need.inside:
                spare += dj + 2.0 * one.t
            tops[key] = max(0, min(MAX_DOORS, int((spare + 1e-3) / dw)))
        return tops[key]

    def most(i, di, dj):
        """Most doors of wing i."""
        key = (i, di, dj)
        if key not in found:
            found[key] = 0
            lo, hi = 0, top(i, di, dj)
            if hi and fits(i, hi, di, dj):
                found[key] = hi
                return hi
            hi = max(0, hi - 1)
            while lo < hi:                                  # the most doors whose box and aisle have room
                k = (lo + hi + 1) // 2
                if blocked(i, k, di, dj):
                    hi = k - 1
                else:
                    lo = k
            for k in range(lo, 0, -1):                      # the space at the entry door: one by one
                ok = fits(i, k, di, dj)
                if ok is None:
                    break
                if ok:
                    found[key] = k
                    break
        return found[key]

    std = [need.least] + [x for x in (8.0, 9.0, 10.0, 11.0, 12.0) if need.least < x <= deepest]
    best_key, out = None, None
    # the least only when nothing deeper stands there: the least a wing can be. The most doors it could have first
    todo = [(min(d, d2) > need.least, top(0, d, d2) + top(1, d2, d), -j, d, d2)
            for j, (d, d2) in enumerate((d, d2) for d in std for d2 in std)]
    for deeper, can, j, d, d2 in sorted(todo, reverse=True):
        if best_key is not None and (deeper, can) < best_key[:2]:
            break                                           # none of the rest has as many doors
        n = most(0, d, d2)
        n2 = most(1, d2, d) if n else 0
        f = _l_fit(view, need, n, d, n2, d2) if n and n2 else None
        key = (deeper, n + n2, SH.area(SH.outline(f.need.ws)), -abs(n - n2), j) if f else None
        if f is not None and (best_key is None or key > best_key) and _fits(view, f.need, f.box):
            best_key, out = key, f
    return out


def stand(view, need, size, keep="left"):
    """The Fit of a size, (doors, depth, wing 2 doors, its depth), in the room as it is, or None."""
    n, depth, n2, depth2 = size
    if isinstance(need, LNeed):
        if _l_why(view, need):
            return None
        f = _l_fit(view, need, n, depth, n2, depth2)
        return f if f is not None and _fits(view, f.need, f.box) else None
    box = place(view, need, n, depth, keep)
    return Fit(view, need, n, depth, box) if box is not None else None


def solve(view, need, n, depth, keep="left", n2=None, depth2=None):
    """The Fit for a typed size: where it fits, else in the corner with the reason it does not. None for an L of a size
    that does not exist."""
    f = stand(view, need, (n, depth, n2, depth2), keep)
    if f is not None:
        return f
    if isinstance(need, LNeed):
        f = _l_fit(view, need, n, depth, n2, depth2)
        if f is None:
            return None
        why = _l_why(view, need) or _why(view, problems(view, f.need, f.box))
    else:
        w, y0, end = need.width(n), need.back_gap, "right" if keep == "right" else "left"
        off = need.gap if need.entry_side != end.capitalize() else max(need.gap, need.entry, C.PATH_MIN_IN * IN)
        x0 = off if end == "left" else view.length - off - w
        f = Fit(view, need, n, depth, (x0, y0, x0 + w, y0 + depth + 2 * need.t))
        bad = problems(view, need, f.box)
        why = _why(view, bad) if bad else u"the {0} is too short for it".format(view.edges[view.k].label)
    f.why, f.ok = why, False
    return f


def moves_text(f):
    seen, out = set(), []
    for i, d in sorted(f.moves.items()):
        e = f.view.edges[i]
        key = (e.ids, round(d, 4))
        if key not in seen:
            seen.add(key)
            out.append(u"{0} {1} out".format(e.label, ft_in(d)))
    return u", ".join(out)


# ---------------------------------------------------------------------------------------------------------------------
# From the window's settings
# ---------------------------------------------------------------------------------------------------------------------
def _inches(text, default):
    try:
        return max(0.0, float(str(text).strip().rstrip('"')))
    except Exception:
        return default


def clear_in(s, what, minimum=None):
    """Inches kept clear: "front" (glass doors) or "entry". What is typed, else the preferred size or code minimum."""
    use_min = minimum or s.UseMinimums
    if what == "front":
        auto = C.FRONT_MIN_IN if use_min else max(C.FRONT_MIN_IN, s.SelectedDoorSize.width_in + C.PATH_MIN_IN)
        return _inches(s.FrontClearIn, auto)
    auto = C.ENTRY_MIN_IN if use_min else C.ENTRY_PREF_IN
    return _inches(s.EntryClearIn, auto)


def need_for(s, minimum=None, entry=None):
    """Need from view model s (LNeed for an L). minimum: the code minimum where nothing is typed. entry: the entry door on this side ("Left", "Right") in place of the one set."""
    t = s.SelectedPanelThickness.thickness_ft
    jambs = s.SelectedHingeSide.left_ft + s.SelectedHingeSide.right_ft
    dw, fe = s.SelectedDoorSize.width_ft, s.FrameExtraFt
    gap = _inches(s.WallGapIn, C.WALL_GAP_IN) * IN
    frozen = C.BOX_TYPES[s.SelectedBoxType.key].frozen
    wall = entry or (s.SelectedSideDoor.wall if s.SelectedSideDoor is not None else None)
    drains = s.AddEquipment and s.AddLines and not RF.drop_for(s.SelectedDrainDrop.key, frozen, wall).inside
    back = max(gap, RF.DRAIN_OUT + 2.0 * IN) if drains else gap
    front = clear_in(s, "front", minimum) * IN if s.SelectedFrontMode.key == "aisle" else None
    if SH.is_l(s):
        return LNeed(s, t, gap, back, front, clear_in(s, "entry", minimum) * IN, s.SelectedCeilingHeight.height_ft + t)
    return Need(lambda n: n * dw + fe + jambs + 2 * t, t, gap, back, front, wall, clear_in(s, "entry", minimum) * IN,
                s.SelectedCeilingHeight.height_ft + t)


def with_offers(fs, offers):
    """The findings fs, the first with the two least changes as its buttons."""
    if fs and offers:
        fixes = [(o.title, o.fix[1]) for o in offers[:2]] + [None]
        fs[0].fix, fs[0].alt = fixes[:2]
    return fs


def findings(s, f, offers=()):
    """Checks of the Fit f for settings s. offers: findings of what makes it fit (offers.find), the least change first."""
    out, v, need = [], f.view, f.need
    add = out.append
    if f.ok:
        add(R.Finding("room_fit", R.PASS, u"Fits {0}".format(v.name), u"{0}, {1} to the walls".format(
            _size(f), ft_in(need.gap)), None))
    else:
        fixes = [(o.title, o.fix[1]) for o in offers[:2]]
        if not fixes and isinstance(need, LNeed):
            fixes = [next(((u"Wing 2 on the {0}, doors {1}".format(t, k), {"turn": t, "face": k, "fit_room": True})
                            for t in (need.turn, "left", "right") for k in (corner_kind(v, t),)
                            if (t, k) != (need.turn, "inside" if need.inside else "outside")
                            and v.edges[corner_side(v, t)].solid), None)]
        fix, alt = (fixes + [None, None])[:2]
        add(R.Finding("room_fit", R.FAIL, u"Does not fit {0}".format(v.name), f.why[:1].upper() + f.why[1:] + u".", None, fix, alt))
    if f.moves:
        add(R.Finding("room_moves", R.WARN, u"Place moves: " + moves_text(f),
                      u"You are asked before anything moves.", None))
    if need.front is not None:
        a = need.front * 12.0
        ok = a >= C.FRONT_MIN_IN - 0.01
        full = max(C.FRONT_MIN_IN, s.SelectedDoorSize.width_in + C.PATH_MIN_IN)
        add(R.Finding("front_space", R.PASS if ok else R.FAIL, u"{0:.0f}\" clear in front of the glass doors".format(a),
                      (u"A {0:.0f}\" aisle also lets people pass an open door.".format(full) if a < full - 0.01 else
                       u"People can pass an open door.") if ok else u"At least {0:.0f}\" is needed.".format(C.FRONT_MIN_IN),
                      "front_space", None if ok else (u"Use {0:.0f}\"".format(full), {"front_in": ""})))
    else:
        walls = _l_in_front(f) if f.n2 else [
                 v.edges[i].label for i in range(len(v.pts)) if v.side(i)[0] == 1 and v.side(i)[4] > 0 and v.edges[i].solid
                 and -EPS <= v.side(i)[1] - f.box[3] < C.FRONT_MIN_IN * IN
                 and min(v.side(i)[3], f.box[2]) - max(v.side(i)[2], f.box[0]) > 0.1]
        if walls:
            add(R.Finding("front_wall", R.WARN, u"The {0} stands in front of the glass doors".format(walls[0]),
                          u"Open it up there: the tool does not cut walls.", None))
        else:
            add(R.Finding("front_space", R.INFO, u"Keep {0:.0f}\" clear in front of the glass doors".format(C.FRONT_MIN_IN),
                          u"That space is outside this room and not checked.", "front_space"))
    if need.entry_side:
        a = need.entry * 12.0
        ok = a >= C.ENTRY_MIN_IN - 0.01
        add(R.Finding("entry_space", R.PASS if ok else R.FAIL, u"{0:.0f}\" clear at the entry door".format(a),
                      u"" if a >= C.ENTRY_PREF_IN - 0.01 else (
                          u"Enough for the exit path; a wheelchair user opening it needs {0:.0f}\".".format(C.ENTRY_PREF_IN)
                          if ok else u"At least {0:.0f}\" is needed.".format(C.ENTRY_MIN_IN)),
                      "entry_space", None if ok else (u"Use {0:.0f}\"".format(C.ENTRY_PREF_IN), {"entry_in": ""})))
    if v.ceiling_z is not None and need.top > v.ceiling_z - EPS:
        add(R.Finding("room_ceiling", R.FAIL, u"Box top {0} is above the ceiling at {1}".format(
            ft_in(need.top), ft_in(v.ceiling_z)), u"Use a lower box, or open the ceiling over it.", None))
    return out


def _l_in_front(f):
    """Labels of the walls close in front of an L's glass doors."""
    v, out = f.view, []
    for w in f.need.ws:
        r = front_rect(w, C.FRONT_MIN_IN * IN)
        q = w.rect_uv(SH.Rect(r.u0 + 0.1, r.v0, r.u1 - 0.1, 0.01))
        x0, y1 = f.box[0], f.box[3]
        out += [v.edges[i].label for i in v.cut_by((x0 + q.u0, y1 - q.v1, x0 + q.u1, y1 - q.v0)) if v.edges[i].solid]
    return out


def _size(f):
    if f.n2:
        deep = ft_in(f.depth) if abs(f.depth - f.depth2) < EPS else ft_in(f.depth) + u" and " + ft_in(f.depth2)
        return u"{0} + {1} doors, {2} deep".format(f.n, f.n2, deep)
    return u"{0} doors, {1} deep".format(f.n, ft_in(f.depth)) if f.n != 1 else u"1 door, {0} deep".format(ft_in(f.depth))


def _worth(f):
    """What makes one fit better than another."""
    if f is None:
        return (0, 0.0)
    return (f.n + f.n2, SH.area(SH.outline(f.need.ws))) if f.n2 else (f.n, f.depth)


def room_picture(view):
    """picture() of the room alone, when no cooler fits it."""
    n = len(view.pts)

    def uv(p):
        return p[0], -p[1]
    sides = [(i, uv(view.pts[i]), uv(view.pts[(i + 1) % n]), "ref" if i == view.k else
              ("wall" if view.edges[i].solid else "open")) for i in range(n)]
    things = [((b.rect[0], -b.rect[3], b.rect[2], -b.rect[1]), b.name) for b in view.blocks]
    us, vs = [p[0] for p in view.pts], [-p[1] for p in view.pts]
    return dict(sides=sides, things=things, zones=[], extent=(min(us), min(vs), max(us), max(vs)))


def picture(f):
    """The room round the box for the plan view, in the cooler frame (u, v): dict(sides [(index, (u, v), (u, v), style)],
    things [(rect, name)], zones [(rect, name, ok)], extent). Styles: ref, wall, open, moved (where a wall goes)."""
    x0, y1 = f.box[0], f.box[3]

    def uv(p):
        return (p[0] - x0, y1 - p[1])

    def rect(r):
        return (r[0] - x0, y1 - r[3], r[2] - x0, y1 - r[1])
    v, sides = f.view, []
    n = len(v.pts)
    for i in range(n):
        style = "ref" if i == v.k else ("wall" if v.edges[i].solid else "open")
        sides.append((i, uv(v.pts[i]), uv(v.pts[(i + 1) % n]), style))
    if f.moves:
        a = f.after
        sides += [(i, uv(a.pts[i]), uv(a.pts[(i + 1) % n]), "moved") for i in f.moves]
    bad = set(p[0] for p in problems(f.after, f.need, f.box))
    zones = [(rect(r), name, name not in bad) for name, r, _s in f.need.zones(f.box) if name != u"the box"]
    things = [(rect(b.rect), b.name) for b in v.blocks if b.z0 < f.need.top]
    e = SH.extent(f.need.ws) if f.n2 else (0.0, 0.0, f.box[2] - x0, y1 - f.box[1])
    us = [p[k][0] for p in sides for k in (1, 2)] + [e[0], e[2]]
    vs = [p[k][1] for p in sides for k in (1, 2)] + [e[1], e[3]]
    return dict(sides=sides, things=things, zones=zones, extent=(min(us), min(vs), max(us), max(vs)))
