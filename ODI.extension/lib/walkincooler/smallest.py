# -*- coding: utf-8 -*-
"""The smallest cooler that works when there is no room (docs/LAYOUT_STANDARD.md, step 6). The user gives the number of glass
doors, or the storage area; the tool finds the depth (and for an area the doors) with the least floor, counting the aisle
in front of the glass doors and the space at the entry door.

find()    the Size to take, the one to offer beside it, and the smallest of all.
floor()   the floor a size takes: the rectangle round the box and the spaces people need.

Sizes are in whole inches. The floor is worked out for every size (a quick sum), the checks are then run from the smallest
on until one passes. Pure Python (no Revit)."""

import math

from walkincooler import roomfit as RO
from walkincooler import shape as SH
from walkincooler import standing as ST

IN = 1.0 / 12.0
SPARE = 1.05                    # a preference may cost this much floor
DEEP_FT = RO.AUTO_DEPTH_FT      # the preference: not deeper than this, then the most doors
DEEPEST_FT = 30.0
LOOK = 60                       # sizes whose checks are run at most


class Size(object):
    """doors, depth (an L: both wings), along x out: the floor it takes, ft; clear: storage area, sq ft."""

    def __init__(self, size, end, along, out, clear):
        self.size, self.end, self.along, self.out, self.clear = size, end, along, out, clear
        self.bad = ()

    @property
    def floor(self):
        return self.along * self.out

    @property
    def doors(self):
        return self.size[0] + (self.size[2] or 0)

    @property
    def deep(self):
        return max(self.size[1], self.size[3] or 0.0)

    def text(self):
        return u"{0}: {1} × {2}, {3:.0f} sq ft of floor".format(size_text(self.size), RO.ft_in(self.along), RO.ft_in(self.out), self.floor)


def size_text(size):
    n, d, n2, d2 = size
    if not n2:
        return u"{0} door{1}, {2} deep".format(n, u"" if n == 1 else u"s", RO.ft_in(d))
    return u"{0} + {1} doors, {2} deep".format(n, n2, RO.ft_in(d) if abs(d - d2) < 1e-6 else RO.ft_in(d) + u" and " + RO.ft_in(d2))


def area_of(s):
    """The storage area typed, sq ft, or None."""
    try:
        x = float(str(s.StorageArea).strip())
        return x if x > 0.0 else None
    except (TypeError, ValueError):
        return None


def floor(s, need, size, end=None):
    """The Size with the floor it takes, or None when an L has no such size. end: the wing with the entry door."""
    n, d, n2, d2 = size
    try:
        if n2:
            at = need.like()
            if end in ("1", "2"):
                at.entry_end = int(end) - 1
            ws = SH.wings(s, n, d, n2, d2)
            sized = at.sized(n, d, n2, d2)
            box = (0.0, 0.0, sized.ws[0].length, sized.ws[0].depth)
            rects = [z[1] for z in sized.zones(box)]
        else:
            ws = SH.wings(s, n, d)
            box = (0.0, 0.0, need.width(n), d + 2.0 * need.t)
            rects = [z[1] for z in need.zones(box)]
    except SH.ShapeError:
        return None
    if not ws:
        return None
    return Size(size, end, max(r[2] for r in rects) - min(r[0] for r in rects), max(r[3] for r in rects) - min(r[1] for r in rects),
                SH.clear_area(ws))


def _up(x):
    """x up to the next whole inch, ft."""
    return math.ceil(x * 12.0 - 1e-4) / 12.0


def _depth_for(s, need, n, n2, area, least):
    """The least depth, whole inches, at which n (and n2) doors hold the area, or None."""
    lo, hi = int(round(_up(least) * 12.0)), int(DEEPEST_FT * 12.0)

    def holds(i):
        z = floor(s, need, (n, i * IN, n2, i * IN if n2 else None))
        return z is not None and z.clear >= area - 1e-6
    if not holds(hi):
        return None
    while lo < hi:
        mid = (lo + hi) // 2
        if holds(mid):
            hi = mid
        else:
            lo = mid + 1
    return hi * IN


def _ends(s):
    if not SH.is_l(s):
        return (None,)
    return (s.SelectedEntryEnd.key,) if s.FixEntry or s.SelectedEntryEnd.key == "none" else ("1", "2")


def _for_doors(s, need, least):
    """Sizes of the doors set."""
    n, n2 = s.get_parsed_door_count(), s.get_parsed_door_count_2() if SH.is_l(s) else None
    if not n or (SH.is_l(s) and not n2):
        return []
    a, b = int(round(_up(least) * 12.0)), int(round(DEEP_FT * 12.0))
    if not n2:
        return [(n, i * IN, None, None) for i in range(a, b + 1)]
    return [(n, i * IN, n2, j * IN) for i in range(a, b + 1, 3) for j in range(a, b + 1, 3)]


def _for_area(s, need, area, least):
    """Sizes that hold the area: for every number of doors the least depth."""
    if not SH.is_l(s):
        got = [(n, _depth_for(s, need, n, None, area, least)) for n in range(1, RO.MAX_DOORS + 1)]
        return [(n, d, None, None) for n, d in got if d is not None]
    out, best, seen = [], None, set()

    def look(n, n2):
        if (n, n2) in seen or not (1 <= n <= RO.MAX_DOORS and 1 <= n2 <= RO.MAX_DOORS):
            return None
        seen.add((n, n2))
        d = _depth_for(s, need, n, n2, area, least)
        if d is None:
            return None
        out.append((n, d, n2, d))
        return floor(s, need, out[-1]).floor
    for n in range(1, RO.MAX_DOORS, 4):                    # coarse, then round the best of them
        for n2 in range(1, RO.MAX_DOORS, 4):
            f = look(n, n2)
            if f is not None and (best is None or f < best[0]):
                best = (f, n, n2)
            if f is not None and best[0] * 1.5 < f:        # longer only gets larger
                break
    while best is not None:
        _f, n, n2 = best
        near = [(look(n + i, n2 + j), n + i, n2 + j) for i in range(-3, 4) for j in range(-3, 4)]
        near = [x for x in near if x[0] is not None]
        if not near or min(near)[0] >= best[0] - 1e-9:
            break
        best = min(near)
    return out


def _first(s, sizes):
    """The first of sizes whose own checks pass; when none does, the one with the least to settle."""
    best = None
    for z in sizes[:LOOK]:
        z.bad = tuple(ST.own_breaks(s, z.size, z.end))
        if not z.bad:
            return z
        if best is None or len(z.bad) < len(best.bad):
            best = z
    return best


def find(s):
    """(the Size to take, the Size to offer beside it or None, the smallest Size), or None when nothing is asked for or
    nothing holds it."""
    need, least, area = RO.need_for(s), ST.least_depth(s), area_of(s)
    sizes = _for_area(s, need, area, least) if area else _for_doors(s, need, least)
    all_ = [z for z in (floor(s, need, x, e) for x in sizes for e in _ends(s)) if z is not None]
    all_.sort(key=lambda z: (round(z.floor, 4), z.deep, -z.doors, z.end != s.SelectedEntryEnd.key))
    low = _first(s, all_)
    if low is None:
        return None
    ok = [z for z in all_ if z.floor <= low.floor * SPARE + 1e-6 and z.deep <= DEEP_FT + 1e-6] if area else []
    take = low
    if ok:
        z = _first(s, sorted(ok, key=lambda z: (-z.doors, z.floor)))
        take = z if len(z.bad) <= len(low.bad) else low
    beside = None
    if area and take.deep > DEEP_FT + 1e-6:
        beside = _first(s, [z for z in all_ if z.deep <= DEEP_FT + 1e-6])
    return take, beside, low


def put(s, z):
    """Make it the settings."""
    n, d, n2, d2 = z.size
    s.DoorCount, s.ClearDepthFt = str(n), ST.feet(d)
    if n2:
        s.DoorCount2, s.ClearDepth2Ft = str(n2), "" if abs(d - d2) < 1e-6 else ST.feet(d2)
        s.select_key("EntryEnd", z.end)
