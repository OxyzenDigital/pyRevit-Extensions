# -*- coding: utf-8 -*-
"""Moving an item in a planned single-user restroom: to the next place it can stand, the others making room (as in
Commercial Kitchen: commkitchen/arrange.py).

  move    past its neighbour on the wall, to the end of the free wall, then round the corner onto the next wall and so on
          round the room. A place that would break a check is passed over for the next one.
  nudge   1" along its wall; what it touches gives way.

Who gives way, in this order:
  1. What takes floor goes first, in the order WC, lavatory, urinal, changing station (ORDER), and never gives way to what
     hangs on a wall. When one of them moves, the others keep their place if they can, else go to the nearest one. Where
     that does not clear a place, what hangs on the walls is let go and placed round it anew, then the fixtures after it in
     the order as well (levels): it gets the nearest place that can be cleared at all.
  2. What serves something stays by it (layout.home): mirror, soap and receptacle by the lavatory, napkin disposal and
     seat covers by the WC, the switch by the door's latch, the emergency light over the door. They go along when it moves.
  3. The rest goes to the nearest free place on its wall, else where the layout would put it.
The WC goes from corner to corner (wc_walk), its bars and paper with it, and the room is laid out again round it: the
caller does that. The door and the sign do not move here.

Nothing is taken that makes a check fail which passed, or that leaves an item out. The caller gives try_at(), which
lays the room out with the moved item pinned, the others held softly (layout.place_pinned), those in `free` let go.

Pure Python (CPython-testable). Inches, in the layout's own frame."""

from adarestroom import catalog as C
from adarestroom import layout as L
from adarestroom import sprites as SP

MOVABLE = ("lav", "urinal", "mirror", "baby", "napkin", "seat_cover", "switch", "soap", "towel", "dryer", "gfci",
           "hook", "emergency", "strobe")
ORDER = ("wc", "lav", "urinal", "baby")            # who makes room for whom
SERVES = {"emergency": "door", "mirror": "lav", "soap": "lav", "gfci": "lav", "switch": "door", "napkin": "wc", "seat_cover": "wc"}
FOLLOW_LAV = ("mirror", "soap", "gfci", "towel", "dryer")         # go along with the lavatory
NAMES = {"lav": u"lavatory", "door": u"door", "wc": u"water closet"}
STRUCTURE = ("door", "wc", "grab_side", "grab_rear", "grab_vert", "tp")
APART = 3.0              # places nearer than this are one place
MOVED = 0.6
ROUND = (("back", 1), ("right", 1), ("front", -1), ("left", -1))        # clockwise: the walls, and the way along each


# The WC's places: the wall it backs onto and the wall beside it (its 16"-18"), seen from the corridor, clockwise round
# the room. Each corner twice: once on either of its walls.
WC_SPOTS = (("back", "left"), ("back", "right"), ("right", "back"), ("right", "door"), ("door", "right"),
            ("door", "left"), ("left", "door"), ("left", "back"))
FIXED = {"door": u"step 1 (top) sets the door's end of the wall, Room > Door and corridor its leaf and offset",
         "sign": u"the code has it outside, by the door's latch",
         "grab_side": u"it goes with the WC, so move that", "grab_rear": u"it goes with the WC, so move that",
         "grab_vert": u"it goes with the WC, so move that", "tp": u"it goes with the WC, so move that"}


def spot_name(spot):
    """Where a place is, without left and right: the plan may be turned as the Revit view is."""
    if spot[0] == "back":
        return u"facing the door"
    if spot[0] == "door":
        return u"on the door wall"
    return u"on a side wall, " + (u"at the door's end" if spot[1] == "door" else u"in the far corner")


def wc_along(spot):
    """1: along its wall away from the wall beside it is clockwise round the room; else -1."""
    return 1 if WC_SPOTS.index(tuple(spot)) % 2 == 0 else -1


def wc_walk(spot, way):
    """The WC's other places in the order it comes by them, clockwise (1) or the other way (-1)."""
    i = WC_SPOTS.index(tuple(spot))
    return [WC_SPOTS[(i + way * k) % 8] for k in range(1, 8)]


class Result(object):
    """ok: taken. lay: the layout it gives, wall / along: where the item is, why: what kept it off nearer places."""

    def __init__(self, ok, why=u"", lay=None, wall=None, along=None, passed_over=False, free=()):
        self.free = tuple(free)              # what was let go for it (levels)
        self.ok, self.why, self.lay, self.wall, self.along = ok, why, lay, wall, along
        self.passed_over = passed_over


def holds(lay, key):
    """The items to hold where they are while `key` moves (they give way to it): all that do not go along with it."""
    return [it.key for it in lay.items if it.key in MOVABLE and it.key != key and it.wall is not None and
            not (key == "lav" and it.key in FOLLOW_LAV)]


def levels(lay, key, keep=()):
    """What to let go for `key`, a little more each time: nothing; what hangs on the walls (keep: not what you placed); then
    everything that comes after it in ORDER too."""
    if key not in L.FLOOR:
        return [()]
    on = [it.key for it in lay.items if it.key in MOVABLE and it.key != key and it.wall is not None]
    hung = tuple(k for k in on if k not in L.FLOOR)
    after = tuple(k for k in on if k in ORDER and ORDER.index(k) > ORDER.index(key))
    out = [()]
    for free in (tuple(k for k in hung if k not in keep), hung + after):
        if free not in out:
            out.append(free)
    return out


def _take(lay, key, wall, along, try_at, keep):
    """(Layout, what was let go, None) the first way `key` can stand there; (None, (), why) when none works."""
    why = None
    for free in levels(lay, key, keep):
        new = try_at(wall, along, free) if free else try_at(wall, along)
        bad = _judge(lay, new, key)
        if bad is None:
            return new, free, None
        why = why or bad
    return None, (), why


def wanted(lay, key, wall, along):
    """{item: (wall, along)}: `key` there, and where the others would stand. One it lands on goes to the side it came
    from: they change places. The rest stays. layout.soft_spot finds each the nearest free place to that."""
    it, out = lay.item(key), {key: (wall, along)}
    for k in holds(lay, key):
        o = lay.item(k)
        out[k] = (o.wall, o.along)
        if o.wall == wall == it.wall and abs(along - it.along) > APART and o.z0 < it.z1 and it.z0 < o.z1:
            s, apart = (1.0 if along > it.along else -1.0), (o.width + it.width) / 2.0 + L.WALL_GAP
            if (o.along - it.along) * s > 0 and abs(o.along - along) < apart:
                out[k] = (wall, along - s * apart)
    return out


def problems(lay):
    """{what is wrong: text}, so that a check which fails already does not stop a move."""
    out = {}
    for c in lay.failures:
        out[(c.ref, tuple(sorted(c.keys or ())), c.zone)] = c.text
    for k in lay.failed_place:
        out[("left out", k, None)] = u"no place left for the " + C.ACC[k].Label.split(u",")[0].split(u" (")[0].lower() \
            if k in C.ACC else u"no place left for the " + k
    return out


def _ground(lay, key):
    """The room with only what does not give way to `key`: a copy of lay to ask for places."""
    g = L.Layout(lay.cfg, lay.W, lay.D, lay.lav_pos, lay.door_pos, lay.swing, lay.urinal_pos)
    g.door = lay.door
    stay = STRUCTURE + (() if key in L.FLOOR else L.FLOOR + (("mirror",) if key != "mirror" else ()))
    others = set(MOVABLE) - set(stay)
    g.items = [i for i in lay.items if i.key in stay]
    g.insts = [i for i in lay.insts if i.key not in others and i.key != key]
    g.blockers = [i for i in lay.blockers if i.key not in others and i.key != key]
    for w, rows in lay._walls.items():
        g._walls[w] = [r for r in rows if r[4] not in others and r[4] != key and not r[4].startswith(("pin:", "hold:"))]
    return g


def places(lay, key, wall, ground=None):
    """Where `key` could stand on `wall`, were the others to give way: the ends of each free stretch, the places just
    past each neighbour, and a fixture's middle of the stretch. Centres, ascending."""
    g = ground or _ground(lay, key)
    it, spr = lay.item(key), SP.sprite(key, lay.cfg)
    near, L_ = L.home(g, key), L.wall_length(wall, lay.W, lay.D)
    if near is not None and not [1 for w, _a, _b in near if w == wall]:
        return []
    skip = (lambda k: k == "door_leaf") if key == "baby" and L._behind_door(lay) else None

    def ok(a):
        return L.stands(g, key, spr, wall, a, it.width, it.proj, it.z0, it.z1, skip, near)
    half = it.width / 2.0
    lo, hi = half + L.CORNER_GAP, L_ - half - L.CORNER_GAP
    if hi < lo - 0.01:
        return []
    grid = [lo + i for i in range(int(hi - lo + 1e-6) + 1)]
    if hi - grid[-1] > 0.01:
        grid.append(hi)
    runs, cur = [], None
    for a in grid:
        if ok(a):
            cur = (cur[0], a) if cur else (a, a)
        elif cur:
            runs.append(cur)
            cur = None
    if cur:
        runs.append(cur)
    out = []
    for a0, a1 in runs:
        out += [a0, a1]
        if key in ("lav", "urinal") and a1 - a0 > 12.0:
            out.append((a0 + a1) / 2.0)
    for o in lay.items:                             # past a neighbour at the same height: it changes places with it
        if o.key in MOVABLE and o.key != key and o.wall == wall and o.z0 < it.z1 and it.z0 < o.z1:
            for s in (-1, 1):
                for a in (o.along + s * (o.width / 2.0 - half), o.along + s * (o.width / 2.0 + half + L.WALL_GAP)):
                    if ok(a):
                        out.append(a)
    return sorted(out)


def walk(lay, key, way):
    """The places in the order `key` comes by them, going `way` round the room (1: back, right, front, left): [(wall,
    along)], from its own wall on round to the part of that wall behind it."""
    it, g = lay.item(key), _ground(lay, key)
    walls = [w for w, _s in ROUND]
    at = walls.index(it.wall)
    out = []
    for k in range(len(walls) + 1):
        wall, s = ROUND[(at + way * k) % 4]
        ps = places(lay, key, wall, g)
        if s * way < 0:
            ps = ps[::-1]
        if k in (0, 4):                             # ahead of it first, the rest of its own wall last
            ahead = [a for a in ps if (a - it.along) * s * way > APART]
            ps = ahead if k == 0 else [a for a in ps if (it.along - a) * s * way > APART]
        last = None
        for a in ps:
            if last is None or abs(a - last) > APART:
                out.append((wall, a))
                last = a
    return out


def _judge(lay, new, key):
    """Why `new` cannot be taken for `lay` with `key` moved; None: it can. In a room that fails already a fixture may go
    where as many checks fail, others than before."""
    had = problems(lay)
    has = problems(new)
    bad = [t for k, t in sorted(has.items(), key=lambda x: (x[0][0] != "left out", x[1])) if k not in had]
    if bad and len(has) >= max(len(had), 1) + (1 if had and key in L.FLOOR else 0):      # one problem for another: your call
        return bad[0]
    gone = set(i.key for i in lay.items if i.wall) - set(i.key for i in new.items)
    if gone:
        return u"no place left for the " + sorted(gone)[0]
    if key not in L.FLOOR and (lay.W, lay.D) == (new.W, new.D):
        for k in moved(lay, new):
            if k in L.FLOOR:
                return u"the {0} would have to move".format(NAMES.get(k, k))
    return None


HANGS = ("mirror", "soap", "towel", "dryer", "gfci", "hook", "napkin", "seat_cover", "strobe", "emergency")


def small_price(lay, new, key):
    """The fixture and its clearances are right there and nothing is left out, only a check on what hangs on the walls fails
    (the mirror facing the door): you can settle that."""
    had = problems(lay)
    if key not in L.FLOOR or set(i.key for i in lay.items if i.wall) - set(i.key for i in new.items):
        return False
    return all(k[0] != "left out" and k[1] and set(k[1]) <= set(HANGS) for k in problems(new) if k not in had)


def moved(lay, new, but=None):
    """The items that stand elsewhere in `new` (same size room)."""
    out = []
    for it in new.items:
        o = lay.item(it.key)
        if it.key != but and it.key in MOVABLE and it.wall and o is not None and (
                o.wall != it.wall or abs(o.along - it.along) > MOVED):
            out.append(it.key)
    return out


SLIDE = 2.0              # inches between the places tried along a fixture's own wall


def slide(lay, key, way, try_at, keep=()):
    """As far along its own wall as `key` can go from where it stands, the side `way` goes first: for a fixture with no other
    place. A Result, or None. The far end of the first stretch that works, so that one press takes it there."""
    it = lay.item(key)
    half, L_ = it.width / 2.0, L.wall_length(it.wall, lay.W, lay.D)
    lo, hi = half + L.CORNER_GAP, L_ - half - L.CORNER_GAP
    s = dict(ROUND)[it.wall] * way
    for d in (s, -s):
        best, a = None, it.along + d * (APART + 0.5)
        while lo - 0.01 <= a <= hi + 0.01:
            new, free, why = _take(lay, key, it.wall, a, try_at, keep)
            if why is None:
                best = Result(True, u"", new, it.wall, a, free=free)
            elif best is not None:
                break
            a += d * SLIDE
        if best is not None:
            return best
    return None


def move(lay, key, way, try_at, keep=(), settle=False):
    """The next place for `key` going `way` round the room. try_at(wall, along, free=()) -> Layout. keep: what
    you placed yourself, let go last. settle (the room's size stands): where no such place is clean, a fixture goes along
    its own wall, else to the nearest place at a small price."""
    it = lay.item(key)
    first = near = None
    for wall, a in walk(lay, key, way):
        new, free, why = _take(lay, key, wall, a, try_at, keep)
        if why is None:
            return Result(True, first or u"", new, wall, a, first is not None, free)
        first = first or why
        if settle and near is None:
            new = try_at(wall, a)
            if small_price(lay, new, key):
                near = Result(True, first, new, wall, a)
    if settle and key in L.FLOOR:
        got = slide(lay, key, way, try_at, keep)
        if got is not None:
            got.why, got.passed_over = first or u"", first is not None
            return got
    if near is not None:                        # no place without a check failing: the nearest where the fixtures pass
        return near
    if first is None and key in SERVES:
        first = u"it stays by the " + NAMES[SERVES[key]]
    return Result(False, first or u"no other place is free", wall=it.wall, along=it.along)


def nudge(lay, key, d, try_at, keep=()):
    """d inches along its wall, what it touches giving way."""
    it = lay.item(key)
    half, L_ = it.width / 2.0, L.wall_length(it.wall, lay.W, lay.D)
    a = min(max(it.along + d, half + L.CORNER_GAP), L_ - half - L.CORNER_GAP)
    if abs(a - it.along) < 0.05:
        return Result(False, u"the corner is there", wall=it.wall, along=it.along)
    near = L.home(lay, key)
    if not L.at_home(near, it.wall, a) and L.at_home(near, it.wall, it.along):
        return Result(False, u"it stays by the " + NAMES[SERVES[key]], wall=it.wall, along=it.along)
    new, free, why = _take(lay, key, it.wall, a, try_at, keep)
    return Result(why is None, why or u"", new, it.wall, a, free=free)


def to_wall(lay, key, wall, try_at, keep=()):
    """Onto `wall`, at the place nearest its middle that works."""
    it, first = lay.item(key), None
    mid = L.wall_length(wall, lay.W, lay.D) / 2.0
    for a in sorted(places(lay, key, wall), key=lambda a: abs(a - mid)):
        new, free, why = _take(lay, key, wall, a, try_at, keep)
        if why is None:
            return Result(True, u"", new, wall, a, free=free)
        first = first or why
    near = L.home(lay, key)
    if near is not None and not [1 for w, _a, _b in near if w == wall]:
        first = u"it stays by the " + NAMES[SERVES[key]]
    return Result(False, first or u"no free place there", wall=it.wall, along=it.along)


GROW = range(4, 61, 4)


def larger(lay, key, way, at_size, try_in):
    """No place in this room: the smallest larger one with a next place. at_size(W, D) -> the room as it stands, that
    size; try_in(layout) -> its try_at. Returns (the larger Layout as it stands, Result) or None."""
    best = None
    for dw, dd in ((1, 0), (0, 1)):
        for inch in GROW:
            g = at_size(lay.W + dw * inch, lay.D + dd * inch)
            if best is not None and g.area_sf >= best[0].area_sf:
                break
            if g.item(key) is None or _judge(lay, g, key) is not None:
                continue
            r = move(g, key, way, try_in(g))
            was = g.item(key)
            if r.ok and (r.wall != was.wall or abs(r.along - was.along) > was.width / 2.0):
                best = (g, r)
                break
    return best
