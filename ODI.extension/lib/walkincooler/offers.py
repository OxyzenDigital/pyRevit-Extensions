# -*- coding: utf-8 -*-
"""What makes a cooler fit a room that is too small for it (docs/LAYOUT_STANDARD.md, step 5): the least change first, each
one tried. Another place in the same walls; the wall that has to move least; the smaller clearances the code allows; fewer
doors; less depth; the largest that fits.

find()    the offers for a size (or for any cooler at all), as [Offer].
larger()  what gives a larger cooler when it fits already; more(): one more door by moving a wall.
at()      the places in the room with walls moved, drawn in the room as it stands now.

Walls are moved in whole inches, {side: inches}. Nothing is applied here: the window takes the offer the user clicks, and
Place asks before a wall moves. Pure Python (no Revit)."""

import math

from odishared import leastmoves as LM
from walkincooler import roomfit as RO
from walkincooler import rules as R
from walkincooler import standing as ST

MOVE_MAX = 48                   # inches a wall moves at most, as in Commercial Kitchen
MIN_REF = u"IBC 1018.3, IBC 1010.1.5"     # 44 in: the aisle at the glass doors, the landing at the entry door


class Offer(object):
    """One change. kind: again | walls | minimum | doors | depth | largest | out; place: the cooler it gives; walls: {side:
    inches}; minimum: with the smaller clearances; free: the size goes on following the room."""

    def __init__(self, kind, label, detail, place, walls=None, minimum=False, free=False, ref=None):
        self.kind, self.label, self.detail, self.place = kind, label, detail, place
        self.walls, self.minimum, self.free, self.ref = walls or {}, minimum, free, ref
        self.shelving = True            # False: without the back shelving

    def finding(self):
        detail = self.detail
        if self.place.bad:
            detail += u"{0}Still to settle then: {1}.".format(u" " if detail else u"", u"; ".join(self.place.bad))
        return R.Finding("opt_" + self.kind, R.INFO, self.label, detail, self.ref, (u"Use this", {"offer": self}))


class _Minimum(object):
    """The settings with the code's smaller clearances for a moment; what the user typed stays."""

    def __init__(self, s, on=True):
        self.s, self.on = s, on

    def __enter__(self):
        self.was = self.s._room_flags["UseMinimums"]
        self.s._room_flags["UseMinimums"] = self.was or self.on

    def __exit__(self, *exc):
        self.s._room_flags["UseMinimums"] = self.was
        return False


def top(space, i, stands=False):
    """(whole inches side i can go out, what sets that). stands: a placed cooler has its back there."""
    e = space.edges[i]
    if not e.solid:
        return 0, u"it is open, there is no wall"
    if e.fixed:
        return 0, e.fixed
    if stands and i == space.ref:
        return 0, u"the cooler stands against it"
    if e.limit is not None and e.limit * 12.0 < MOVE_MAX:
        return int(math.floor(e.limit * 12.0 + 1e-6)), e.limit_why
    return MOVE_MAX, u"{0}\" is the most a wall is moved".format(MOVE_MAX)


def _pairs(space, can):
    """The two walls to try together: one of each direction, those that can go farthest; then two that face each other."""
    n = len(space.pts)

    def flat(i):
        a, b = space.pts[i], space.pts[(i + 1) % n]
        return abs(b[0] - a[0]) >= abs(b[1] - a[1])
    by = sorted([i for i in can if can[i] >= LM.STEP], key=lambda i: (-can[i], i))
    a, b = [i for i in by if flat(i)], [i for i in by if not flat(i)]
    return [(x, y) for x in a[:2] for y in b[:2]] + [(g[0], g[1]) for g in (a, b) if len(g) > 1]


def least(s, space, size, wall=False, entry=False, can=None, stands=False, two=True):
    """[{side: inches}], the least first: the wall moves with which a cooler of this size stands in the room. An inch less
    fails. can: {side: inches} to keep to."""
    if can is None:
        can = dict((i, top(space, i, stands)[0]) for i in range(len(space.edges)))
    tries, keep = ST.needs(s, space, wall, entry, True), s.SelectedKeepTo.key
    last = [0]

    def ok(moves):
        sp = space.moved(dict((i, n / 12.0) for i, n in moves.items()))
        for j in range(len(tries)):                        # the one that did it last is the likeliest
            x = (last[0] + j) % len(tries)
            k, need, _p = tries[x]
            f = RO.stand(sp.view(k), need, size, keep)
            if f is not None:
                last[0] = x
                return True
        return False
    if not tries:
        return []
    return LM.find(ok, can, _pairs(space, can) if two else ())


def at(s, space, size, moves, wall=False, entry=False):
    """The standing.Place that does best with the walls moved, its fit in the room as it stands now; or None."""
    ft = dict((i, n / 12.0) for i, n in moves.items())
    sp = space.moved(ft)
    p = ST.pick(s, sp, ST.places(s, sp, size, wall, entry))
    if p is not None:
        f, old = p.fit, space.view(p.k)
        dx, dy = old._in(f.view.o)
        x0, y0, x1, y1 = f.box
        p.fit = RO.Fit(old, f.need, f.n, f.depth, (x0 + dx, y0 + dy, x1 + dx, y1 + dy), ft)
        p.fit.n2, p.fit.depth2 = f.n2, f.depth2
    return p


def walls_text(space, moves):
    """the east wall 1'-2" and the north wall 4": for the buttons and the question."""
    def low(t):
        return t[:1].lower() + t[1:]
    return u" and ".join(u"the {0} {1}".format(low(space.edges[i].label), RO.ft_in(n / 12.0)) for i, n in sorted(moves.items()))


def effects(space, moves):
    """What the move does beyond the wall: next door, structure. One line a wall, or nothing."""
    out = []
    for i in sorted(moves):
        side = space.edges[i].side
        text = side.effects() if side is not None else u""
        if text:
            out.append(u"{0}: {1}.".format(space.edges[i].label, text))
    return out


def _named(s):
    """The clearances as they are now, in words: called with the code minimum set."""
    parts = []
    if s.SelectedFrontMode.key == "aisle":
        parts.append(u"{0:.0f}\" in front of the glass doors".format(RO.clear_in(s, "front")))
    if ST.now(s, _Nowhere)[1] or (RO.SH.is_l(s) and s.SelectedEntryEnd.key != "none"):
        parts.append(u"{0:.0f}\" at the entry door".format(RO.clear_in(s, "entry")))
    return u"{0} kept clear.".format(u", ".join(parts))


class _Nowhere(object):
    ref = None


def smallest(s):
    d = ST.least_depth(s)
    return (1, d) + ((1, d) if RO.SH.is_l(s) else (None, None))


def _walls(s, space, size, held, stands, say=u""):
    out = []
    for m in least(s, space, size, held[0], held[1], stands=stands)[:2]:
        p = at(s, space, size, m, *held)
        if p is not None:
            out.append(Offer("walls", u"Move {0}".format(walls_text(space, m)), u" ".join(
                [u"Gives {0}{1}.".format(RO._size(p.fit), say)] + effects(space, m) + [u"Place asks before it moves."]), p, m))
    return out


def _first(s, space, sizes, held):
    """The first of sizes that has a place."""
    for z in sizes:
        p = ST.pick(s, space, ST.places(s, space, z, *held))
        if p is not None:
            return p
    return None


def _fewer(size):
    """The size with fewer and fewer doors, as deep."""
    n, d, n2, d2 = size
    if not n2:
        return [(i, d, None, None) for i in range(n - 1, 0, -1)]
    return [(n - i, d, n2 - (t - i), d2) for t in range(1, n + n2 - 1) for i in sorted(range(t + 1), key=lambda i: abs(2 * i - t))
            if n - i >= 1 and n2 - (t - i) >= 1]


def _shallower(size, least):
    """As many doors, less and less deep, by 3 inches and at last the least."""
    n, d, n2, d2 = size
    out, x = [], math.ceil(max(d, d2 or 0.0) * 4.0 - 1e-6) / 4.0 - 0.25
    while x > least + 1e-6:
        out.append((n, min(d, x), n2, min(d2, x) if n2 else None))
        x -= 0.25
    if least < max(d, d2 or 0.0) - 1e-6:
        out.append((n, min(d, least), n2, min(d2, least) if n2 else None))
    return out


def find(s, space, size=None, held=(False, False), stands=False):
    """[Offer], the least change first. size: standing.size_of() of what was asked for; None: no cooler fits at all.
    held: the wall, the entry door's end are set. stands: a placed cooler."""
    out, want = [], size or smallest(s)
    if held[0] or held[1]:
        p = ST.pick(s, space, ST.places(s, space, size))
        if p is not None:
            out.append(Offer("again", ST.label(space, p), u"{0}, in the same walls.".format(RO._size(p.fit)), p, free=size is None))
    out += _walls(s, space, want, held, stands)
    mins = not s.UseMinimums and (not str(s.EntryClearIn).strip() or not str(s.FrontClearIn).strip())
    if mins:
        with _Minimum(s):
            p = ST.pick(s, space, ST.places(s, space, size, *held))
            if p is not None:
                out.append(Offer("minimum", u"Code-minimum clearances: " + RO._size(p.fit), _named(s), p, minimum=True,
                                 free=size is None, ref=MIN_REF))
    if size is not None:
        p = _first(s, space, _fewer(size), held)
        if p is not None:
            out.append(Offer("doors", u"Fewer doors: " + RO._size(p.fit), u"", p))
        p = _first(s, space, _shallower(size, ST.least_depth(s)), held)
        if p is not None:
            out.append(Offer("depth", u"Less depth: " + RO._size(p.fit), u"", p))
        p = ST.pick(s, space, ST.places(s, space, None, *held))
        if p is not None and RO._size(p.fit) not in [RO._size(o.place.fit) for o in out if not o.walls and not o.minimum]:
            out.append(Offer("largest", u"The largest that fits: " + RO._size(p.fit), ST.label(space, p) + u".", p, free=True))
    if s.AddBackShelving and not out:
        out += _no_back_shelving(s, space, size, held)
    if not out and mins:                                   # one thing is not enough: a wall and the smaller clearances
        with _Minimum(s):
            for o in _walls(s, space, want, held, stands, u". " + _named(s).rstrip(u".")):
                o.minimum, o.ref = True, MIN_REF
                out.append(o)
    return out


def _no_back_shelving(s, space, size, held):
    """Leaving the back shelving out: the box can be that much less deep."""
    told, s._property_changed_handlers = s._property_changed_handlers, []
    try:
        s.AddBackShelving = False
        p = ST.pick(s, space, ST.places(s, space, size, *held))
    finally:
        s.AddBackShelving = True
        s._property_changed_handlers = told
    if p is None:
        return []
    o = Offer("out", u"Leave out the back shelving: " + RO._size(p.fit), u"", p, free=size is None)
    o.shelving = False
    return [o]


def why_no_offer(space, stands=False):
    """Why nothing makes it fit: each wall in a few words."""
    out, free = [], []
    for i, e in enumerate(space.edges):
        n, why = top(space, i, stands)
        if n == MOVE_MAX:
            free.append(e.label)
        else:
            out.append(u"{0}: {1}.".format(e.label, why or u"not enough"))
    if free:
        out.append(u"{0}: not enough even {1}\" out, the most a wall is moved.".format(
            u"Any wall" if len(free) == len(space.edges) else u", ".join(free), MOVE_MAX))
    return u"No single change makes it fit. " + u" ".join(out)


def more(s, space, fit, held=(False, False), stands=False):
    """[Offer] of one more door by moving one wall, or nothing."""
    size = (fit.n, fit.depth, fit.n2, fit.depth2)
    sizes = [(size[0] + a, size[1], size[2] + b, size[3]) for a, b in ((1, 0), (0, 1))] if fit.n2 else [(size[0] + 1,) + size[1:]]
    best = None
    for z in sizes:
        for m in least(s, space, z, held[0], held[1], stands=stands, two=False)[:1]:
            if best is None or sum(m.values()) < sum(best[1].values()):
                best = (z, m)
    if best is None:
        return []
    p = at(s, space, best[0], best[1], *held)
    if p is None:
        return []
    return [Offer("move", u"One more door, {0}: move {1}".format(RO._size(p.fit), walls_text(space, best[1])),
                  u" ".join(effects(space, best[1]) + [u"Place asks before it moves."]), p, best[1])]


def larger(s, space, fit, held=(False, False), stands=False):
    """[Offer] that give a larger cooler than the one that fits: the largest, when a size is typed; another wall, when the
    wall or the entry door's end is set; the code's smaller clearances; one more door by moving a wall."""
    out = []
    best = ST.pick(s, space, ST.places(s, space, None, *held))
    have = max(ST.aim(fit), ST.aim(best.fit) if best is not None else (0, 0.0))
    if not s.FitRoom and best is not None and ST.aim(best.fit) > ST.aim(fit):
        out.append(Offer("largest", u"The largest that fits: " + RO._size(best.fit), ST.label(space, best) + u".", best, free=True))
    if held[0] or held[1]:
        p = ST.pick(s, space, ST.places(s, space))
        if p is not None and ST.aim(p.fit) > have:
            out.append(Offer("again", u"{0}: {1}".format(ST.label(space, p), RO._size(p.fit)), u"", p, free=True))
    if not s.UseMinimums:
        with _Minimum(s):
            p = ST.pick(s, space, ST.places(s, space, None, *held))
            if p is not None and ST.aim(p.fit) > have:
                out.append(Offer("minimum", u"Code-minimum clearances: " + RO._size(p.fit), _named(s), p, minimum=True, free=True,
                                 ref=MIN_REF))
    return out + more(s, space, best.fit if best is not None else fit, held, stands)
