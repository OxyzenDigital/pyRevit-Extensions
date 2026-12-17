# -*- coding: utf-8 -*-
"""Where a cooler stands in a room (docs/LAYOUT_STANDARD.md, steps 1, 3 and 4): the box is the lead item, and every wall of the
room, and both ends for its entry door, are tried unless the user fixed them. An L goes in every corner.

places()  every place that has room, the best first; aim() is what "best" means, in one place.
pick()    the first of them that also passes the cooler's own checks (unit coolers, shelving, lights, aisle).
put()     makes a place the window's settings.

Pure Python (no Revit)."""

import math

from walkincooler import catalog as C
from walkincooler import electrical as E
from walkincooler import layout as LY
from walkincooler import loadcalc as LC
from walkincooler import roomfit as RO
from walkincooler import rules as R

OTHER = {"Left": "Right", "Right": "Left"}
COUNTS = ("front_wall",)        # a warning that rules a place out as a failure does: doors that face a wall at once


def aim(fit):
    """What makes one cooler in a room better than another: the most glass doors, then the deepest (an L: the largest
    floor). The user's: the largest that fits, until a size is typed."""
    return RO._worth(fit)


class Place(object):
    """A fit with back wall k. entry: "Left" / "Right" / None, the side of the entry door; an L: turn, face and the wing the
    entry door is at the end of ("1", "2" or "none")."""

    def __init__(self, k, fit, entry=None, turn=None, face=None, end=None):
        self.k, self.fit, self.entry, self.turn, self.face, self.end = k, fit, entry, turn, face, end
        self.bad = None                 # titles of the checks that rule it out, once looked at

    @property
    def key(self):
        return self.k, self.entry, self.turn, self.end


def now(s, space):
    """The key of the place the settings say."""
    if RO.SH.is_l(s):
        return space.ref, None, s.SelectedTurn.key, s.SelectedEntryEnd.key
    return space.ref, s.SelectedSideDoor.wall if s.SelectedSideDoor is not None else None, None, None


def size_of(s):
    """(doors, depth, wing 2 doors, its depth) typed in the window, or None when it is not complete."""
    n, d = s.get_parsed_door_count(), s.get_parsed_clear_depth_ft()
    if not n or not d:
        return None
    if not RO.SH.is_l(s):
        return n, d, None, None
    n2 = s.get_parsed_door_count_2()
    return (n, d, n2, s.get_parsed_clear_depth_2_ft() or d) if n2 else None


def least_depth(s):
    """The least clear depth, ft in whole inches, that leaves the aisle between the shelving its width."""
    with Quiet(s, None):
        n = int(round(RO.MIN_DEPTH_FT * 12.0))
        for i in range(n, n + 61):
            s.DoorCount = s.DoorCount2 = "4"
            s.ClearDepthFt, s.ClearDepth2Ft = feet(i / 12.0), ""
            plan = LY.plan_from(s)
            if not plan.ok or plan.aisle_in is None or plan.aisle_in >= C.MIN_AISLE_IN - 0.01:
                return i / 12.0
    return RO.MIN_DEPTH_FT


def needs(s, space, wall=False, entry=False, both=False):
    """[(k, Need, Place without a fit)] of every wall (or corner) and entry door end to try. wall, entry: held as set.
    both: an L's two wings are of a set size, so each corner is tried with either wing along either wall."""
    here, out, least = now(s, space), [], least_depth(s)
    walls = [space.ref] if wall else [k for k, e in enumerate(space.edges) if e.solid]
    if RO.SH.is_l(s):
        ends = [here[3]] if entry or here[3] == "none" else ["1", "2"]
        turns = ("left", "right") if both and not wall else (here[2],)
        base = RO.need_for(s)
        for k in walls:
            for turn in turns:
                face = RO.corner_kind(space.view(k), turn) if not wall else s.SelectedDoorsFace.key
                for end in ends:
                    need = base.like()
                    need.least = least
                    need.turn, need.inside = turn, face == "inside"
                    if end != "none":
                        need.entry_end = int(end) - 1
                    out.append((k, need, Place(k, None, None, turn, face, end)))
        return out
    sides = [here[1]] if entry or here[1] is None else [here[1], OTHER[here[1]]]
    by = dict((x, RO.need_for(s, None, x)) for x in sides)
    for need in by.values():
        need.least = least
    return [(k, by[x], Place(k, None, x)) for k in walls for x in sides]


def places(s, space, size=None, wall=False, entry=False):
    """[Place] that fit in the room as it stands, the best first. size: size_of() of a typed size, then that one only, and
    the place the cooler has now first."""
    out, keep, here = [], s.SelectedKeepTo.key, now(s, space)
    for k, need, p in needs(s, space, wall, entry, size is not None):
        v = space.view(k)
        if size is None:
            p.fit = RO.best(v, need, keep)
        else:
            p.fit = RO.stand(v, need, size, keep)
        if p.fit is not None:
            out.append(p)

    def order(p):
        return (size is not None and p.key != here, tuple(-x for x in aim(p.fit)), -round(space.view(p.k).length, 2),
                p.entry != here[1], p.end != here[3], p.k, p.turn != here[2])
    return sorted(out, key=order)


class Quiet(object):
    """The view model without its window for a moment; what put() changes is put back."""

    def __init__(self, s, space):
        self.s, self.space = s, space

    def __enter__(self):
        s = self.s
        self.told = getattr(s, "_property_changed_handlers", None)
        if self.told is not None:
            s._property_changed_handlers = []
        self.was = (self.space.ref if self.space is not None else None, s.SelectedSideDoor, s.DoorCount, s.ClearDepthFt, s.DoorCount2, s.ClearDepth2Ft,
                    [(n, s._sel[n].key) for n in ("Turn", "DoorsFace", "EntryEnd")])
        return self

    def __exit__(self, *exc):
        s = self.s
        ref, s.SelectedSideDoor, s.DoorCount, s.ClearDepthFt, s.DoorCount2, s.ClearDepth2Ft, sel = self.was
        if self.space is not None:
            self.space.ref = ref
        for n, key in sel:
            s.select_key(n, key)
        if self.told is not None:
            s._property_changed_handlers = self.told
        return False


def feet(x):
    return "{0:.3f}".format(x).rstrip("0").rstrip(".")


def put(s, space, p, size=True):
    """Make p the settings: its wall, entry door end and (size) its doors and depth."""
    space.ref = p.k
    if p.turn is not None:
        s.select_key("Turn", p.turn)
        s.select_key("DoorsFace", p.face)
        s.select_key("EntryEnd", p.end)
    elif p.entry is not None:
        for o in s.SideDoorOptions:
            if o.wall == p.entry:
                s.SelectedSideDoor = o
    if not size:
        return
    f = p.fit
    s.DoorCount, s.ClearDepthFt = str(f.n), feet(f.depth)
    if f.n2:
        s.DoorCount2 = str(f.n2)
        s.ClearDepth2Ft = "" if abs(f.depth - f.depth2) < 1e-6 else feet(f.depth2)


def _titles(fs):
    """Titles of the findings that no button of theirs puts right."""
    return [f.title for f in fs if (f.status == R.FAIL and f.fix is None) or f.key in COUNTS]


def _own(s):
    """The checks of the cooler as s has it: unit coolers, shelving, lights and aisle. Nothing of the room."""
    plan = LY.plan_from(s)
    if not plan.ok:
        return [R.Finding("shape", R.FAIL, plan.message)]
    d = LY.box_design(s, plan)
    sel = LC.design(d)
    plan = LY.plan_from(s, sel)
    el = E.electrical(sel, d, s.SelectedVoltage.key, **LY.counts(s, plan))
    return R.check(d, sel, el, LY.facts(s, plan))


def rules_out(s, space, p):
    """Titles of the checks that fail with the cooler at p and that no button of theirs puts right: its own and the
    room's."""
    with Quiet(s, space):
        put(s, space, p)
        return _titles(_own(s) + RO.findings(s, p.fit))


def own_breaks(s, size, end=None):
    """The same for a size without a room. end: the wing with the entry door."""
    with Quiet(s, None):
        n, d, n2, d2 = size
        s.DoorCount, s.ClearDepthFt = str(n), feet(d)
        if n2:
            s.DoorCount2, s.ClearDepth2Ft = str(n2), feet(d2)
            s.select_key("EntryEnd", end)
        return _titles(_own(s))


def pick(s, space, ps):
    """The first place of ps that nothing rules out; when every one has something, the one with the least. None: no place."""
    best = None
    for p in ps:
        if p.bad is None:
            p.bad = rules_out(s, space, p)
        if not p.bad:
            return p
        if best is None or len(p.bad) < len(best.bad):
            best = p
    return best


def why_none(s, space, wall=False):
    """Why not even the smallest cooler stands in the room: a sentence for the user."""
    v = space.view()
    xs, ys = [p[0] for p in v.pts], [p[1] for p in v.pts]
    room = u"{0} is {1} × {2}".format(space.name, RO.ft_in(max(xs) - min(xs)), RO.ft_in(max(ys) - min(ys)))
    on = u"against the {0}".format(space.edges[space.ref].label) if wall else u"on any of its walls"
    need = RO.need_for(s)
    if isinstance(need, RO.LNeed):
        return u"No L-shaped cooler fits: {0}, and one door in each wing with the space people need has no room {1}.".format(
            room, on if wall else u"in any of its corners")
    along = need.width(1) + need.gap + (max(need.gap, need.entry) if need.entry_side else need.gap)
    least = least_depth(s)
    out = need.back_gap + least + 2.0 * need.t + (need.front or 0.0)
    return u"No cooler fits {0}: {1}. The smallest, 1 door and {2} deep, takes {3} along its wall and {4} out from it, with " \
           u"the space people need{5}.".format(
               on, room, RO.ft_in(least), RO.ft_in(math.ceil(along * 12.0 - 1e-3) / 12.0),
               RO.ft_in(math.ceil(out * 12.0 - 1e-3) / 12.0),
               u", clear of the room's doors and what stands there" if space.blocks else u"")


def label(space, p):
    """The place in words."""
    if p.turn is not None:
        return u"Corner of the {0} and the {1}{2}".format(
            space.edges[p.k].label, space.edges[RO.corner_side(space.view(p.k), p.turn)].label,
            u"" if p.end == "none" else u", entry door on wing {0}".format(p.end))
    return u"{0}{1}".format(space.edges[p.k].label, u", entry door on the {0}".format(p.entry.lower()) if p.entry else u"")
