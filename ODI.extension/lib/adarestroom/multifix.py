# -*- coding: utf-8 -*-
"""Stalls in a room that is there and too small: what makes them fit, the least change first, each tried.

  1. another arrangement within its walls (when yours was moved by hand);
  2. the wall that moves least, two when no single one does it (odishared.leastmoves, as for a single-user room);
  3. a fixture less, two when one is not enough.

A space is roomscene.read_space's: along, deep, door, obstacles, seen from the corridor with y from the corridor wall. The
stalls' frame has v from the back wall. Pure Python (CPython-testable). Inches."""

from adarestroom import layout as L
from adarestroom import multistall as M
from odishared import leastmoves as LM

KINDS = ("urinals", "lav", "wc")                # what is left out first
NAMES = {"urinals": u"urinal", "lav": u"lavatory", "wc": u"stall"}
LEAST = {"urinals": 0, "lav": 1, "wc": 1}


def standing(sp):
    """(entry door, obstacles) of the room that is there, in the stalls' frame (v from the back wall)."""
    if sp is None:
        return None, ()
    d, deep, door = sp["door"], float(sp["deep"]), None
    if d is not None:
        door = {"wall": "front", "along": d["hinge"] + d["leaf"] / 2.0 * (1.0 if d["left"] else -1.0),
                "swing": d["swing"], "hinge": "lo" if d["left"] else "hi", "leaf": d["leaf"]}
    obs = list(sp["obstacles"]) + ([sp["wc"]] if sp.get("wc") else [])
    return door, [(o[0], [o[1][0], deep - o[1][3], o[1][2], deep - o[1][1], o[1][4], o[1][5]]) for o in obs]


def passes(counts, sp, specs, sex):
    """Whether these Counts have an arrangement in the space that passes every check. specs: (WC, lavatory, urinal)."""
    door, obs = standing(sp)
    return not M.realize(M.arrange(counts, sp["along"], sp["deep"], specs[0], specs[1], specs[2], sex, door, obs)).failures


def least_moves(counts, sp, specs, sex, limits=None):
    """[{side: inches}], least first. limits: {side: inches it can go}, None: not known; the corridor wall moves only when
    its limit is given."""
    limits = limits or {}

    def top(side):
        x = limits.get(side, 0 if side == "front" else None)
        return L.MOVE_MAX if x is None else int(min(L.MOVE_MAX, x + 1e-6))
    out = LM.find(lambda m: passes(counts, L.moved_space(sp, m), specs, sex), dict((s, top(s)) for s in L.MOVE_SIDES),
                  L.MOVE_PAIRS, pmap=L.pmap)
    return sorted(out, key=lambda m: (len(m), sum(m.values()), min(L.MOVE_SIDES.index(s) for s in m)))


def fewer(counts, sp, specs, sex):
    """[{kind: how many are left}] that fit within the walls: one fixture less, else two."""
    def less(kinds):
        n = dict((k, getattr(counts, k)) for k in KINDS)
        for k in kinds:
            n[k] -= 1
        if any(n[k] < LEAST[k] for k in kinds):
            return None
        c = M.Counts(n["wc"], n["urinals"], n["lav"], counts.ambulatory, counts.std_w, counts.depth)
        return dict((k, n[k]) for k in kinds) if passes(c, sp, specs, sex) else None
    for tries in ([(k,) for k in KINDS], [(a, b) for i, a in enumerate(KINDS) for b in KINDS[i:]]):
        got = [x for x in L.pmap(less, tries) if x]
        if got:
            return got
    return []


def left_out(counts, left):
    """"1 urinal, 2 stalls": what a fewer() offer takes out."""
    out = []
    for k in KINDS:
        if k in left:
            n = getattr(counts, k) - left[k]
            name = NAMES[k] if n == 1 else (u"lavatories" if k == "lav" else NAMES[k] + u"s")
            out.append(u"{0} {1}".format(n, name))
    return u", ".join(out)


def room_fixes(counts, sp, specs, sex, limits=None, by_hand=False, asked=None):
    """The offers, as createtab.room_fixes: [{action, payload, label, detail, left}]. asked: the Counts the occupant load asks
    for, None when none is typed. The walls' label is the window's: it has their names."""
    ok = u"passes every check"
    if by_hand and passes(counts, sp, specs, sex):
        return [dict(action="m_again", payload=None, label=u"Arrange it again", left=0,
                     detail=u"within these walls, what you moved let go  ·  " + ok)]
    out = []
    walls = least_moves(counts, sp, specs, sex, limits)
    for m in walls[:2 if walls and len(walls[0]) == 1 else 1]:
        out.append(dict(action="walls", payload=(m, False), label=u"Move walls", left=0,
                        detail=(u"one wall, as little as it takes" if len(m) == 1 else u"no single wall does it") + u"  ·  " + ok))
    for left in fewer(counts, sp, specs, sex):
        short = asked is not None and any(left[k] < getattr(asked, k) for k in left)
        out.append(dict(action="m_less", payload=left, left=1 if short else 0,
                        label=u"Leave out " + left_out(counts, left),
                        detail=u"within these walls  ·  " + (u"then only the fixture count fails ({0})".format(M.COUNT_REF) if short
                                                            else ok)))
    return out
