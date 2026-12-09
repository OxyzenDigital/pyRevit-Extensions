# -*- coding: utf-8 -*-
"""Panel take-off of a walk-in cooler: how many standard insulated panels to order and which pieces are cut to size.

Walls   every side of the box's outline is a run between two corner panels (12" x 12" legs). A run takes as many 46"
        panels as fit, then a 23" or 11 1/2" filler when the rest is exactly that, else one piece cut to width (a
        rest under 6" is shared with the last panel as two equal cut pieces). The
        display doors take their own width out of a run; above them is a header piece. An entry door sits in a 46"
        door section.
Ceiling 46" panels across each wing, as long as the wing is deep, and one piece cut to width.
Floor   as the ceiling, when the floor is insulated.

Pure Python (IronPython 2.7 / CPython 3). Lengths in feet in, inches in the result."""

from walkincooler import shape as SH

STD_IN = 46.0
FILLERS_IN = (23.0, 11.5)
CORNER_IN = 12.0
TOL_IN = 0.13
SLIVER_IN = 6.0             # a cut piece narrower than this is not made


class Piece(object):
    """kind, width x length in inches, quantity, standard (a catalog size) or cut to size."""

    def __init__(self, kind, width_in, length_in, standard):
        self.kind, self.width_in, self.length_in, self.standard, self.qty = kind, width_in, length_in, standard, 1

    @property
    def key(self):
        return (self.kind, round(self.width_in, 1), round(self.length_in, 1), self.standard)


def _run(kind, run_in, length_in, out):
    """Panels of a run `run_in` wide."""
    if run_in < TOL_IN:
        return
    n = int((run_in + TOL_IN) // STD_IN)
    for _i in range(n):
        out.append(Piece(kind, STD_IN, length_in, True))
    rest = run_in - n * STD_IN
    if TOL_IN < rest < SLIVER_IN and n:                 # no sliver: the last panel and the rest make two equal pieces
        out.pop()
        out.extend(Piece(kind, 0.5 * (STD_IN + rest), length_in, False) for _i in range(2))
    elif rest > TOL_IN:
        std = any(abs(rest - f) <= TOL_IN for f in FILLERS_IN)
        out.append(Piece(kind, rest, length_in, std))


def _on(p, a, b):
    """Distance of p from a along a-b when p is on that side, else None."""
    dx, dy = b[0] - a[0], b[1] - a[1]
    ln = (dx * dx + dy * dy) ** 0.5
    rx, ry = p[0] - a[0], p[1] - a[1]
    if abs(rx * dy - ry * dx) / ln > 0.01:
        return None
    s = (rx * dx + ry * dy) / ln
    return s if -0.01 <= s <= ln + 0.01 else None


def takeoff(ws, height_ft, door_h_ft, floor_insulated=False):
    """[Piece] for the wings ws (shape.wings), merged by size, standard pieces first."""
    out, pts, h_in = [], SH.outline(ws), height_ft * 12.0
    cuts = []                                           # (a, b) of every door bank, (p, None) of every walk-in door
    for w in ws:
        cuts.append((w.to_uv(w.bank0, 0.0), w.to_uv(w.bank1, 0.0)))
        if w.entry:
            cuts.append((w.to_uv(0.0 if w.entry == "Left" else w.length, w.entry_b), None))
        if getattr(w, "cave", None):
            _run(u"Beer cave partition panel", (w.depth - 2.0 * w.t) * 12.0, h_in, out)
            if w.cave[1] is not None:
                cuts.append((w.to_uv(w.cave[1], 0.0), None))
        if height_ft - door_h_ft > 0.05:
            out.append(Piece(u"Header above the display doors", w.bank_w * 12.0, (height_ft - door_h_ft) * 12.0, False))
    n = len(pts)
    short = [False] * n                                 # corner i: a leg shorter than a corner panel
    for i in range(n):
        a, b = pts[i], pts[(i + 1) % n]
        ln = ((b[0] - a[0]) ** 2 + (b[1] - a[1]) ** 2) ** 0.5 * 12.0
        segs, doors = [[0.0, ln]], []
        for p, q in cuts:
            s0 = _on(p, a, b)
            if q is None:
                if s0 is not None and 0.5 < s0 * 12.0 < ln - 0.5:
                    doors.append(s0 * 12.0)
                continue
            s1 = _on(q, a, b)
            if s0 is None or s1 is None:
                continue
            lo, hi = min(s0, s1) * 12.0, max(s0, s1) * 12.0
            segs = [[0.0, lo], [hi, ln]]
        for k, (x0, x1) in enumerate(segs):
            run = x1 - x0
            at_start, at_end = k == 0, k == len(segs) - 1
            for flag, j in ((at_start, i), (at_end, (i + 1) % n)):
                if not flag:
                    continue
                if run >= CORNER_IN - TOL_IN:
                    run -= CORNER_IN
                else:
                    short[j] = True
            entry = len([s for s in doors if x0 < s < x1])
            if entry and run >= STD_IN * entry:
                run -= STD_IN * entry
                for _e in range(entry):
                    out.append(Piece(u"Entry door section", STD_IN, h_in, True))
            if run > TOL_IN and (x1 - x0) >= CORNER_IN - TOL_IN:
                _run(u"Wall panel", run, h_in, out)
            elif (x1 - x0) > TOL_IN and (x1 - x0) < CORNER_IN - TOL_IN:
                out.append(Piece(u"Corner piece beside the doors", x1 - x0, h_in, False))
    for i in range(n):
        if not short[i]:
            out.append(Piece(u"Corner panel", CORNER_IN, h_in, True))
    for kind in [u"Ceiling panel"] + ([u"Floor panel"] if floor_insulated else []):
        for w in ws:
            along = w.length - (w.other_d if w.corner and w.i else 0.0)
            _run(kind, along * 12.0, w.depth * 12.0, out)
    merged, order = {}, []
    for p in out:
        if p.key in merged:
            merged[p.key].qty += 1
        else:
            merged[p.key] = p
            order.append(p)
    return sorted(order, key=lambda p: (not p.standard,))


def size_text(p):
    def inch(x):
        whole = int(x + 1e-6)
        frac = int(round((x - whole) * 16.0))
        if frac == 16:
            whole, frac = whole + 1, 0
        if not frac:
            return u"{0}\"".format(whole)
        d = 16
        while frac % 2 == 0:
            frac, d = frac // 2, d // 2
        return u"{0} {1}/{2}\"".format(whole, frac, d)
    ft, rest = divmod(p.length_in + 1e-6, 12.0)
    return u"{0} x {1}'-{2}".format(inch(p.width_in), int(ft), inch(max(rest, 0.0)))


def totals(pieces):
    """(standard pieces, pieces cut to size)."""
    return sum(p.qty for p in pieces if p.standard), sum(p.qty for p in pieces if not p.standard)
