# -*- coding: utf-8 -*-
"""The least a room's walls have to move for a layout to pass (docs/LAYOUT_STANDARD.md, step 5).

The search only: what a room is, how it grows and when it passes is the tool's own (ok). Which walls may move in the
model, how far, and moving them: roomwalls.py. Pure Python, no Revit."""

STEP = 4            # inches: the grid two walls are first tried on


def least(sizes, passes):
    """The least of `sizes` (rising) that passes, or None: the largest first, then by halving."""
    if not sizes or not passes(sizes[-1]):
        return None
    lo, hi = -1, len(sizes) - 1
    while hi - lo > 1:
        mid = (lo + hi) // 2
        if passes(sizes[mid]):
            hi = mid
        else:
            lo = mid
    return sizes[hi]


def find(ok, tops, pairs=(), step=STEP, sizes=None, pmap=None):
    """[{side: inches}], least first: one wall, each side that does it; two only when no single one does.

    ok(moves)    True when the room passes with those walls moved out, {side: inches}
    tops         {side: whole inches it can go at most}; 0, None or missing: it does not move. Limits are the caller's
    pairs        [(side, side)] to try together; the first is stepped, so both are tried on a grid of `step`
    sizes(side)  the inches to try for a side, rising (default 1 to its top)
    pmap         a parallel map(fn, items); ok must then be safe to call from threads

    What is returned was tried and passes, and an inch less of any wall in it fails. The halving takes it that a room
    that passes still passes when it is larger. A side whose largest size fails is not offered."""
    run = pmap or (lambda fn, items: [fn(x) for x in items])
    top = dict((s, int(n)) for s, n in tops.items() if n and n >= 1)

    def tries(side):
        if side not in top:
            return []
        return [n for n in (sizes(side) if sizes else range(1, top[side] + 1)) if 0 < n <= top[side]]

    def down(moves, side):
        """As little of `side` as passes, the others held."""
        while moves[side] > 1:
            less = dict(moves)                  # (a side may be any key: not dict(moves, **{side: n}))
            less[side] -= 1
            if not ok(less):
                break
            moves = less
        return moves

    def one(side):
        n = least(tries(side), lambda i: ok({side: i}))
        return None if n is None else down({side: n}, side)

    def grid(side):
        """Every `step` inches, and the side's largest."""
        t = tries(side)
        return [n for n in t if n % step == 0 or n == t[-1]]

    def two(p):
        a, b, i = p
        j = least(grid(b), lambda n: ok({a: i, b: n}))
        return None if j is None else (i + j, abs(i - j), a, i, b, j)
    out = [m for m in run(one, sorted(top)) if m is not None]
    if not out:
        got = [x for x in run(two, [(a, b, i) for a, b in pairs if grid(b) and grid(a) and
                                    ok({a: grid(a)[-1], b: grid(b)[-1]}) for i in grid(a)]) if x is not None]
        if got:
            _n, _d, a, i, b, j = min(got)
            m, was = {a: i, b: j}, None
            while m != was:                     # less of one can leave room for less of the other
                was = m
                m = down(down(m, a), b)
            out.append(m)
    out.sort(key=lambda m: (len(m), sum(m.values()), sorted(m.items())))
    return out
