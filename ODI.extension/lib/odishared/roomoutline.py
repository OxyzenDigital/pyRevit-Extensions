# -*- coding: utf-8 -*-
"""The outline of a room with square corners, as sides that can move (feet, plan x / y). Pure Python: roomwalls.py reads
it from Revit."""

import math

TOL = 0.02              # ft: two corners nearer than this are the same


def area(pts):
    """Signed: positive counter-clockwise."""
    return 0.5 * sum(a[0] * b[1] - b[0] * a[1] for a, b in zip(pts, pts[1:] + pts[:1]))


def outline(segs, tol_deg=0.5):
    """[((x, y), id)...], each the start of a straight piece and the element it is on, in order -> (corners counter-
    clockwise, [ids of the side from corner i to the next]). None: the corners are not all square."""
    segs = [s for i, s in enumerate(segs) if math.hypot(s[0][0] - segs[(i + 1) % len(segs)][0][0],
                                                        s[0][1] - segs[(i + 1) % len(segs)][0][1]) > 1e-4]
    if len(segs) < 4:
        return None
    if area([p for p, _i in segs]) < 0:
        n = len(segs)
        segs = [(segs[(i + 1) % n][0], segs[i][1]) for i in range(n - 1, -1, -1)]
    n, at = len(segs), []
    for i in range(n):
        a, b, c = segs[i - 1][0], segs[i][0], segs[(i + 1) % n][0]
        u, v = (b[0] - a[0], b[1] - a[1]), (c[0] - b[0], c[1] - b[1])
        k = math.hypot(*u) * math.hypot(*v)
        cr, dt = (u[0] * v[1] - u[1] * v[0]) / k, (u[0] * v[0] + u[1] * v[1]) / k
        if abs(cr) < math.sin(math.radians(tol_deg)) and dt > 0:
            continue                                        # straight on: the same side
        if abs(cr) < math.cos(math.radians(tol_deg)):
            return None
        at.append(i)
    if len(at) < 4:
        return None
    ids = []
    for m, i in enumerate(at):
        row, j, end = [], i, at[(m + 1) % len(at)]
        while True:
            if segs[j][1] not in row:
                row.append(segs[j][1])
            j = (j + 1) % n
            if j == end:
                break
        ids.append(row)
    return [segs[i][0] for i in at], ids


def outward(a, b):
    """Unit vector out of a counter-clockwise outline, square to its side a-b."""
    ln = math.hypot(b[0] - a[0], b[1] - a[1])
    return (b[1] - a[1]) / ln, -(b[0] - a[0]) / ln


def moved(pts, by):
    """The corners with side i moved out by by[i] feet; its neighbours follow."""
    n, out = len(pts), [list(p) for p in pts]
    for i, d in by.items():
        o = outward(pts[i], pts[(i + 1) % n])
        for j in (i, (i + 1) % n):
            out[j][0] += o[0] * d
            out[j][1] += o[1] * d
    return [tuple(p) for p in out]


def same(a, b, tol=TOL):
    """Are these the same corners?"""
    return len(a) == len(b) and all(min(math.hypot(p[0] - q[0], p[1] - q[1]) for q in b) <= tol for p in a)


def ray(pts, x, y, dx, dy):
    """Distance from (x, y) along (dx, dy) to the nearest side of the closed outline, or None."""
    best = None
    for a, b in zip(pts, pts[1:] + pts[:1]):
        ex, ey = b[0] - a[0], b[1] - a[1]
        det = ex * dy - ey * dx
        if abs(det) < 1e-9:
            continue
        ax, ay = a[0] - x, a[1] - y
        t, s = (ex * ay - ey * ax) / det, (dx * ay - dy * ax) / det
        if t > 0 and -1e-6 <= s <= 1 + 1e-6 and (best is None or t < best):
            best = t
    return best


def span(pts, a, o):
    """(from, to) out from point a along o, (from, to) across it, of some points."""
    f = [(p[0] - a[0]) * o[0] + (p[1] - a[1]) * o[1] for p in pts]
    s = [(p[0] - a[0]) * -o[1] + (p[1] - a[1]) * o[0] for p in pts]
    return (min(f), max(f)), (min(s), max(s))


def facing(sides, dx, dy):
    """The sides (with .out) that face (dx, dy), in the model."""
    return [s for s in sides if s.out[0] * dx + s.out[1] * dy > 0.99]
