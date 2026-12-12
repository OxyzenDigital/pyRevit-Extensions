# -*- coding: utf-8 -*-
"""Auto Dimension planner: turns grids and elements (plain numbers) into dimension strings to place.

No Revit imports. revit_io reads the view into GridLine / Item objects, the planner returns Dim
objects (which references, in what order, and the dimension line as two plan points), and revit_io
creates them. Plan coordinates are feet, (x, y).
"""

import math
import re

ANGLE_TOL = 1e-4


# ---------------------------------------------------------------------------
# 2D helpers
# ---------------------------------------------------------------------------
def dot(a, b):
    return a[0] * b[0] + a[1] * b[1]


def unit(v):
    m = math.hypot(v[0], v[1])
    return (v[0] / m, v[1] / m) if m > 1e-12 else (0.0, 0.0)


def canon(d):
    """Same direction for both senses of a line: x > 0, or straight up."""
    d = unit(d)
    if d[0] < -ANGLE_TOL or (abs(d[0]) <= ANGLE_TOL and d[1] < 0):
        d = (-d[0], -d[1])
    return d


def parallel(a, b, tol=ANGLE_TOL):
    return abs(a[0] * b[1] - a[1] * b[0]) <= tol


def normal(d):
    return (-d[1], d[0])


def at(n_pos, n, t, d):
    return (n_pos * n[0] + t * d[0], n_pos * n[1] + t * d[1])


# ---------------------------------------------------------------------------
# Inputs / outputs
# ---------------------------------------------------------------------------
class GridLine(object):
    """A straight grid as shown in the view. bubble0 / bubble1: bubble visible at p0 / p1."""

    def __init__(self, gid, p0, p1, bubble0=True, bubble1=True, name=u""):
        self.id = gid
        self.p0 = p0
        self.p1 = p1
        self.bubble0 = bubble0
        self.bubble1 = bubble1
        self.name = name
        self.dir = canon((p1[0] - p0[0], p1[1] - p0[1]))


class Item(object):
    """An element dimensioned to a grid: center point and its two plan axes (family X and Y)."""

    def __init__(self, eid, pt, bx=(1.0, 0.0), by=(0.0, 1.0), category=u""):
        self.id = eid
        self.pt = pt
        self.bx = unit(bx)
        self.by = unit(by)
        self.category = category


class Dim(object):
    """One dimension to create. refs: ordered list of ("grid", id) or ("item", id, "LR" | "FB")."""

    def __init__(self, rule_key, refs, a, b, side=None, fam=None, note=u""):
        self.rule_key = rule_key
        self.refs = refs
        self.a = a
        self.b = b
        self.side = side    # grid strings: which end of the grids ("min" / "max")
        self.fam = fam      # grid strings: the GridFamily
        self.note = note    # text below the first segment (e.g. CLEAR)
        self.out = None     # away from the building (exterior and grid strings): tags prefer to move this way

    def key(self):
        return frozenset(r[1] for r in self.refs)

    def __repr__(self):
        return "<Dim {0} {1}>".format(self.rule_key, self.refs)


def value_errors(at_u, values, tol=1.0 / 32):
    """A placed string's values against the plan (03_Engine.md section 10, lesson 9). at_u: each reference's
    planned position along the string's direction; values: the lengths Revit reads, in order along the line.
    Returns [(segment index, planned, read)] for every segment off by more than tol (feet); a different number of
    segments is [(-1, planned count, read count)]. A reference that lands on the wrong plane of a family (a nested
    array member, a symbol-space face) makes a string that looks right and reads wrong: this is how it is caught."""
    if not at_u or values is None:
        return []
    want = [abs(b - a) for a, b in zip(at_u, at_u[1:])]
    if len(want) != len(values):
        return [(-1, len(want), len(values))]
    best = None
    for exp in (want, want[::-1]):          # the line may run against the planned order
        errs = [(i, e, v) for i, (e, v) in enumerate(zip(exp, values)) if abs(e - v) > tol]
        if best is None or len(errs) < len(best):
            best = errs
    return best


class AisleBox(object):
    """An element's outline in plan for aisle_dims: its id, the room it stands in, its extent (x0, y0, x1, y1)
    and what it is. For seating the outline runs to the chair backs as modelled (pushed in)."""

    def __init__(self, eid, room, ext, label=u""):
        self.id = eid
        self.room = room
        self.lo = (ext[0], ext[1])
        self.hi = (ext[2], ext[3])
        self.label = label


def aisle_dims(boxes, rule_key, min_ft=1.5, max_ft=25.0, lap_ft=1.0, tol=1.0 / 96, near_ft=6.0, note=u"CLEAR"):
    """Clear aisle widths on furniture and equipment plans (decided 2026-12-11): the clear distance between two
    things that face each other across a walkway, face to face - chair back to chair back between rows of
    seating, equipment face to equipment face in a kitchen or a storage room.

    Two outlines in one room make an aisle along an axis when the gap between them is min_ft..max_ft wide, they
    overlap by at least lap_ft across it, and nothing stands in that strip. Pairs across the same walkway (their
    gaps overlap along the axis and their strips lie within near_ft of each other) are one aisle: its narrowest
    pair is dimensioned, since that is the clear width. Aisles of equal width between the same kinds of thing
    are dimensioned once, with TYP. Returns Dims: refs ("face", id, +1 / -1, position, axis), note CLEAR, exact
    (the writer takes only a face at that position, never one near it: a clear width must not be overstated)."""
    dims = []
    rooms = {}
    for bx in boxes:
        if bx.room is not None:
            rooms.setdefault(bx.room, []).append(bx)
    for room in sorted(rooms, key=lambda r: str(r)):
        bs = rooms[room]
        for ax in (0, 1):
            o = 1 - ax
            u = (1.0, 0.0) if ax == 0 else (0.0, 1.0)
            pairs = []
            for A in bs:
                for B in bs:
                    if A is B:
                        continue
                    g = B.lo[ax] - A.hi[ax]
                    if g < min_ft - tol or g > max_ft + tol:
                        continue
                    lo, hi = max(A.lo[o], B.lo[o]), min(A.hi[o], B.hi[o])
                    if hi - lo < lap_ft - tol:
                        continue
                    if any(C is not A and C is not B and C.lo[ax] < B.lo[ax] - tol and C.hi[ax] > A.hi[ax] + tol
                           and min(C.hi[o], hi) - max(C.lo[o], lo) > tol for C in bs):
                        continue            # something stands in the strip between them
                    pairs.append((g, A.hi[ax], B.lo[ax], lo, hi, A, B))
            pairs.sort(key=lambda p: (round(p[0] / tol), p[1], p[3], str(p[5].id), str(p[6].id)))
            group = list(range(len(pairs)))     # pairs along one walkway, chained: one dimension, the narrowest

            def root(i):
                while group[i] != i:
                    i = group[i]
                return i
            for i, p in enumerate(pairs):
                for j in range(i):
                    k = pairs[j]
                    along = min(p[2], k[2]) - max(p[1], k[1])
                    apart = max(p[3], k[3]) - min(p[4], k[4])
                    if along > 0.5 * min(p[0], k[0]) and apart < near_ft and root(i) != root(j):
                        group[max(root(i), root(j))] = min(root(i), root(j))
            kept = [p for i, p in enumerate(pairs) if root(i) == i]     # sorted narrowest first
            typical = {}
            for g, a_hi, b_lo, lo, hi, A, B in sorted(kept, key=lambda p: (p[1], p[3])):
                kind = (round(g * 96.0), tuple(sorted((A.label, B.label))))
                if kind in typical:         # the same width between the same kinds of thing: once, TYP.
                    first = typical[kind]
                    first.note = note + u" TYP."
                    first.counted += [A.id, B.id]
                    continue
                t = (lo + hi) / 2.0
                a = (a_hi, t) if ax == 0 else (t, a_hi)
                b = (b_lo, t) if ax == 0 else (t, b_lo)
                d = Dim(rule_key, [("face", A.id, 1, a_hi, u), ("face", B.id, -1, b_lo, u)], a, b, note=note)
                d.u, d.at_u, d.exact, d.counted, d.local = u, [a_hi, b_lo], True, [], True
                typical[kind] = d
                dims.append(d)
    return dims


class GridFamily(object):
    """Parallel grids: direction d, normal n, grids sorted by position along n (duplicates dropped)."""

    def __init__(self, d, grids, tol):
        self.d = d
        self.n = canon(normal(d))   # so grids sort left to right / bottom to top
        rows = sorted(((dot(g.p0, self.n), g) for g in grids), key=lambda r: r[0])
        self.rows = []
        for pos, g in rows:
            if self.rows and abs(pos - self.rows[-1][0]) <= tol:
                continue
            self.rows.append((pos, g))

    def ends(self, g):
        t0, t1 = dot(g.p0, self.d), dot(g.p1, self.d)
        return (t0, g.bubble0, t1, g.bubble1) if t0 <= t1 else (t1, g.bubble1, t0, g.bubble0)

    def sides(self, mode):
        """Which ends get grid dimensions: "min" / "max" along d."""
        if mode == "both":
            return ["min", "max"]
        out = []
        if any(self.ends(g)[1] for _, g in self.rows):
            out.append("min")
        if any(self.ends(g)[3] for _, g in self.rows):
            out.append("max")
        return out or ["max"]

    def line_t(self, side, inset):
        """Position along d for a dimension line `inset` feet inside the grid ends on that side
        (inside every grid of the family, so the string never runs past a short grid)."""
        if side == "max":
            return min(self.ends(g)[2] for _, g in self.rows) - inset
        return max(self.ends(g)[0] for _, g in self.rows) + inset

    def nearest(self, pos):
        best = None
        for gpos, g in self.rows:
            if best is None or abs(gpos - pos) < abs(best[0] - pos):
                best = (gpos, g)
        return best


def families(grids, tol):
    groups = []
    for g in grids:
        for grp in groups:
            if parallel(grp[0], g.dir):
                grp[1].append(g)
                break
        else:
            groups.append((g.dir, [g]))
    return [GridFamily(d, gs, tol) for d, gs in groups]


# ---------------------------------------------------------------------------
# Rules
# ---------------------------------------------------------------------------
def okey(o):
    """Dictionary key for an outward direction."""
    return (round(o[0], 3), round(o[1], 3))


def stack_pos(base, rank, first_ft, gap_ft):
    """Position (along the outward direction) of the string of this rank: 1 innermost."""
    return base + first_ft + (rank - 1) * gap_ft


def _grid_t(f, side, rule, scale, p2m, outline, first_ft, gap_ft):
    """Where a grid string sits along the grids. With a building outline on that side (exterior strings),
    outside the overall string by rank; without one, inset from the grid ends."""
    o = f.d if side == "max" else (-f.d[0], -f.d[1])
    base = outline.get(okey(o)) if outline else None
    if base is not None and rule.rank:
        pos = stack_pos(base, rule.rank, first_ft, gap_ft)
        return pos if side == "max" else -pos
    return f.line_t(side, p2m(rule.paper_offset_in, scale))


def grid_chain(fams, rule, scale, paper_to_model, outline=None, first_ft=0.0, gap_ft=0.0):
    out = []
    for f in fams:
        if len(f.rows) < 2:
            continue
        for side in f.sides(rule.sides):
            t = _grid_t(f, side, rule, scale, paper_to_model, outline, first_ft, gap_ft)
            dm = Dim(rule.key, [("grid", g.id) for _, g in f.rows],
                     at(f.rows[0][0], f.n, t, f.d), at(f.rows[-1][0], f.n, t, f.d), side=side, fam=f)
            dm.out = f.d if side == "max" else (-f.d[0], -f.d[1])
            out.append(dm)
    return out


def grid_overall(fams, rule, scale, paper_to_model, outline=None, first_ft=0.0, gap_ft=0.0):
    out = []
    for f in fams:
        if len(f.rows) < 3:   # with two grids the chain already is the overall
            continue
        first, last = f.rows[0], f.rows[-1]
        for side in f.sides(rule.sides):
            t = _grid_t(f, side, rule, scale, paper_to_model, outline, first_ft, gap_ft)
            dm = Dim(rule.key, [("grid", first[1].id), ("grid", last[1].id)],
                     at(first[0], f.n, t, f.d), at(last[0], f.n, t, f.d), side=side, fam=f)
            dm.out = f.d if side == "max" else (-f.d[0], -f.d[1])
            out.append(dm)
    return out


def grid_room(dims, clear_ft):
    """Grids make room for the dimension strings: for each grid string, every grid it crosses must reach
    clear_ft past it. Returns {grid id: (side, t)}, the new end along the family direction."""
    need = {}
    for d in dims:
        f = getattr(d, "fam", None)
        if f is None:
            continue
        t = dot(d.a, f.d)
        for _, g in f.rows:
            t0, _, t1, _ = f.ends(g)
            if d.side == "max" and t1 < t + clear_ft:
                cur = need.get(g.id)
                if cur is None or cur[1] < t + clear_ft:
                    need[g.id] = ("max", t + clear_ft)
            elif d.side == "min" and t0 > t - clear_ft:
                cur = need.get(g.id)
                if cur is None or cur[1] > t - clear_ft:
                    need[g.id] = ("min", t - clear_ft)
    return need


def to_grid(fams, items, rule, scale, paper_to_model, min_gap_in):
    """Each item to its nearest parallel grid in each grid family. Items rotated off the grids
    (no family axis parallel to the grid) are returned in `skipped`."""
    offset = paper_to_model(rule.paper_offset_in, scale)
    min_gap = paper_to_model(min_gap_in, scale)
    out, skipped = [], []
    for it in items:
        for f in fams:
            if parallel(it.by, f.d, 1e-3):
                plane = "LR"     # family center left/right plane runs along its Y axis
            elif parallel(it.bx, f.d, 1e-3):
                plane = "FB"
            else:
                skipped.append(it.id)
                continue
            pos = dot(it.pt, f.n)
            near = f.nearest(pos)
            if near is None or abs(near[0] - pos) < min_gap:
                continue
            t = dot(it.pt, f.d) + offset
            refs = [("grid", near[1].id), ("item", it.id, plane)]
            if pos < near[0]:
                refs.reverse()
            lo, hi = sorted((near[0], pos))
            out.append(Dim(rule.key, refs, at(lo, f.n, t, f.d), at(hi, f.n, t, f.d)))
    return out, sorted(set(skipped))


class EItem(object):
    """Equipment for edge dimensions: id, center, family axes, and its edges along each axis:
    edges = {"x": [(position along bx, ref key), ...], "y": [... along by]}; the extremes are its edges."""

    def __init__(self, eid, pt, bx, by, edges, category=u""):
        self.id = eid
        self.pt = pt
        self.bx = unit(bx)
        self.by = unit(by)
        self.edges = edges
        self.category = category


def to_edge(fams, items, rule, scale, paper_to_model, min_gap_in, only=None):
    """Each item's edge to the nearest grid, one dimension per grid direction: of its two edges along that
    direction, the one nearer a grid, to that grid. An edge within min_gap of a grid is on the grid (located, no
    dimension). The line runs just past the item on its far side, clear of it. only: {item id: [directions]}
    to make just those (Dimension Check). Returns (dims, rotated ids, ids on a grid, ids with no edges)."""
    offset = paper_to_model(rule.paper_offset_in, scale)
    min_gap = paper_to_model(min_gap_in, scale)
    out, rotated, on_grid, no_edges = [], [], [], []
    for it in items:
        for f in fams:
            if len(f.rows) < 1:
                continue
            if parallel(it.bx, f.n, 1e-3):
                ax, other, a, b = "x", "y", it.bx, it.by
            elif parallel(it.by, f.n, 1e-3):
                ax, other, a, b = "y", "x", it.by, it.bx
            else:
                rotated.append(it.id)
                continue
            if only is not None and not any(parallel(f.n, u, 1e-3) for u in only.get(it.id, [])):
                continue
            es = it.edges.get(ax) or []
            if len(es) < 2:
                no_edges.append(it.id)
                continue
            s = 1.0 if dot(a, f.n) > 0 else -1.0
            pts = sorted((p * s, k) for p, k in es)
            best = None
            for gpos, g in f.rows:
                for e in (pts[0], pts[-1]):
                    dist = abs(e[0] - gpos)
                    if best is None or dist < best[0]:
                        best = (dist, gpos, g, e)
            dist, gpos, g, e = best
            if dist < min_gap:
                on_grid.append(it.id)
                continue
            # line along f.n, just past the item's far edge along f.d (or its center when that side is unknown)
            os_ = it.edges.get(other) or []
            sd = 1.0 if dot(b, f.d) > 0 else -1.0
            far = max([p * sd for p, _ in os_]) if os_ else dot(it.pt, f.d)
            t = far + offset
            refs = [("grid", g.id), ("edge", it.id, e[1])]
            if e[0] < gpos:
                refs.reverse()
            lo, hi = sorted((gpos, e[0]))
            out.append(Dim(rule.key, refs, at(lo, f.n, t, f.d), at(hi, f.n, t, f.d)))
    return out, sorted(set(rotated)), sorted(set(on_grid)), sorted(set(no_edges))


def line_sig(a, b):
    """(direction, offset) of a dimension line: its canonical direction and signed distance from
    the origin across it. Two dims on the same references with matching sig are the same dim."""
    u = canon((b[0] - a[0], b[1] - a[1]))
    return u, dot(a, normal(u))


class Main(object):
    """A straight piece of a pipe or duct main in plan: id, its ends, size (feet)."""

    def __init__(self, mid, p0, p1, size=0.0, label=u""):
        self.id = mid
        self.p0 = p0
        self.p1 = p1
        self.size = size
        self.label = label
        self.dir = canon((p1[0] - p0[0], p1[1] - p0[1]))

    def length(self):
        return math.hypot(self.p1[0] - self.p0[0], self.p1[1] - self.p0[1])


def main_runs(mains, tol=1.0 / 48.0, gap_ft=3.0):
    """Collinear pieces (fittings between them) as runs: [[Main, ...], ...]. Two pieces are one run when they
    lie on one line (within tol) and the gap between them along it is under gap_ft."""
    runs = []
    for m in sorted(mains, key=lambda m: -m.length()):
        lo, hi = sorted((dot(m.p0, m.dir), dot(m.p1, m.dir)))
        for run in runs:
            r0 = run[0]
            off = (m.p0[0] - r0.p0[0], m.p0[1] - r0.p0[1])
            if not parallel(r0.dir, m.dir, 1e-3) or abs(dot(off, normal(r0.dir))) > tol:
                continue
            rlo = min(min(dot(x.p0, m.dir), dot(x.p1, m.dir)) for x in run)
            rhi = max(max(dot(x.p0, m.dir), dot(x.p1, m.dir)) for x in run)
            if lo <= rhi + gap_ft and hi >= rlo - gap_ft:
                run.append(m)
                break
        else:
            runs.append([m])
    return runs


def mains_to_grid(fams, mains, rule, scale, paper_to_model, min_gap_in, tol=1.0 / 48.0, ref=("main", "cl"),
                  on_grid_ft=None):
    """Each run of a main, centreline to the nearest parallel grid: one string per run, across the longest piece
    at its middle (where the run reads best). A run on a grid (within min_gap) needs none; a run at an angle to
    every grid is returned in skipped. ref: (kind, sub) of the line's reference: ("main", "cl") a pipe / duct
    centreline (revit_io.create reads it), ("item", "FB") a beam's centre plane along its length. on_grid_ft: a
    model distance that counts as on the grid, in place of min_gap_in on paper. Returns (dims, skipped ids)."""
    min_gap = paper_to_model(min_gap_in, scale) if on_grid_ft is None else on_grid_ft
    out, skipped = [], []
    for run in main_runs(mains, tol):
        m = max(run, key=lambda x: x.length())
        f = None
        for g in fams:
            if parallel(g.d, m.dir, 1e-3):
                f = g
                break
        if f is None:
            skipped.append(m.id)
            continue
        mid = ((m.p0[0] + m.p1[0]) / 2.0, (m.p0[1] + m.p1[1]) / 2.0)
        pos = dot(mid, f.n)
        near = f.nearest(pos)
        if near is None or abs(near[0] - pos) < min_gap:
            continue
        t = dot(mid, f.d)
        refs = [("grid", near[1].id), (ref[0], m.id, ref[1])]
        if pos < near[0]:
            refs.reverse()
        lo, hi = sorted((near[0], pos))
        d = Dim(rule.key, refs, at(lo, f.n, t, f.d), at(hi, f.n, t, f.d))
        d.run = [x.id for x in run]
        d.u, d.at_u = f.n, [lo, hi]           # the value check after placing (revit_io.wrong_values)
        out.append(d)
    return out, sorted(set(skipped))


class RoofOutline(object):
    """A roof in plan for roof_dims: id, name, and its vertical edge faces [(plan normal, position along that
    normal, face key)]; the face's reference is in the refs dict under (id, face key)."""

    def __init__(self, rid, faces, name=u"", cricket=False):
        self.id = rid
        self.faces = faces
        self.name = name
        self.cricket = cricket


def roof_dims(fams, roofs, rule, scale, paper_to_model, min_gap_in, tol=1.0 / 96.0):
    """Each roof's edge outside to outside along each grid direction: the outermost edge face looking -n to the
    outermost looking +n, the string just outside the roof. A cricket is also located: its edge nearer a grid,
    to that grid (an edge on the grid needs none). Returns dims."""
    off = paper_to_model(rule.paper_offset_in, scale)
    min_gap = paper_to_model(min_gap_in, scale)
    out = []
    for rf in roofs:
        for f in fams:
            lo = hi = None
            for nv, pos, key in rf.faces:
                k = dot(nv, f.n)
                if abs(abs(k) - 1.0) > 1e-3:
                    continue
                p = pos * k                         # position along f.n
                if k < 0 and (lo is None or p < lo[0]):
                    lo = (p, key)
                if k > 0 and (hi is None or p > hi[0]):
                    hi = (p, key)
            if lo is None or hi is None or hi[0] - lo[0] < tol:
                continue
            # the roof's extent along f.d: from the faces across it (their positions along f.d)
            across = [pos * dot(nv, f.d) for nv, pos, _k in rf.faces if abs(abs(dot(nv, f.d)) - 1.0) <= 1e-3]
            t = (max(across) if across else 0.0) + off
            d = Dim(rule.key, [("fedge", rf.id, lo[1]), ("fedge", rf.id, hi[1])], at(lo[0], f.n, t, f.d),
                    at(hi[0], f.n, t, f.d))
            d.u, d.at_u = f.n, [lo[0], hi[0]]
            out.append(d)
            if rf.cricket:
                best = None
                for e in (lo, hi):
                    near = f.nearest(e[0])
                    if near is not None and (best is None or abs(near[0] - e[0]) < abs(best[1][0] - best[0][0])):
                        best = (e, near)
                if best is not None and abs(best[1][0] - best[0][0]) >= min_gap:
                    e, near = best
                    refs = [("grid", near[1].id), ("fedge", rf.id, e[1])]
                    if e[0] < near[0]:
                        refs.reverse()
                    a0, a1 = sorted((near[0], e[0]))
                    c = Dim(rule.key, refs, at(a0, f.n, t + off, f.d), at(a1, f.n, t + off, f.d))
                    c.u, c.at_u = f.n, [a0, a1]
                    out.append(c)
    return out


def parapet_dims(walls, rule_key, scale, paper_to_model, typ_note=u"TYP."):
    """Parapet / coping width, face to face across the wall, once per width (walls of one width read the same):
    at the middle of the longest wall of that width, TYP. below it when more than one wall has it. walls:
    PWalls the roof plan cuts (exterior ones; all of them when none is exterior). Returns dims."""
    ws = [w for w in walls if getattr(w, "exterior", False) and not getattr(w, "curtain", False)] or \
        [w for w in walls if not getattr(w, "curtain", False)]
    by_w = {}
    for w in ws:
        if getattr(w, "phase", "new") == "demolished":
            continue
        by_w.setdefault(round(w.width, 4), []).append(w)
    out = []
    for width, group in sorted(by_w.items()):
        w = max(group, key=lambda x: x.length())
        n = canon(w.o)
        u = w.dir
        lo_nm, lo = w.facing(n, -1, "finish")
        hi_nm, hi = w.facing(n, 1, "finish")
        if hi - lo < 1.0 / 96.0:
            continue
        t = (dot(w.p0, u) + dot(w.p1, u)) / 2.0
        d = Dim(rule_key, [("wall", w.id, lo_nm), ("wall", w.id, hi_nm)], at(lo, n, t, u), at(hi, n, t, u),
                note=typ_note if len(group) > 1 else u"")
        d.u, d.at_u = n, [lo, hi]
        d.min_seg = paper_to_model(0.375, scale)       # a narrow wall: the text moves out (revit_io)
        out.append(d)
    return out


def locate_pair(f, lo, hi, t, rule_key, min_gap=0.0):
    """A string across family f's direction: the nearest grid (when it is not on one of the two), then the two
    faces lo and hi = (position along f.n, ref). At t along f.d. Returns the Dim or None."""
    if hi[0] - lo[0] < 1.0 / 96.0:
        return None
    rows = [lo, hi]
    gl = f.nearest(lo[0])
    gh = f.nearest(hi[0])
    near = gl if gl is not None and (gh is None or abs(gl[0] - lo[0]) <= abs(gh[0] - hi[0])) else gh
    if near is not None and min(abs(near[0] - lo[0]), abs(near[0] - hi[0])) >= min_gap:
        rows.append((near[0], ("grid", near[1].id)))
    rows.sort(key=lambda r: r[0])
    d = Dim(rule_key, [r[1] for r in rows], at(rows[0][0], f.n, t, f.d), at(rows[-1][0], f.n, t, f.d))
    d.u, d.at_u = f.n, [r[0] for r in rows]
    return d


class StairRun(object):
    """A straight stair run: id, its plan direction (going up), and its vertical faces [(normal, pos, key)]."""

    def __init__(self, rid, d, faces, label=u"Stair run"):
        self.id = rid
        self.d = unit(d)
        self.faces = faces
        self.label = label


def _extreme(faces, n, sign):
    """Of faces [(normal, pos along normal, key)], the outermost looking toward sign * n: (pos along n, key)."""
    best = None
    for nv, pos, key in faces:
        k = dot(nv, n)
        if abs(k * sign - 1.0) > 1e-3:
            continue
        p = pos * k
        if best is None or (p > best[0] if sign > 0 else p < best[0]):
            best = (p, key)
    return best


def stair_dims(fams, runs, rule_key, scale, paper_to_model, min_gap_in, off_in=0.375):
    """Each straight run: its side edges (the run's width), from the nearest grid, across the foot of the run;
    and its first nosing (the first riser face, or the first tread's nosing with open risers) to the nearest grid
    across it, beside the run. Returns (dims, ids of runs at an angle to every grid)."""
    off = paper_to_model(off_in, scale)
    min_gap = paper_to_model(min_gap_in, scale)
    out, skipped = [], []
    for rn in runs:
        side = across = None
        for f in fams:
            if parallel(f.d, rn.d, 1e-3):
                side = f            # grids along the run: the side edges are measured across them
            elif parallel(f.n, rn.d, 1e-3):
                across = f
        if side is None and across is None:
            skipped.append(rn.id)
            continue
        dd = rn.d
        foot = _extreme(rn.faces, dd, -1)          # the face at the foot, looking down the run
        if side is not None:
            lo = _extreme(rn.faces, side.n, -1)
            hi = _extreme(rn.faces, side.n, 1)
            if lo and hi:
                k = 1.0 if dot(dd, side.d) > 0 else -1.0
                t = (foot[0] * k if foot else 0.0) - k * off
                d = locate_pair(side, (lo[0], ("fedge", rn.id, lo[1])), (hi[0], ("fedge", rn.id, hi[1])), t,
                                rule_key, min_gap)
                if d is not None:
                    out.append(d)
        if across is not None and foot is not None:
            k = 1.0 if dot(dd, across.n) > 0 else -1.0
            p = foot[0] * k                                 # along across.n
            near = across.nearest(p)
            if near is not None and abs(near[0] - p) >= min_gap:
                sd = _extreme(rn.faces, across.d, 1)
                t = (sd[0] if sd else 0.0) + off
                refs = [("grid", near[1].id), ("fedge", rn.id, foot[1])]
                if p < near[0]:
                    refs.reverse()
                a0, a1 = sorted((near[0], p))
                d = Dim(rule_key, refs, at(a0, across.n, t, across.d), at(a1, across.n, t, across.d))
                d.u, d.at_u = across.n, [a0, a1]
                out.append(d)
    return out, skipped


def _faces_around(walls, n, u, lo, hi, t_lo, t_hi, tol):
    """The wall faces facing into the stretch lo..hi along n (a shaft), from walls running across n whose span
    overlaps t_lo..t_hi along u (across n): ((pos, ref) of the face looking +n at or below lo, (pos, ref) of the
    face looking -n at or above hi)."""
    a = b = None
    for w in walls:
        if getattr(w, "curtain", False) or getattr(w, "phase", "new") == "demolished" or not parallel(w.dir, u, 1e-3):
            continue
        s0, s1 = w.span(u)
        if s1 < t_lo + tol or s0 > t_hi - tol:
            continue
        nm, p = w.facing(n, 1, "finish")
        if p <= lo + tol and (a is None or p > a[0]):
            a = (p, ("wall", w.id, nm))
        nm, p = w.facing(n, -1, "finish")
        if p >= hi - tol and (b is None or p < b[0]):
            b = (p, ("wall", w.id, nm))
    return a, b


def shaft_dims(fams, shafts, walls, rule_key, scale, paper_to_model, min_gap_in, tol=1.0 / 12.0, reach=1.5):
    """Each shaft [(id, outline points)]: the wall faces around it, face to face each grid direction (within reach
    of its outline), from the nearest grid. Returns (dims, ids with no wall faces found)."""
    min_gap = paper_to_model(min_gap_in, scale)
    out, bare = [], []
    for sid, pts in shafts:
        got = False
        for f in fams:
            ns = [dot(p, f.n) for p in pts]
            ts = [dot(p, f.d) for p in pts]
            a, b = _faces_around(walls, f.n, f.d, min(ns), max(ns), min(ts), max(ts), tol)
            if a is None or b is None or min(ns) - a[0] > reach or b[0] - max(ns) > reach:
                continue
            d = locate_pair(f, a, b, (min(ts) + max(ts)) / 2.0, rule_key, min_gap)
            if d is not None:
                out.append(d)
                got = True
        if not got:
            bare.append(sid)
    return out, bare


def demo_dims(fams, walls, rule_key, off_ft, tol=1.0 / 96.0):
    """Partial demolition: a demolished wall in line with a wall that stays and touching it. Its ends along the
    run, from the nearest grid across the line; the string just off the wall. Returns dims."""
    out = []
    keep = [w for w in walls if getattr(w, "phase", "new") != "demolished" and not getattr(w, "curtain", False)]
    for w in walls:
        if getattr(w, "phase", "new") != "demolished":
            continue
        u = w.dir
        n = normal(u)
        m = dot(w.p0, n)
        s0, s1 = w.span(u)
        touch = [o for o in keep if parallel(o.dir, u, 1e-3) and abs(dot(o.p0, n) - m) < tol and
                 (abs(o.span(u)[1] - s0) < 0.5 or abs(o.span(u)[0] - s1) < 0.5)]
        if not touch:
            continue                                    # all of the wall goes: shown, not dimensioned
        ends = [(w.ends[k], ("wall", w.id, k)) for k in ("end0", "end1") if k in w.ends]     # along w.dir = u
        if len(ends) < 2:
            # the end at the joint is the wall that stays: its end face there
            for o in touch:
                osg = 1.0 if dot(o.dir, u) > 0 else -1.0
                for k in ("end0", "end1"):
                    if k in o.ends and min(abs(o.ends[k] * osg - s0), abs(o.ends[k] * osg - s1)) < 0.5:
                        ends.append((o.ends[k] * osg, ("wall", o.id, k)))
        ends = sorted(dict((round(e[0], 4), e) for e in ends).values(), key=lambda e: e[0])
        if len(ends) < 2:
            continue
        f = None
        for g in fams:
            if parallel(g.n, u, 1e-3):
                f = g
        rows = list(ends)
        if f is not None:
            k = 1.0 if dot(f.n, u) > 0 else -1.0
            near = f.nearest(ends[0][0] * k)
            if near is not None:
                rows.append((near[0] * k, ("grid", near[1].id)))
        rows.sort(key=lambda r: r[0])
        line = m + w.width / 2.0 + off_ft
        d = Dim(rule_key, [r[1] for r in rows], at(rows[0][0], u, line, n), at(rows[-1][0], u, line, n))
        d.u, d.at_u = u, [r[0] for r in rows]
        out.append(d)
    return out


STRUCT_ON_GRID_FT = 1.0 / 96.0     # structure 1/8" off a grid is off it: a deck edge 9" past the grid is dimensioned


def beam_dims(fams, beams, rule, scale, paper_to_model, min_gap_in, on_grid_ft=STRUCT_ON_GRID_FT):
    """Beams centreline to the nearest parallel grid (a beam within on_grid_ft of a grid needs none). Beams of one beam system: only
    the one nearest a grid is located, its spacing noted below it ("@ s O.C."; d.oc). A cantilever (Main.free =
    [free end points]): the end, from the nearest grid along the beam. Returns (dims, skipped ids)."""
    systems = {}
    loose = []
    for b in beams:
        if getattr(b, "system", None):
            systems.setdefault(b.system, []).append(b)
        else:
            loose.append(b)
    keep = list(loose)
    notes = {}
    for sid, bs in systems.items():
        m0 = bs[0]
        n = normal(m0.dir)
        pos = sorted(dot(b.p0, n) for b in bs)
        sp = [b_ - a_ for a_, b_ in zip(pos, pos[1:])]
        f = None
        for g in fams:
            if parallel(g.d, m0.dir, 1e-3):
                f = g
        if f is None:
            keep += bs
            continue
        first = min(bs, key=lambda b: min(abs(dot(b.p0, f.n) - gp) for gp, _g in f.rows) if f.rows else 0.0)
        keep.append(first)
        if len(bs) > 1 and sp and max(sp) - min(sp) < 1.0 / 96.0:
            notes[first.id] = (len(bs), sp[0])
    dims, skipped = mains_to_grid(fams, keep, rule, scale, paper_to_model, min_gap_in, ref=("item", "FB"),
                                  on_grid_ft=on_grid_ft)
    for d in dims:
        for i in getattr(d, "run", []):
            if i in notes:
                d.oc = {0: notes[i]}            # "@ s O.C." below the string (revit_io.create)
    # cantilevers: the free end along the beam, from the nearest grid across it
    off = paper_to_model(rule.paper_offset_in, scale)
    for b in beams:
        for e in getattr(b, "free", None) or ():
            for f in fams:
                if not parallel(f.n, b.dir, 1e-3):
                    continue
                p = dot(e, f.n)
                near = f.nearest(p)
                if near is None or abs(near[0] - p) < on_grid_ft:
                    continue
                t = dot(e, f.d) + off
                refs = [("grid", near[1].id), ("face", b.id, "end", p, tuple(f.n))]
                if p < near[0]:
                    refs.reverse()
                a0, a1 = sorted((near[0], p))
                d = Dim(rule.key, refs, at(a0, f.n, t, f.d), at(a1, f.n, t, f.d), note=u"CANTILEVER")
                d.u, d.at_u = f.n, [a0, a1]
                dims.append(d)
    return dims, skipped


class SlabOutline(object):
    """A slab for slab_dims: id, its vertical faces [(normal, pos, key)], and its holes [[(x, y), ...]]."""

    def __init__(self, sid, faces, holes=(), label=u"Slab"):
        self.id = sid
        self.faces = faces
        self.holes = [list(h) for h in holes]
        self.label = label


def _face_at(faces, n, pos, sign, tol):
    """The face looking toward sign * n at pos along n (within tol): key or None."""
    for nv, p, key in faces:
        k = dot(nv, n)
        if abs(k * sign - 1.0) <= 1e-3 and abs(p * k - pos) <= tol:
            return key
    return None


def slab_dims(fams, slabs, rule_key, scale, paper_to_model, min_gap_in, tol=1.0 / 48.0, on_grid_ft=STRUCT_ON_GRID_FT):
    """Slab (deck) edges from the column grids: along each grid direction, one string nearest grid - edge - edge -
    nearest grid (a grid on an edge reads as that edge); and each opening in the slab: its faces each way, from
    the nearest grid. Returns (dims, openings with no faces found)."""
    off = paper_to_model(0.5, scale)
    min_gap = on_grid_ft
    out, bare = [], 0
    for sl in slabs:
        for f in fams:
            lo = _extreme(sl.faces, f.n, -1)
            hi = _extreme(sl.faces, f.n, 1)
            if not lo or not hi or hi[0] - lo[0] < tol:
                continue
            rows = [(lo[0], ("fedge", sl.id, lo[1])), (hi[0], ("fedge", sl.id, hi[1]))]
            for e in (lo, hi):
                near = f.nearest(e[0])
                if near is not None and abs(near[0] - e[0]) >= min_gap and \
                        not any(r[1] == ("grid", near[1].id) for r in rows):
                    rows.append((near[0], ("grid", near[1].id)))
            rows.sort(key=lambda r: r[0])
            ta = _extreme(sl.faces, f.d, 1)
            t = (ta[0] if ta else 0.0) + off
            d = Dim(rule_key, [r[1] for r in rows], at(rows[0][0], f.n, t, f.d), at(rows[-1][0], f.n, t, f.d))
            d.u, d.at_u = f.n, [r[0] for r in rows]
            out.append(d)
        for hole in sl.holes:
            got = False
            for f in fams:
                ns = [dot(q, f.n) for q in hole]
                ts = [dot(q, f.d) for q in hole]
                a = _face_at(sl.faces, f.n, min(ns), 1, tol)        # the face on the low side looks into the hole
                b = _face_at(sl.faces, f.n, max(ns), -1, tol)
                if a is None or b is None:
                    continue
                d = locate_pair(f, (min(ns), ("fedge", sl.id, a)), (max(ns), ("fedge", sl.id, b)),
                                (min(ts) + max(ts)) / 2.0, rule_key, min_gap)
                if d is not None:
                    out.append(d)
                    got = True
            if not got:
                bare += 1
    return out, bare


class ArcGrid(object):
    """An arc grid as the view shows it: centre (x, y), radius, its angles a0..a1 (radians, a1 > a0)."""

    def __init__(self, gid, centre, r, a0, a1, name=u""):
        self.id = gid
        self.c = centre
        self.r = r
        self.a0, self.a1 = a0, a1
        self.name = name


def _ang(v):
    return math.atan2(v[1], v[0])


def arc_grid_dims(arcs, grids, off_ft, tol=1.0 / 96.0):
    """Curved grids (decided 2026-12-11: curved walls / arc grids are dimensioned, not skipped).
    Per centre: the concentric arc grids along one radial line (where their angles overlap, at the middle) as a
    linear string, arc to arc - Revit measures concentric arcs radially; the straight grids through the centre
    (radial grids), each next pair as one angular string at the outermost radius plus off_ft.
    Returns [{"kind": "radial", "refs": [ids], "p0", "p1"} | {"kind": "angular", "refs": [ids], "c", "r", "a0",
    "a1"}]."""
    out = []
    centres = []
    for a in arcs:
        for c in centres:
            if abs(c[0][0] - a.c[0]) <= tol and abs(c[0][1] - a.c[1]) <= tol:
                c[1].append(a)
                break
        else:
            centres.append((a.c, [a]))
    for c, group in centres:
        group.sort(key=lambda a: a.r)
        lo = max(a.a0 for a in group)
        hi = min(a.a1 for a in group)
        if len(group) >= 2 and hi > lo:
            m = (lo + hi) / 2.0
            d = (math.cos(m), math.sin(m))
            out.append({"kind": "radial", "refs": [a.id for a in group],
                        "p0": (c[0] + d[0] * group[0].r, c[1] + d[1] * group[0].r),
                        "p1": (c[0] + d[0] * group[-1].r, c[1] + d[1] * group[-1].r)})
        rad = []
        for g in grids:
            v = (g.p1[0] - g.p0[0], g.p1[1] - g.p0[1])
            ln = math.hypot(v[0], v[1])
            if ln < tol:
                continue
            u = (v[0] / ln, v[1] / ln)
            w = (c[0] - g.p0[0], c[1] - g.p0[1])
            if abs(w[0] * u[1] - w[1] * u[0]) > tol:
                continue                        # not through the centre
            far = max((g.p0, g.p1), key=lambda p: math.hypot(p[0] - c[0], p[1] - c[1]))
            rad.append((_ang((far[0] - c[0], far[1] - c[1])), g.id))
        rad.sort()
        r = max(a.r for a in group) + off_ft
        for (t0, g0), (t1, g1) in zip(rad, rad[1:]):
            if 1e-6 < t1 - t0 < math.pi:
                out.append({"kind": "angular", "refs": [g0, g1], "c": c, "r": r, "a0": t0, "a1": t1})
    return out


def mark_existing(dims, pwalls):
    """Mark the segments of each string that end on an existing wall: d.pm = {segment index}, written as a
    plus-minus suffix by revit_io.create. Only existing work gets it; there is no VIF (left to the user)."""
    ex = set(w.id for w in pwalls if getattr(w, "phase", "new") == "existing")
    for d in dims:
        pm = set()
        for i, r in enumerate(d.refs):
            if r[0] == "wall" and r[1] in ex:
                if i > 0:
                    pm.add(i - 1)
                if i < len(d.refs) - 1:
                    pm.add(i)
        d.pm = pm


def drop_existing(dims, existing, near_ft):
    """Leave out dimensions already in the view: same referenced elements and a parallel line within
    near_ft (so the top and bottom grid strings are both kept, but running the tool twice, or after
    nudging a dimension a little, adds nothing). existing: list of (key, a, b)."""
    seen = [(k, line_sig(a, b)) for k, a, b in existing]
    out = []
    for d in dims:
        k = d.key()
        u, off = line_sig(d.a, d.b)
        dup = False
        for k2, (u2, off2) in seen:
            if k2 == k and parallel(u, u2, 1e-3) and abs(off - off2) < near_ft:
                dup = True
                break
        if dup:
            continue
        seen.append((k, (u, off)))
        out.append(d)
    return out


_NUMBER_TEXT = re.compile(u"^\\s*-?\\d+(\\s*'\\s*-?)?(\\s*\\d+)?(\\s+\\d+/\\d+)?\\s*\"?\\s*$")


def is_number_text(text):
    """Is an override a length typed over the real value (12'-6", 3 1/2"), not a word (EQ, VARIES, 4 @ 6'-0")?"""
    return bool(text) and bool(_NUMBER_TEXT.match(text))


def reconcile(planned, existing, near_ft, dim_id):
    """Reconcile the dimensions in the view with the plan (decided 2026-12-11: any dimension, hand-placed ones too;
    one undo; every change listed). existing: [(dimension id, key, a, b, [(segment index, override text)])].
    Per existing dimension:
      keep      a planned string has its references and lies within near_ft of it;
      move      a planned string has its references on another line: the dimension moves there (dx, dy) and
                the planned string is not placed again;
      rebuild   a planned string measures all its references and more: it is taken out, the string replaces it;
      duplicate an earlier dimension has the same references on the same line: taken out;
      correct   a segment shows a length typed over the real value: the typed text is cleared.
    Returns (actions [(action, dimension id, data)], planned dim_ids not to place)."""
    acts, drop = [], set()
    seen = []
    for did, key, a, b, overs in existing:
        u, off = line_sig(a, b)
        dup = [s_ for s_ in seen if s_[0] == key and parallel(s_[1], u, 1e-3) and abs(s_[2] - off) < near_ft]
        if dup:
            acts.append(("duplicate", did, dup[0][3]))
            continue
        seen.append((key, u, off, did))
        for i, txt in overs:
            if is_number_text(txt):
                acts.append(("correct", did, i))
        same = [d for d in planned if d.key() == key and parallel(line_sig(d.a, d.b)[0], u, 1e-3)]
        if same:
            d = min(same, key=lambda d: abs(line_sig(d.a, d.b)[1] - off))
            pu, poff = line_sig(d.a, d.b)
            drop.add(dim_id(d))
            if abs(poff - off) >= near_ft:
                n = normal(pu)
                acts.append(("move", did, (n[0] * (poff - off), n[1] * (poff - off))))
            continue
        more = [d for d in planned if key < d.key() and parallel(line_sig(d.a, d.b)[0], u, 1e-3)]
        if more:
            acts.append(("rebuild", did, dim_id(more[0])))
    return acts, drop


# ---------------------------------------------------------------------------
# Exterior strings
# ---------------------------------------------------------------------------
class FWall(object):
    """An exterior wall in plan. p0 / p1: location line ends; o: exterior side (Revit Orientation);
    core: core exterior face position along o; outer: exterior finish face position along o."""

    def __init__(self, wid, p0, p1, o, core, outer, width):
        self.id = wid
        self.p0 = p0
        self.p1 = p1
        self.o = unit(o)
        self.core = core
        self.outer = outer
        self.width = width
        self.dir = canon((p1[0] - p0[0], p1[1] - p0[1]))


class Opening(object):
    """A door / window in an exterior wall: center point and width along the wall."""

    def __init__(self, oid, host, pt, width, bx=(1.0, 0.0), curtain=False):
        self.id = oid
        self.host = host
        self.pt = pt
        self.width = width
        self.bx = unit(bx)   # family X axis: the family's Left reference is on its -X side
        self.curtain = curtain  # a door / panel set in a curtain wall


def same_dir(a, b, tol=1e-3):
    return parallel(a, b, tol) and dot(a, b) > 0


def _touches(p, f, tol):
    """Wall p (perpendicular to facade wall f) has an end on f's line, within f's run."""
    u = f.dir
    lo, hi = sorted((dot(f.p0, u), dot(f.p1, u)))
    for e in (p.p0, p.p1):
        if abs(dot(e, f.o) - dot(f.p0, f.o)) <= tol and lo - tol <= dot(e, u) <= hi + tol:
            return True
    return False


def facades(walls):
    """Group walls into facade sides: {okey(o): (o, u, [facade walls])}, u = run direction."""
    out = {}
    for w in walls:
        k = okey(w.o)
        if k not in out:
            out[k] = (w.o, canon(normal(w.o)), [])
        out[k][2].append(w)
    return out


def _faces_along(w, v):
    """(near, far) of wall w's thickness measured along v (w.o parallel to v)."""
    sg = 1.0 if dot(w.o, v) > 0 else -1.0
    a, b = w.outer * sg, (w.outer - w.width) * sg
    return min(a, b), max(a, b)


def _run(w, v):
    lo, hi = sorted((dot(w.p0, v), dot(w.p1, v)))
    return lo, hi


def visible(walls, o, u, pos, depth, own=(), tol=1.0 / 256.0, upto=float("inf")):
    """A witness line from (pos along u, depth along o) straight out along o, as far as upto, crosses no wall
    but its own."""
    for w in walls:
        if w.id in own:
            continue
        if parallel(w.o, o, 1e-3):                      # a wall across the witness line
            lo, hi = _run(w, u)
            near_ = _faces_along(w, o)[0]
            if lo + tol < pos < hi - tol and depth + tol < near_ < upto:
                return False
        elif parallel(w.o, u, 1e-3):                    # a wall the witness line would run inside
            lo, hi = _faces_along(w, u)
            if lo + tol < pos < hi - tol and _run(w, o)[1] > depth + tol and _run(w, o)[0] < upto:
                return False
    return True


def _groups(fws, u, tol):
    """Facade walls in runs: same face depth and touching end to end along u."""
    out = []
    for w in sorted(fws, key=lambda w: (round(w.outer, 3), _run(w, u)[0])):
        lo, hi = _run(w, u)
        g = out[-1] if out else None
        if g and abs(g["depth"] - w.outer) <= tol and lo <= g["hi"] + max(w.width, 0.01) + tol:
            g["walls"].append(w)
            g["hi"] = max(g["hi"], hi)
        else:
            out.append({"depth": w.outer, "walls": [w], "lo": lo, "hi": hi})
    return out


def exterior(walls, openings, tier, rules_by_rank, scale, p2m, first_ft, gap_ft, small_tier="small",
             reach_ft=None, tol=1.0 / 256.0):
    """Exterior strings, each wall and opening on the side it faces, located from its nearest datum:
      - main strings sit just outside the side's outermost face and take what lies within reach_ft of it
        (a shallow jog or bump-out still reads from the main string);
      - a run of wall deeper than that (a recessed leg, the inside of a U, a bump-out's flank) gets its own short
        strings just outside its own face, between the walls it meets, instead of throwing witness lines across
        the plan;
      - nothing is measured whose witness line would cross another wall;
      - the overall runs between the outermost corners whose witness lines reach it without crossing a wall.
    rules_by_rank: {1|2|3: Rule}. Returns (dims, outline), outline = {okey(o): outermost face along o}."""
    dims, outline = [], {}
    sides = facades(walls)
    for k, (o, u, fws) in sides.items():
        base = max(w.outer for w in fws)
        outline[k] = base
        reach = reach_ft if reach_ft is not None else float("inf")
        perp = [w for w in walls if parallel(w.o, u, 1e-3)]
        groups = _groups(fws, u, tol)
        for g in groups:
            g["main"] = base - g["depth"] <= reach + tol
            g["corners"], g["ops"] = {}, []
            gids = set(w.id for w in g["walls"])
            # main strings: witness lines run out past the side; local strings: only to their own outer string
            upto = float("inf") if g["main"] else stack_pos(g["depth"], 2, first_ft, gap_ft) + tol
            for p in perp:
                if any(_touches(p, f, max(p.width, f.width) + 0.01) for f in g["walls"]):
                    pos = p.core * dot(p.o, u)
                    if visible(walls, o, u, pos, g["depth"], own=(p.id,) + tuple(gids), tol=tol, upto=upto):
                        g["corners"][round(pos, 4)] = (pos, ("wall", p.id, "core_ext"))
            for op in openings:
                if op.host in gids and visible(walls, o, u, dot(op.pt, u), g["depth"], own=(op.host,), tol=tol,
                                               upto=upto):
                    g["ops"].append(op)

        def strings_for(gs):
            corners, ops = {}, []
            for g in gs:
                corners.update(g["corners"])
                ops += g["ops"]
            corner_list = sorted(corners.values(), key=lambda r: r[0])
            ops.sort(key=lambda op: dot(op.pt, u))
            st = {}
            if 1 in rules_by_rank and tier != small_tier and ops:
                jambs = []
                for op in ops:
                    c = dot(op.pt, u)
                    lo, hi = ("L", "R") if dot(op.bx, u) >= 0 else ("R", "L")
                    jambs.append((c - op.width / 2.0, ("open", op.id, lo)))
                    jambs.append((c + op.width / 2.0, ("open", op.id, hi)))
                st[1] = jambs
            if 2 in rules_by_rank:
                row = list(corner_list)
                if tier != small_tier:
                    row += [(dot(op.pt, u), ("open", op.id, "C")) for op in ops]
                st[2] = sorted(row, key=lambda r: r[0])
            return st, corner_list

        def emit(st, at_depth, local):
            for rank, row in sorted(st.items()):
                if len(row) < 2:
                    continue
                pos = stack_pos(at_depth, rank, first_ft, gap_ft)
                dm = Dim(rules_by_rank[rank].key, [r[1] for r in row], at(pos, o, row[0][0], u),
                         at(pos, o, row[-1][0], u))
                dm.out = o
                dm.local = local
                dm.u, dm.at_u = u, [r[0] for r in row]
                dm.corner_only = all(r[1][0] == "wall" for r in row)
                dims.append(dm)

        main, main_corners = strings_for([g for g in groups if g["main"]])
        emit(main, base, False)
        for g in groups:
            if not g["main"]:
                emit(strings_for([g])[0], g["depth"], True)

        if 3 in rules_by_rank:
            ends = {}                       # outermost corners reachable from the overall, any depth
            for g in groups:
                gids = tuple(w.id for w in g["walls"])
                for key, c in g["corners"].items():
                    if g["main"] or visible(walls, o, u, c[0], g["depth"], own=(c[1][1],) + gids, tol=tol):
                        ends[key] = c
            ends = sorted(ends.values(), key=lambda r: r[0])
            if len(ends) >= 2:
                pair = [ends[0], ends[-1]]
                row2 = main.get(2) or []
                if not (len(row2) == 2 and [r[1] for r in row2] == [r[1] for r in pair]):
                    pos = stack_pos(base, 3, first_ft, gap_ft)
                    dm = Dim(rules_by_rank[3].key, [r[1] for r in pair], at(pos, o, pair[0][0], u),
                             at(pos, o, pair[-1][0], u))
                    dm.out = o
                    dm.local = False
                    dm.u, dm.at_u, dm.corner_only = u, [r[0] for r in pair], True
                    dims.append(dm)
    return _drop_repeats(dims, tol), outline


def _drop_repeats(dims, tol):
    """A short string that only measures between corners is dropped when a parallel string already has all its
    points (the two sides of a notch, the two flanks of a bump-out measure the same depth). Strings with
    openings stay, and so do the main strings and overalls."""
    out = []
    for d in dims:
        if d.local and d.corner_only:
            mine = d.at_u
            if any(e is not d and same_dir(e.u, d.u) and
                   all(any(abs(m - x) <= max(tol, 0.01) for x in e.at_u) for m in mine) and
                   not (e.local and e.corner_only and dims.index(e) > dims.index(d))
                   for e in dims):
                continue
        out.append(d)
    return out


# ---------------------------------------------------------------------------
# Interior strings: partitions from the datum, CLEAR across egress / clearance rooms
# ---------------------------------------------------------------------------
class PWall(object):
    """Any straight wall in plan. faces: {name: position along o} for "ext" / "int" (finish faces) and
    "core_ext" / "core_int" (core boundary faces). o: exterior side (Revit Orientation)."""

    def __init__(self, wid, p0, p1, o, faces, width, exterior=False, structural=False, datum=False, phase="new",
                 ends=None):
        self.id = wid
        self.ends = dict(ends or {})    # {"end0" / "end1": position of that end face along dir} where Revit has one
        self.curtain = False            # a curtain wall: stops other walls' ends; no side faces measured to
        self.cw_ends = {}               # curtain wall: {"end0" / "end1": outer face of its border mullion, along dir}
        self.cw_grids = []              # curtain wall: [(position along dir, grid line id)] of its vertical grids
        self.cw_border = 0.0            # curtain wall: half its border mullions' width (end face to their centre)
        self.phase = phase          # in the view's phase: "new", "existing" (to remain) or "demolished"
        self.p0 = p0
        self.p1 = p1
        self.o = unit(o)
        self.faces = faces
        self.width = width
        self.exterior = exterior
        self.structural = structural
        self.datum = datum          # ODI Dim Datum checked on the wall
        self.dir = canon((p1[0] - p0[0], p1[1] - p0[1]))

    def face_n(self, name, n):
        """Position of a face along n (n parallel to o)."""
        return self.faces[name] * (1.0 if dot(self.o, n) > 0 else -1.0)

    def facing(self, n, sign, kind="core"):
        """(face name, position along n) of the face looking toward -n (sign < 0) or +n (sign > 0)."""
        names = ("core_ext", "core_int") if kind == "core" else ("ext", "int")
        rows = [(nm, self.face_n(nm, n)) for nm in names]
        return min(rows, key=lambda r: r[1]) if sign < 0 else max(rows, key=lambda r: r[1])

    def span(self, u):
        return tuple(sorted((dot(self.p0, u), dot(self.p1, u))))

    def length(self):
        return math.hypot(self.p1[0] - self.p0[0], self.p1[1] - self.p0[1])


def wall_groups(walls):
    """Walls by run direction: [(u, n, [walls])], n = canon(normal(u))."""
    groups = []
    for w in walls:
        for grp in groups:
            if parallel(grp[0], w.dir, 1e-3):
                grp[2].append(w)
                break
        else:
            groups.append((w.dir, canon(normal(w.dir)), [w]))
    return groups


def corner_datum(walls, n, u):
    """The bottom-left building corner for strings along n: the core exterior face of the exterior wall on
    the -n side (left facade for x, bottom facade for y); the lowest along u when there are several.
    Returns (position along n, ref) or None."""
    best = None
    for w in walls:
        if not w.exterior or not parallel(w.o, n, 1e-3) or dot(w.o, n) > 0:
            continue
        pos = w.face_n("core_ext", n)
        key = (round(pos, 4), w.span(u)[0])
        if best is None or key < best[0]:
            best = (key, pos, ("wall", w.id, "core_ext"))
    return (best[1], best[2]) if best else None


def local_datum(walls, n, u, t, below, tol=1.0 / 256.0):
    """The exterior wall a string at t (along u) actually meets before its first partition (at `below` along
    n): the nearest one under it whose run covers t. Its core exterior face when it faces -n (the building
    corner side), else its core face looking toward the partitions. Returns (pos, ref) or None."""
    best = None
    for w in walls:
        if not w.exterior or not parallel(w.o, n, 1e-3):
            continue
        lo, hi = w.span(u)
        if not (lo - tol < t < hi + tol):
            continue
        if dot(w.o, n) < 0:
            name, pos = "core_ext", w.face_n("core_ext", n)
        else:
            name, pos = w.facing(n, 1)
        if pos < below - tol and (best is None or pos > best[0]):
            best = (pos, ("wall", w.id, name))
    return best


def datum_wall(walls, n, u, targets):
    """Callouts: the datum wall for strings along n - the one marked ODI Dim Datum, else the longest wall
    running along u. Measured from the side facing most of the other walls. Returns (pos, ref, id) or None."""
    cand = [w for w in walls if parallel(w.dir, u, 1e-3)]
    if not cand:
        return None
    marked = [w for w in cand if w.datum]
    w = max(marked or cand, key=lambda x: x.length())
    mid = w.face_n("core_ext", n)
    others = [t.face_n("core_ext", n) for t in targets if t.id != w.id]
    sign = 1 if sum(1 for p in others if p > mid) >= sum(1 for p in others if p < mid) else -1
    name, pos = w.facing(n, sign)
    return pos, ("wall", w.id, name), w.id


def grid_datum(fams, u, pos):
    """Fallback datum: the grid running along u nearest to pos (the first wall), on its datum side (-n) when
    there is one there, so the string starts at the grid. (pos, ref) or None. The family's n is canon(normal(u))."""
    for f in fams:
        if parallel(f.d, u, 1e-3):
            below = [r for r in f.rows if r[0] <= pos]
            near = below[-1] if below else f.nearest(pos)
            if near is not None:
                return near[0], ("grid", near[1].id)
    return None


def _t_range(bounds, u):
    if bounds is None:
        return None
    return -support(bounds, (-u[0], -u[1])), support(bounds, u)


def interior(walls, rule_key, mode="corner", fams=(), bounds=None, tol=1.0 / 256.0, edge_ft=0.5,
             structural_only=False):
    """Chain strings locating every partition once per direction, each from the datum, to the core face
    that looks toward the datum. mode "corner": each string starts at the exterior wall it meets before its
    first partition (its nearest datum), else the bottom-left building corner, else the nearest grid;
    mode "callout": datum = one side of the datum wall. Each string is a line across the walls it locates,
    put where it crosses the most walls not yet located, midway between the walls it would run along.
    bounds: the crop as a plan rect; strings stay inside it. Returns dims."""
    dims = []
    for u, n, grp in wall_groups(walls):
        targets = [w for w in grp if not w.exterior and (w.structural or not structural_only)]
        datum_id = None
        if mode == "callout":
            d = datum_wall(walls, n, u, targets)
            if d is not None:
                datum_id = d[2]
                d = d[:2]
        else:
            d = corner_datum(walls, n, u)
        targets = [w for w in targets if w.id != datum_id]
        if not targets:
            continue
        if d is None:
            d = grid_datum(fams, u, min(w.face_n("core_ext", n) for w in targets))
        if d is None:
            continue
        dpos, dref = d
        rows = {}
        for w in targets:
            mid = w.face_n("core_ext", n)
            name, pos = w.facing(n, -1 if mid > dpos else 1)
            if abs(pos - dpos) <= tol:
                continue            # in line with the datum: already located
            rows[w.id] = (pos, ("wall", w.id, name), w.span(u))
        perp = [dot(w.p0, u) for w in walls if parallel(w.dir, n, 1e-3)]
        rng = _t_range(bounds, u)
        placed = []
        left = set(rows)
        while left:
            pts = set(perp + placed)
            for i in left:
                pts.add(rows[i][2][0])
                pts.add(rows[i][2][1])
            pts = sorted(pts)
            cands = [(a + b) / 2.0 for a, b in zip(pts, pts[1:]) if b - a > 2 * tol]
            if rng is not None:
                cands = [t for t in cands if rng[0] + edge_ft < t < rng[1] - edge_ft]
            best = None
            for t in cands:
                hit = [i for i in left if rows[i][2][0] + tol < t < rows[i][2][1] - tol]
                if not hit:
                    continue
                gap = min([abs(t - p) for p in perp + placed] or [1e9])
                score = (len(hit), gap)
                if best is None or score > best[0]:
                    best = (score, t, hit)
            if best is None:
                break
            _, t, hit = best
            located = set(hit)
            for i in left:          # walls in line with one located here are located too
                if any(abs(rows[i][0] - rows[j][0]) <= tol for j in hit):
                    located.add(i)
            left -= located
            placed.append(t)
            spos, sref = dpos, dref
            if mode != "callout":
                # nearest datum: the exterior wall this line meets before its first partition, so the string
                # never runs outside the building to reach the far corner
                first = min(rows[i][0] for i in hit)
                loc = local_datum(walls, n, u, t, first + tol, tol)
                if loc is not None and loc[0] >= dpos - tol:
                    spos, sref = loc
            row = {round(spos, 4): (spos, sref)}
            for i in hit:
                row.setdefault(round(rows[i][0], 4), (rows[i][0], rows[i][1]))
            row = sorted(row.values(), key=lambda r: r[0])
            if len(row) < 2:
                continue
            dims.append(Dim(rule_key, [r[1] for r in row], at(row[0][0], n, t, u), at(row[-1][0], n, t, u)))
    return dims


def _mid_n(w, n):
    """The wall's centre line position along n."""
    return dot(((w.p0[0] + w.p1[0]) / 2.0, (w.p0[1] + w.p1[1]) / 2.0), n)


def free_end(w, k, walls, tol=1.0 / 12.0):
    """Is end k ("end0" / "end1") of wall w free - not inside or against another wall's body (joined or not: a
    tile finish wall stopping on a partition is not free)?"""
    p = w.p0 if k == "end0" else w.p1
    for o in walls:
        if o.id == w.id:
            continue
        on = canon(normal(o.dir))
        lo, hi = o.span(o.dir)
        t, m = dot(p, o.dir), dot(p, on)
        if parallel(o.dir, w.dir, 1e-3) and abs(m - _mid_n(o, on)) > (o.width + w.width) / 4.0:
            continue        # running alongside (a finish on a partition): does not stop the end
        if lo - w.width / 2.0 - tol <= t <= hi + w.width / 2.0 + tol and                 abs(m - _mid_n(o, on)) <= o.width / 2.0 + w.width / 2.0 + tol:
            return False
    return True


def wall_ends(walls, rule_key, bounds=None, tol=1.0 / 256.0, off_ft=1.0, min_seg_ft=1.0 / 24.0, ops=()):
    """Wall end conditions: where a wall stops short of other walls (a stub, a finish wall at a door opening, a
    partition ending in a room), or has doors, windows or curtain wall openings in it, a string along its run
    locates them - from the face of the nearest wall across its line behind the first, through every free end
    and both edges of every opening on that line, to the nearest wall across it beyond. Collinear walls share
    one string (two ends at an opening read as the opening). Exterior walls' openings are left to the exterior
    strings. The string runs off_ft off the wall, on the side the walls across it reach into. ops: Openings
    (host = wall id). Returns dims."""
    dims = []
    groups = []
    for w in walls:
        if w.phase == "demolished":
            continue
        n = canon(normal(w.dir))
        hit = None
        for g in groups:
            # one line: collinear walls, and walls whose faces touch (a tile finish on its partition)
            if parallel(g["u"], w.dir, 1e-3) and any(
                    abs(_mid_n(w, g["n"]) - _mid_n(x, g["n"])) <= (w.width + x.width) / 2.0 + tol for x in g["walls"]):
                hit = g
                break
        if hit is None:
            groups.append({"u": w.dir, "n": n, "walls": [w]})
        else:
            hit["walls"].append(w)
    for g in groups:
        ms = [(_mid_n(x, g["n"]) - x.width / 2.0, _mid_n(x, g["n"]) + x.width / 2.0) for x in g["walls"]]
        g["lo"], g["hi"] = min(a for a, _b in ms), max(b for _a, b in ms)
        g["m"], g["w"] = (g["lo"] + g["hi"]) / 2.0, g["hi"] - g["lo"]
    for g in groups:
        u, n, m = g["u"], g["n"], g["m"]
        ends = []
        for w in g["walls"]:
            sgn = 1.0 if dot(w.dir, u) > 0 else -1.0
            for k in ("end0", "end1"):
                if k in w.ends and free_end(w, k, walls):
                    ends.append((w.ends[k] * sgn, ("wall", w.id, k)))
        hosts = set(w.id for w in g["walls"])
        if not any(w.exterior for w in g["walls"]):
            for w in g["walls"]:
                if w.curtain and "end0" in w.cw_ends and "end1" in w.cw_ends:
                    sgn = 1.0 if dot(w.dir, u) > 0 else -1.0
                    a0, a1 = w.cw_ends["end0"] * sgn, w.cw_ends["end1"] * sgn
                    k0, k1 = ("end0", "end1") if a0 <= a1 else ("end1", "end0")
                    ends.append((min(a0, a1), ("cw", w.id, k0)))      # the total opening, not its doors
                    ends.append((max(a0, a1), ("cw", w.id, k1)))
            nv = (u[0], u[1])
            for op in ops:
                if op.host not in hosts or op.width <= 0 or op.curtain:
                    continue
                c = dot(op.pt, u)
                lo, hi = ("L", "R") if dot(op.bx, u) >= 0 else ("R", "L")
                ends.append((c - op.width / 2.0, ("open", op.id, lo, c - op.width / 2.0, nv)))
                ends.append((c + op.width / 2.0, ("open", op.id, hi, c + op.width / 2.0, nv)))
        if not ends:
            continue
        ends.sort(key=lambda e: e[0])
        across = []
        reach = 0.0
        for o in walls:
            if o.phase == "demolished" or o.curtain or not parallel(o.dir, n, 1e-3):
                continue
            lo, hi = o.span(n)
            if not (lo - g["w"] / 2.0 - 1.0 / 12.0 <= m <= hi + g["w"] / 2.0 + 1.0 / 12.0):
                continue
            across.append(o)
            reach += (hi - m) - (m - lo)            # > 0: the walls across reach toward +n
        # bays: the stretches of the line between walls across it; each bay's ends and openings get their own
        # string, from the wall across behind them to the wall across beyond (a string never runs through a wall)
        walls_across = []
        for o in across:
            lo_name, lo_pos = o.facing(u, -1, "finish")     # its face looking toward -u
            hi_name, hi_pos = o.facing(u, 1, "finish")      # ... toward +u
            walls_across.append((lo_pos, hi_pos, ("wall", o.id, lo_name), ("wall", o.id, hi_name)))
        bays = {}
        for e in ends:
            before = after = None
            for lo_pos, hi_pos, lo_ref, hi_ref in walls_across:
                if hi_pos < e[0] - tol and (before is None or hi_pos > before[0]):
                    before = (hi_pos, hi_ref)
                if lo_pos > e[0] + tol and (after is None or lo_pos < after[0]):
                    after = (lo_pos, lo_ref)
            key = (round(before[0], 4) if before else None, round(after[0], 4) if after else None)
            bays.setdefault(key, [before, after, []])[2].append(e)
        side = 1.0 if reach >= 0 else -1.0
        line = m + side * (g["w"] / 2.0 + off_ft)
        if bounds is not None:
            lo_n, hi_n = _t_range(bounds, n)
            if not (lo_n < line < hi_n):
                line = m - side * (g["w"] / 2.0 + off_ft)
                if not (lo_n < line < hi_n):
                    continue
        for key in sorted(bays, key=lambda k: min(e[0] for e in bays[k][2])):
            before, after, es = bays[key]
            row = ([before] if before else []) + sorted(es, key=lambda e: e[0]) + ([after] if after else [])
            clean = []
            for r in row:
                if clean and r[0] - clean[-1][0] < min_seg_ft:
                    continue                        # a sliver: the same line
                clean.append(r)
            if len(clean) < 2:
                continue
            # curtain walls and storefronts: the total opening only (decided 2026-12-11), no mullion grid strings
            # and no bay count; the shop drawings set out the mullions
            dims.append(Dim(rule_key, [r[1] for r in clean], at(clean[0][0], u, line, n), at(clean[-1][0], u, line, n)))
    return dims


class CaseItem(object):
    """A casework piece for casework_dims: id, family X axis bx (its run; Left / Right planes across it), family
    Y axis by, and its extent along each: span = {"x": (lo, hi) along canon(bx), "y": (lo, hi) along canon(by)}."""

    def __init__(self, cid, bx, by, span):
        self.id = cid
        self.bx = unit(bx)
        self.by = unit(by)
        self.span = span


def _across_faces(walls, u, n_lo, n_hi, tol):
    """Faces of the walls across a line along u (walls running along n = normal(u)) that cover n_lo..n_hi:
    [(face position along u looking toward -u, ref), (... toward +u, ref)] per wall."""
    out = []
    for o in walls:
        if o.phase == "demolished" or getattr(o, "curtain", False) or not parallel(o.dir, normal(u), 1e-3):
            continue
        lo, hi = o.span(canon(normal(u)))
        if lo - tol > n_lo or hi + tol < n_hi:
            continue
        lo_name, lo_pos = o.facing(u, -1, "finish")
        hi_name, hi_pos = o.facing(u, 1, "finish")
        out.append((lo_pos, ("wall", o.id, lo_name), hi_pos, ("wall", o.id, hi_name)))
    return out


def _case_clusters(items, touch=1.0 / 48.0):
    """Casework pieces that touch or overlap (base cabinets in a row, the countertop on them) as one unit:
    [{"u", "n", "span": {"x": (lo, hi), "y": (lo, hi)}, "ref": {("x" / "y", 0 / 1): ref}}], u = canon(bx) of its
    pieces (pieces turned 90 degrees to it start their own unit)."""
    def ekey(it, axis, at_hi):
        if axis == "x":
            lo_k, hi_k = ("L", "R") if dot(it.bx, canon(it.bx)) >= 0 else ("R", "L")
        else:
            lo_k, hi_k = ("B", "F") if dot(it.by, canon(it.by)) >= 0 else ("F", "B")
        return hi_k if at_hi else lo_k

    units = []
    for it in items:
        u, n = canon(it.bx), canon(it.by)
        units.append({"u": u, "n": n, "span": dict(it.span), "ref": dict(
            ((ax, k), ("cedge", it.id, ekey(it, ax, k == 1), it.span[ax][k], (u if ax == "x" else n)))
            for ax in ("x", "y") for k in (0, 1))})
    merged = True
    while merged:
        merged = False
        for i in range(len(units)):
            for j in range(i + 1, len(units)):
                a, b = units[i], units[j]
                if not (parallel(a["u"], b["u"], 1e-3) and dot(a["u"], b["u"]) > 0):
                    continue
                if any(a["span"][ax][0] > b["span"][ax][1] + touch or b["span"][ax][0] > a["span"][ax][1] + touch
                       for ax in ("x", "y")):
                    continue
                for ax in ("x", "y"):
                    if b["span"][ax][0] < a["span"][ax][0]:
                        a["ref"][(ax, 0)] = b["ref"][(ax, 0)]
                    if b["span"][ax][1] > a["span"][ax][1]:
                        a["ref"][(ax, 1)] = b["ref"][(ax, 1)]
                    a["span"][ax] = (min(a["span"][ax][0], b["span"][ax][0]), max(a["span"][ax][1], b["span"][ax][1]))
                units.pop(j)
                merged = True
                break
            if merged:
                break
    return units


def casework_dims(items, walls, rule_key, bounds=None, tol=1.0 / 256.0, off_ft=1.0, back_ft=1.0,
                  min_seg_ft=1.0 / 24.0, far_ft=6.0):
    """Casework to the nearest wall faces (lean). Touching pieces count as one unit (_case_clusters). Units backed
    by the same wall (within back_ft) share one string along their fronts - the face of the wall across behind
    the first, each unit's two ends, the wall across beyond (where they stop short of walls, and how long they
    are; a wall across more than far_ft beyond the far end is left off when the near one locates the run) - and
    one string from the wall face to the front edge (once per depth). A free-standing unit gets, along
    each axis, a string from the nearest wall face across that axis to its near and far edges. Joints between
    pieces are not dimensioned. Returns dims; refs ("cedge", id, "L" / "R" / "F" / "B", position, axis)."""
    dims = []
    backed, free = {}, []
    def swapped(c):         # the same unit with its axes swapped (backed along its family's X axis)
        return {"u": c["n"], "n": c["u"], "span": {"x": c["span"]["y"], "y": c["span"]["x"]},
                "ref": dict(((("y" if ax == "x" else "x"), k), r) for (ax, k), r in c["ref"].items())}

    def find_back(c):
        u, n = c["u"], c["n"]
        ulo, uhi = c["span"]["x"]
        nlo, nhi = c["span"]["y"]
        back = None
        for o in walls:
            if o.phase == "demolished" or getattr(o, "curtain", False) or not parallel(o.dir, u, 1e-3):
                continue
            lo, hi = o.span(u)
            if hi < ulo + tol or lo > uhi - tol:
                continue                                    # not behind this unit
            name, pos = o.facing(n, 1, "finish")            # a wall below (-n), its face looking toward +n
            if nlo - back_ft <= pos <= nlo + tol and (back is None or abs(pos - nlo) < back[4]):
                back = (1.0, pos, ("wall", o.id, name), o.id, abs(pos - nlo))
            name, pos = o.facing(n, -1, "finish")
            if nhi - tol <= pos <= nhi + back_ft and (back is None or abs(pos - nhi) < back[4]):
                back = (-1.0, pos, ("wall", o.id, name), o.id, abs(pos - nhi))
        return back

    for c in _case_clusters(items):
        back = find_back(c)
        c2 = swapped(c)
        back2 = find_back(c2)
        if back2 is not None and (back is None or (c2["span"]["x"][1] - c2["span"]["x"][0]) >
                                  (c["span"]["x"][1] - c["span"]["x"][0])):
            c, back = c2, back2         # in a corner: along its longer side
        if back is None:
            free.append(c)
            continue
        u = c["u"]
        key = (round(u[0], 3), round(u[1], 3), back[3], back[0])
        backed.setdefault(key, []).append((c, back))

    def inside(line, n):
        if bounds is None:
            return True
        lo_n, hi_n = _t_range(bounds, n)
        return lo_n < line < hi_n

    def add(row, u, n, line):
        clean = []
        for r in sorted(row, key=lambda r: r[0]):
            if clean and r[0] - clean[-1][0] < min_seg_ft:
                continue
            clean.append(r)
        if len(clean) >= 2:
            dims.append(Dim(rule_key, [r[1] for r in clean], at(clean[0][0], u, line, n), at(clean[-1][0], u, line, n)))

    for key, units in backed.items():
        units.sort(key=lambda p: p[0]["span"]["x"][0])
        u, n = units[0][0]["u"], units[0][0]["n"]
        sgn, wall_pos, wall_ref = units[0][1][0], units[0][1][1], units[0][1][2]
        ulo = min(c["span"]["x"][0] for c, _b in units)
        uhi = max(c["span"]["x"][1] for c, _b in units)
        fronts = [(c["span"]["y"][1] if sgn > 0 else c["span"]["y"][0], c) for c, _b in units]
        front = max(f for f, _c in fronts) if sgn > 0 else min(f for f, _c in fronts)
        row = []
        for c, _b in units:
            row += [(c["span"]["x"][0], c["ref"][("x", 0)]), (c["span"]["x"][1], c["ref"][("x", 1)])]
        n_lo, n_hi = sorted((wall_pos, front))
        before = after = None
        for lo_pos, lo_ref, hi_pos, hi_ref in _across_faces(walls, u, n_lo, n_hi, back_ft):
            if hi_pos <= ulo + tol and (before is None or hi_pos > before[0]):
                before = (hi_pos, hi_ref)
            if lo_pos >= uhi - tol and (after is None or lo_pos < after[0]):
                after = (lo_pos, lo_ref)
        if before is not None and after is not None:
            # lean: the nearer wall across locates the run; the farther one only when it is close too
            far = max((ulo - before[0], "b"), (after[0] - uhi, "a"))
            if far[0] > far_ft:
                if far[1] == "b":
                    before = None
                else:
                    after = None
        line = front + sgn * off_ft
        wall_to_wall = (len(units) == 1 and before is not None and ulo - before[0] < min_seg_ft and
                        after is not None and after[0] - uhi < min_seg_ft)
        if inside(line, n) and not wall_to_wall:
            add(row + [r for r in (before, after) if r is not None], u, n, line)
        # depth: the wall face behind to the front edge, once per depth, near the unit's first end
        seen = set()
        for f, c in fronts:
            if round(f, 3) in seen:
                continue
            seen.add(round(f, 3))
            t = c["span"]["x"][0] + min(1.5, (c["span"]["x"][1] - c["span"]["x"][0]) / 2.0)
            add([(wall_pos, wall_ref), (f, c["ref"][("y", 1 if sgn > 0 else 0)])], n, u, t)
    for c in free:
        for axis, other in (("x", "y"), ("y", "x")):
            u = c["u"] if axis == "x" else c["n"]
            n = c["n"] if axis == "x" else c["u"]
            lo, hi = c["span"][axis]
            olo, ohi = c["span"][other]
            best = None
            for lo_pos, lo_ref, hi_pos, hi_ref in _across_faces(walls, u, olo, ohi, 0.0):
                if hi_pos <= lo + tol and (best is None or lo - hi_pos < best[0]):
                    best = (lo - hi_pos, (hi_pos, hi_ref))
                if lo_pos >= hi - tol and (best is None or lo_pos - hi < best[0]):
                    best = (lo_pos - hi, (lo_pos, lo_ref))
            if best is None:
                continue
            row = [best[1], (lo, c["ref"][(axis, 0)]), (hi, c["ref"][(axis, 1)])]
            # the string beside the unit, on the side with more room before a wall
            room = {1: None, -1: None}
            for o in walls:
                if o.phase == "demolished" or not parallel(o.dir, u, 1e-3):
                    continue
                a0, a1 = o.span(u)
                if a1 < lo or a0 > hi:
                    continue
                _nm, fpos = o.facing(n, -1, "finish")
                if fpos >= ohi - tol and (room[1] is None or fpos - ohi < room[1]):
                    room[1] = fpos - ohi
                _nm, fpos = o.facing(n, 1, "finish")
                if fpos <= olo + tol and (room[-1] is None or olo - fpos < room[-1]):
                    room[-1] = olo - fpos
            sides = sorted((1, -1), key=lambda k: -(room[k] if room[k] is not None else 1e9))
            for k in sides:
                line = ohi + off_ft if k > 0 else olo - off_ft
                if inside(line, n) and (room[k] is None or room[k] > off_ft):
                    break
            else:
                line = ohi + off_ft if sides[0] > 0 else olo - off_ft
            add(row, u, n, line)
    return dims


class TileFloor(object):
    """A floor finish with a model (tile) pattern, for tile_dims. grids: [(u, p0, s, a, g)] - pattern lines across
    u (unit vector): the origin line at p0 along u, spacing s; line i steps from it (i * s along u) is pattern
    reference index k = 2 * j + g, j = 0 for i = 0, else 2|i| when the step's sign is a, 2|i| + 1 when not.
    edges: [(u, pos, key, lo, hi)] its edge faces across u (normal along u) at pos, spanning lo..hi along
    canon(normal(u)); key names the face's reference. span: {u: (lo, hi)} per grid / edge axis."""

    def __init__(self, fid, grids, edges, name=u""):
        self.id = fid
        self.grids = grids
        self.edges = edges
        self.name = name

    def extent(self, u):
        vals = [e[1] for e in self.edges if parallel(e[0], u, 1e-3)]
        return (min(vals), max(vals)) if vals else None

    def line_index(self, grid, i):
        _u, _p0, _s, a, g = grid
        if i == 0:
            return g
        j = 2 * abs(i) if (1 if i > 0 else -1) == a else 2 * abs(i) + 1
        return 2 * j + g


def _wall_faces_across(walls, u, n_lo, n_hi, tol):
    """Faces of walls running along normal(u) overlapping n_lo..n_hi: [(pos along u, ref, +1 / -1 = facing)] and
    the walls' bodies [(lo, hi) along u]."""
    faces, bodies = [], []
    n = canon(normal(u))
    for o in walls:
        if o.phase == "demolished" or getattr(o, "curtain", False) or not parallel(o.dir, n, 1e-3):
            continue
        lo, hi = o.span(n)
        if hi < n_lo + tol or lo > n_hi - tol:
            continue
        lo_name, lo_pos = o.facing(u, -1, "finish")
        hi_name, hi_pos = o.facing(u, 1, "finish")
        faces.append((lo_pos, ("wall", o.id, lo_name), -1))
        faces.append((hi_pos, ("wall", o.id, hi_name), 1))
        bodies.append((min(lo_pos, hi_pos), max(lo_pos, hi_pos)))
    return faces, bodies


def tile_setout(f, grid, walls, tol=1.0 / 256.0, min_seg_ft=1.0 / 24.0):
    """Where a tile grid is set out from: the nearest finish wall face at the floor's / ceiling's edge looking into
    it, and the first full joint off it. -> (wall face pos, its ref, +1 / -1 = into the finish along u, joint
    index i, joint pos) along the grid's u, or None."""
    u, p0, s, a, g = grid
    n = canon(normal(u))
    ext, ext_n = f.extent(u), f.extent(n)
    if ext is None or ext_n is None or s <= 1.0 / 96.0:
        return None
    faces, _bodies = _wall_faces_across(walls, u, ext_n[0], ext_n[1], tol)
    best = None             # the wall face at the edge, looking into the finish
    for pos, ref, facing in faces:
        if facing > 0 and abs(pos - ext[0]) <= 0.75 and (best is None or abs(pos - ext[0]) < best[0]):
            best = (abs(pos - ext[0]), pos, ref, 1)
        if facing < 0 and abs(pos - ext[1]) <= 0.75 and (best is None or abs(pos - ext[1]) < best[0]):
            best = (abs(pos - ext[1]), pos, ref, -1)
    if best is None:
        return None
    _d, w, wref, into = best
    if into > 0:
        i = int(math.ceil((w + min_seg_ft - p0) / s))
    else:
        i = int(math.floor((w - min_seg_ft - p0) / s))
    p = p0 + i * s
    if not (ext[0] - tol <= p <= ext[1] + tol):
        return None
    return w, wref, into, i, p


LINE_FIXTURE_WORDS = (u"LINEAR", u"SLOT", u"STRIP", u"PENDANT", u"CONTINUOUS")


def fixture_on_line(name):
    """Does a light of this name sit on a ceiling grid line (linear, slot, strip, pendant) rather than in the
    centre of a tile (lay-in troffers, downlights, recessed cans)?"""
    up = (name or u"").upper()
    return any(w in up for w in LINE_FIXTURE_WORDS)


def tile_counts(ceilings, walls, lights, tol=1.0 / 256.0, near_ft=1.0 / 12.0):
    """Reflected ceiling plans (decided 2026-12-11): a light in a gridded ceiling is located by counting tiles,
    as text, not by a dimension string. lights: [(id, (x, y), name)]. Per ceiling and grid direction, the lights
    in one row (the same tile row across u) are counted from the first full joint off the set-out wall face, then
    from each to the next: "n TILES" between them. A light sits in a tile's centre, or on a grid line by its type
    (fixture_on_line); one that does neither within near_ft is reported.
    Returns (notes [(text, (x, y))], counted light ids, off [(id, why)])."""
    notes, counted, off = [], set(), []
    seen_off = set()
    for f in ceilings:
        ext_all = {}
        for grid in f.grids:
            u = grid[0]
            ext_all[u] = (f.extent(u), f.extent(canon(normal(u))))
        inside = []
        for lid, pt, name in lights:
            ok = True
            for grid in f.grids:
                u = grid[0]
                e, en = ext_all[u]
                if e is None or en is None or not (e[0] - tol <= dot(pt, u) <= e[1] + tol) or \
                        not (en[0] - tol <= dot(pt, canon(normal(u))) <= en[1] + tol):
                    ok = False
            if ok and f.grids:
                inside.append((lid, pt, name))
        for grid in f.grids:        # first: the lights off the grid either way (left to a dimension, not counted)
            u, p0, s, _a, _g = grid
            for lid, pt, name in inside:
                k = (dot(pt, u) - p0) / s
                frac = k - math.floor(k)
                want_line = fixture_on_line(name)
                miss = min(frac, 1.0 - frac) * s if want_line else abs(frac - 0.5) * s
                if miss > near_ft and lid not in seen_off:
                    seen_off.add(lid)
                    off.append((lid, u"not on a grid line" if want_line else u"not centred in a tile"))
        inside = [x for x in inside if x[0] not in seen_off]
        for grid in f.grids:
            u, p0, s, _a, _g = grid
            n = canon(normal(u))
            so = tile_setout(f, grid, walls, tol)
            if so is None:
                continue
            _w, _wref, into, i0, pj = so
            rows = {}
            for lid, pt, name in inside:
                rows.setdefault(int(math.floor((dot(pt, n) + 1e-9) / s + 0.5)), []).append((dot(pt, u), lid, pt, name))
            for _r, row in rows.items():
                row.sort(key=lambda x: x[0] * into)
                # from the first full joint (a grid line): the full tiles before the light's tile (or line); then
                # light to light, centre to centre
                prev_pos, prev_idx, first = pj, round((pj - p0) / s), True
                for pos, lid, pt, name in row:
                    idx = (pos - p0) / s
                    here = round(idx) if fixture_on_line(name) else math.floor(idx) + 0.5
                    cnt = abs(here - prev_idx) - (0.5 if first and not fixture_on_line(name) else 0.0)
                    first = False
                    if cnt >= 0.5:
                        text = u"{0} {1}".format(_count_text(cnt), u"TILE" if abs(cnt - 1.0) < 1e-6 else u"TILES")
                        mid = (prev_pos + pos) / 2.0
                        notes.append((text, at(dot(pt, n) + s * 0.25, n, mid, u)))
                    prev_pos, prev_idx = pos, here
                    counted.add(lid)
    return notes, sorted(counted), off


def _count_text(c):
    """1, 2 1/2 ..."""
    whole = int(math.floor(c + 1e-9))
    return u"{0} 1/2".format(whole) if abs(c - whole - 0.5) < 1e-6 else u"{0}".format(whole)


def tile_dims(floors, walls, rule_key, bounds=None, tol=1.0 / 256.0, off_ft=1.0, min_seg_ft=1.0 / 24.0,
              at_wall_ft=0.25):
    """Finish plans: tile floors set out from the walls (lean). Per floor and pattern direction, one string from
    the wall face at the floor's edge to the first full joint off it (where the tile grid falls: the cut at the
    wall); per floor edge that is not under a wall (a transition to another finish), one string from the nearest
    wall face across to it (an edge within at_wall_ft of a wall is at the wall). Returns dims; refs ("tile", floor id, pattern index) and ("fedge", floor id, key)."""
    dims, seen = [], []

    def inside(line, n):
        if bounds is None:
            return True
        lo_n, hi_n = _t_range(bounds, n)
        return lo_n < line < hi_n

    for f in floors:
        for grid in f.grids:
            u, p0, s, a, g = grid
            n = canon(normal(u))
            ext, ext_n = f.extent(u), f.extent(n)
            if ext is None or ext_n is None or s <= 1.0 / 96.0:
                continue
            so = tile_setout(f, grid, walls, tol, min_seg_ft)
            if so is None:
                continue
            w, wref, into, i, p = so
            line = ext_n[0] + min(2.0 * off_ft, (ext_n[1] - ext_n[0]) / 2.0)
            if not inside(line, n):
                continue
            row = sorted([(w, wref), (p, ("tile", f.id, f.line_index(grid, i), p, (u[0], u[1])))], key=lambda r: r[0])
            dims.append(Dim(rule_key, [r[1] for r in row], at(row[0][0], u, line, n), at(row[1][0], u, line, n)))
        # edges not under a wall: transitions (one string where two floors meet)
        for u, pos, key, lo, hi in f.edges:
            n = canon(normal(u))
            faces, bodies = _wall_faces_across(walls, u, lo, hi, tol)
            if any(b0 - at_wall_ft <= pos <= b1 + at_wall_ft for b0, b1 in bodies):
                continue                    # under a wall or at its face
            if any(parallel(su, u, 1e-3) and abs(sp - pos) < min_seg_ft and slo < hi - tol and lo < shi - tol
                   for su, sp, slo, shi in seen):
                continue
            seen.append((u, pos, lo, hi))
            near = None
            for fpos, ref, _facing in faces:
                if near is None or abs(fpos - pos) < abs(near[0] - pos):
                    near = (fpos, ref)
            if near is None or abs(near[0] - pos) < min_seg_ft:
                continue
            line = (lo + hi) / 2.0
            row = sorted([near, (pos, ("fedge", f.id, key))], key=lambda r: r[0])
            dims.append(Dim(rule_key, [r[1] for r in row], at(row[0][0], u, line, n), at(row[1][0], u, line, n)))
    return dims


class RoomInfo(object):
    """A room for CLEAR dimensions: id, a point inside it, its boundary segments [(wall id, p0, p1)]."""

    def __init__(self, rid, pt, segs, name=u"", clear=False):
        self.id = rid
        self.pt = pt
        self.segs = segs
        self.name = name
        self.clear = clear


def clear_dims(rooms, walls, rule_key, note, offset_ft=0.0, narrow_ratio=2.0, tol=1.0 / 256.0):
    """Finish face to finish face across each CLEAR room, through its room point (moved offset_ft along the
    wall so the room tag keeps its spot when it can). Both directions for a room, only the narrow one when the
    room is at least narrow_ratio times longer than wide (corridors)."""
    by_id = dict((w.id, w) for w in walls)
    dims = []
    for rm in rooms:
        if not rm.clear:
            continue
        found = []
        groups = []
        for wid, p0, p1 in rm.segs:
            w = by_id.get(wid)
            if w is None:
                continue
            d = canon((p1[0] - p0[0], p1[1] - p0[1]))
            for g in groups:
                if parallel(g[0], d, 1e-3):
                    g[1].append((w, p0, p1))
                    break
            else:
                groups.append((d, [(w, p0, p1)]))
        for u, segs in groups:
            n = canon(normal(u))
            pn, pt = dot(rm.pt, n), dot(rm.pt, u)
            lo = hi = None
            for t in (pt + offset_ft, pt):
                lo = hi = None
                for w, p0, p1 in segs:
                    s0, s1 = sorted((dot(p0, u), dot(p1, u)))
                    if not (s0 + tol < t < s1 - tol):
                        continue
                    sn = dot(p0, n)
                    if sn < pn and (lo is None or sn > lo[0]):
                        lo = (sn, w)
                    elif sn > pn and (hi is None or sn < hi[0]):
                        hi = (sn, w)
                if lo and hi:
                    break
            if not (lo and hi):
                continue
            na, pa = lo[1].facing(n, 1, "finish")
            nb, pb = hi[1].facing(n, -1, "finish")
            if pb - pa <= tol:
                continue
            dm = Dim(rule_key, [("wall", lo[1].id, na), ("wall", hi[1].id, nb)],
                     at(pa, n, t, u), at(pb, n, t, u), note=note)
            found.append((pb - pa, dm))
        if len(found) == 2:
            found.sort(key=lambda r: r[0])
            if found[1][0] >= narrow_ratio * found[0][0]:
                found = found[:1]
        dims += [dm for _, dm in found]
    return dims


# ---------------------------------------------------------------------------
# Keeping inside the title block
# ---------------------------------------------------------------------------
def support(rect, o):
    """Farthest reach of an axis-aligned rect ((x0, y0), (x1, y1)) in direction o."""
    (x0, y0), (x1, y1) = rect
    return max(dot(c, o) for c in ((x0, y0), (x1, y0), (x0, y1), (x1, y1)))


def fit_factor(outline, dims, rect, extra_ft):
    """Scale for the string spacing so every side's stack ends inside rect. outline: {okey(o): base} from
    exterior(); dims: the planned strings (exterior + grid); extra_ft: what sits past the outermost string
    (grid clearance + bubble). Returns (k, sides that need it). k = 1 when everything fits."""
    k, tight = 1.0, []
    for key, base in outline.items():
        o = key
        allowed = support(rect, o) - extra_ft
        out = None
        for d in dims:
            if not parallel(canon((d.b[0] - d.a[0], d.b[1] - d.a[1])), normal(o), 1e-3):
                continue
            v = dot(d.a, o)
            if v > base and (out is None or v > out):
                out = v
        if out is None or out <= allowed:
            continue
        tight.append(key)
        room = allowed - base
        k = min(k, max(room, 0.0) / (out - base))
    return k, tight


def outside(rect, dims):
    """Dims with an end outside rect (after fitting): these would bleed past the title block."""
    (x0, y0), (x1, y1) = rect
    bad = []
    for d in dims:
        for p in (d.a, d.b):
            if not (x0 - 1e-6 <= p[0] <= x1 + 1e-6 and y0 - 1e-6 <= p[1] <= y1 + 1e-6):
                bad.append(d)
                break
    return bad


# ---------------------------------------------------------------------------
# Clearing the path: annotations scoot over out of the dimension strings
# ---------------------------------------------------------------------------
class Box(object):
    """An annotation's extent in plan: id and axis-aligned box ((x0, y0), (x1, y1))."""

    def __init__(self, bid, lo, hi, kind=u""):
        self.id = bid
        self.lo = lo
        self.hi = hi
        self.kind = kind


def band(d, half_ft, end_ft=0.0):
    """The strip a dimension string's line and text occupy: (origin, u, v, u0, u1, v0, v1, out) in its own
    axes; out is the string's outward direction or None."""
    u = unit((d.b[0] - d.a[0], d.b[1] - d.a[1]))
    v = normal(u)
    u1 = dot((d.b[0] - d.a[0], d.b[1] - d.a[1]), u)
    return (d.a, u, v, -end_ft, u1 + end_ft, -half_ft, half_ft, getattr(d, "out", None))


def _local(box, b, shift=(0.0, 0.0)):
    o, u, v = b[0], b[1], b[2]
    xs, ys = [], []
    for c in ((box.lo[0], box.lo[1]), (box.hi[0], box.lo[1]), (box.lo[0], box.hi[1]), (box.hi[0], box.hi[1])):
        p = (c[0] + shift[0] - o[0], c[1] + shift[1] - o[1])
        xs.append(dot(p, u))
        ys.append(dot(p, v))
    return min(xs), max(xs), min(ys), max(ys)


def _hits(box, b, shift=(0.0, 0.0)):
    x0, x1, y0, y1 = _local(box, b, shift)
    return x1 > b[3] and x0 < b[4] and y1 > b[5] and y0 < b[6]


def _walk(bx, bands, dirv, margin_ft, tries):
    """Step bx along dirv over every band it meets; the total shift, or None if it never clears."""
    shift = (0.0, 0.0)
    for _ in range(tries):
        hit = [b for b in bands if _hits(bx, b, shift)]
        if not hit:
            return shift
        b = hit[0]
        x0, x1, y0, y1 = _local(bx, b, shift)
        along = dot(dirv, b[2])
        if abs(along) < 1e-6:       # string runs the same way as the move: no way across it this way
            return None
        step = ((b[6] - y0) if along > 0 else (y1 - b[5])) + margin_ft
        step = step / abs(along)
        shift = (shift[0] + dirv[0] * step, shift[1] + dirv[1] * step)
    return None if [b for b in bands if _hits(bx, b, shift)] else shift


def _inside(bx, shift, limit):
    if limit is None:
        return True
    (x0, y0), (x1, y1) = limit
    return (bx.lo[0] + shift[0] >= x0 and bx.lo[1] + shift[1] >= y0 and
            bx.hi[0] + shift[0] <= x1 and bx.hi[1] + shift[1] <= y1)


def clear_path(boxes, bands, margin_ft, tries=8, limit=None):
    """Move annotations out of the dimension strings' bands, straight across the first string they sit on.
    The way across is walked over every string in the path, so a tag never bounces between stacked strings.
    A string with an outward direction (exterior and grid strings) sends the tag outward, away from the
    building, unless that lands it past `limit` (the title block); otherwise the shorter trip wins.
    Returns ({box id: (dx, dy)}, [box ids that could not be cleared])."""
    moves, stuck = {}, []
    n_str = len(bands)          # the strings; bands added after them are tags already moved
    for bx in boxes:
        hit = [b for b in bands[:n_str] if _hits(bx, b)]   # only a tag on a string moves
        if not hit:
            continue
        v = hit[0][2]
        out = hit[0][7] if len(hit[0]) > 7 else None
        ways = [v, (-v[0], -v[1])]
        tried = []
        for dirv in ways:
            sh = _walk(bx, bands, dirv, margin_ft, tries)
            if sh is not None:
                tried.append((dirv, sh))
        best = None
        if out is not None:
            for dirv, sh in tried:
                if dot(dirv, out) > 0 and _inside(bx, sh, limit):
                    best = sh
        if best is None:
            fits = [sh for _, sh in tried if _inside(bx, sh, limit)] or [sh for _, sh in tried]
            if fits:
                best = min(fits, key=lambda sh: math.hypot(*sh))
        if best is None:
            stuck.append(bx.id)
        else:
            moves[bx.id] = best
            # where it lands is taken: later tags step over it too
            w, h = bx.hi[0] - bx.lo[0], bx.hi[1] - bx.lo[1]
            bands = bands + [((bx.lo[0] + best[0], bx.lo[1] + best[1]), (1.0, 0.0), (0.0, 1.0),
                              0.0, w, 0.0, h, None)]
    return moves, stuck


# ---------------------------------------------------------------------------
# A string picked by hand (the window's Add string): the elements in the order clicked


class PickItem(object):
    """An element picked for a hand string: centre and family axes."""

    def __init__(self, eid, pt, bx=(1.0, 0.0), by=(0.0, 1.0)):
        self.id = eid
        self.pt = pt
        self.bx = unit(bx)
        self.by = unit(by)


def pick_string(picks, walls, grids, items, gap_ft, others=(), rule_key="hand", tol=1.0 / 256.0):
    """One Dim through the picked elements: picks [(kind, id)] with kind "wall", "grid" or "item"; walls
    {id: PWall}, grids {id: GridLine}, items {id: PickItem}. The string measures across the walls and grids
    (their faces / lines) and the items' centres; a wall is measured at its core face toward the rest of the
    string. Its line crosses the picks where their runs overlap (else through their middle), moved off any
    parallel string in `others` [(a, b)] closer than gap_ft. Returns (Dim, None) or (None, why not)."""
    rows = []
    for k, i in picks:
        if k == "wall" and i in walls:
            rows.append(("wall", walls[i]))
        elif k == "grid" and i in grids:
            rows.append(("grid", grids[i]))
        elif k == "item" and i in items:
            rows.append(("item", items[i]))
    if len(rows) < 2:
        return None, u"Pick two or more walls, grids, fixtures or doors."
    # the direction measured (n): across the first wall or grid, else from the first item toward the last
    n = None
    for k, o in rows:
        if k in ("wall", "grid"):
            d = o.dir if k == "wall" else o.dir
            n = canon(normal(d))
            break
    if n is None:
        a, b = rows[0][1].pt, rows[-1][1].pt
        v = (b[0] - a[0], b[1] - a[1])
        if math.hypot(v[0], v[1]) < tol:
            return None, u"The picked items are in one spot."
        it = rows[0][1]
        n = canon(it.bx if abs(dot(v, it.bx)) >= abs(dot(v, it.by)) else it.by)
    u = (-n[1], n[0])
    for k, o in rows:
        if k in ("wall", "grid") and not parallel(o.dir, u, 1e-3):
            return None, u"A picked wall or grid is at an angle to the others: pick parallel ones."
    # each pick's position along n, its reference, and its run along u (for the line's place)
    mids = []
    for k, o in rows:
        if k == "wall":
            mids.append(o.face_n("core_ext", n))
        elif k == "grid":
            mids.append(dot(o.p0, n))
        else:
            mids.append(dot(o.pt, n))
    pts, runs = [], []
    for idx, (k, o) in enumerate(rows):
        rest = [m for j, m in enumerate(mids) if j != idx]
        mean = sum(rest) / float(len(rest))
        if k == "wall":
            name, pos = o.facing(n, 1 if mean > mids[idx] else -1)
            ref = ("wall", o.id, name)
            runs.append(o.span(u))
        elif k == "grid":
            pos, ref = dot(o.p0, n), ("grid", o.id)
            runs.append(tuple(sorted((dot(o.p0, u), dot(o.p1, u)))))
        else:
            pos = dot(o.pt, n)
            if parallel(o.bx, n, 1e-3):
                ref = ("item", o.id, "LR")
            elif parallel(o.by, n, 1e-3):
                ref = ("item", o.id, "FB")
            else:
                return None, u"A picked item is turned at an angle to the string."
            t = dot(o.pt, u)
            runs.append((t, t))
        pts.append((pos, ref))
    row = {}
    for pos, ref in sorted(pts, key=lambda p: p[0]):
        row.setdefault(round(pos / tol), (pos, ref))     # two picks in line measure once
    row = sorted(row.values(), key=lambda p: p[0])
    if len(row) < 2:
        return None, u"The picks are all in line: nothing to measure between them."
    lo, hi = max(r[0] for r in runs), min(r[1] for r in runs)
    t0 = (lo + hi) / 2.0 if hi >= lo - tol else sum((r[0] + r[1]) / 2.0 for r in runs) / len(runs)
    # off any parallel string over the same stretch closer than the gap
    a_n, b_n = row[0][0], row[-1][0]
    near = []
    for a, b in others:
        v = (b[0] - a[0], b[1] - a[1])
        if math.hypot(v[0], v[1]) < tol or not parallel(v, n, 1e-3):
            continue
        e = sorted((dot(a, n), dot(b, n)))
        if e[1] < a_n + tol or b_n < e[0] + tol:
            continue
        near.append(dot(a, u))
    t = t0
    for k in range(0, 13):
        cand = t0 + gap_ft * ((k + 1) // 2) * (1 if k % 2 else -1)
        if all(abs(cand - p) >= gap_ft - tol for p in near):
            t = cand
            break
    d = Dim(rule_key, [r[1] for r in row], at(a_n, n, t, u), at(b_n, n, t, u))
    d.u, d.at_u = n, [r[0] for r in row]
    return d, None
