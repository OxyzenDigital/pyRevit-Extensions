# -*- coding: utf-8 -*-
"""Dimension coverage: is every item a plan type requires located, in every direction it needs?

No Revit imports. revit_io / check.py read the view into CItem / DimRec / GridLine objects; check() says, for each
item and each direction, what locates it:

    ("dim", None)      a dimension in this view references the item, measured along that direction
    ("grid", name)     its center (center items) or one of its edges (edge items) sits on a grid / level line
                       running across that direction
    ("view", name)     a dimension in an enlarged view of this plan that shows the item locates it
    None               nothing: missing

A dimension counts whoever placed it - the tool or a person - as long as one of its references is the item
(its center plane, an edge, a face) and it runs along the direction.
"""

from autodim import planner as PL


class CItem(object):
    """A required item: element id, the requirement row key, a point (center, or a point on a wall's line), the
    directions it must be located along, and a label for the report."""

    def __init__(self, eid, req, pt, dirs, label=u"", measure="center", edges=None):
        self.id = eid
        self.req = req
        self.pt = pt
        self.dirs = [PL.unit(d) for d in dirs]
        self.label = label
        self.measure = measure
        self.edges = edges      # edge items: [(lo, hi) along each of dirs] (from its bounding box), or None


class DimRec(object):
    """An existing linear dimension: the element ids it references and its direction. view / rect: for
    dimensions in another (enlarged) view, that view's name and its crop as a plan rect (None = whole view)."""

    def __init__(self, ids, u, view=None, rect=None):
        self.ids = frozenset(ids)
        self.u = PL.unit(u)
        self.view = view
        self.rect = rect


def _inside(pt, rect):
    if rect is None:
        return True
    (x0, y0), (x1, y1) = rect
    return x0 - 1e-6 <= pt[0] <= x1 + 1e-6 and y0 - 1e-6 <= pt[1] <= y1 + 1e-6


def _edges_along(item, u):
    """The item's (lo, hi) along u, from its edges, or None."""
    for d, e in zip(item.dirs, item.edges or []):
        if e is not None and PL.parallel(d, u, 1e-3):
            return e if PL.dot(d, u) > 0 else (-e[1], -e[0])
    return None


def located(item, u, dims, grids=(), others=(), tol=1.0 / 256.0, ang=1e-3, edge_tol=1.0 / 48.0):
    """What locates item along u (see the module notes), or None. edge_tol: how near a grid an edge must be
    (edges come from the bounding box, so looser than tol)."""
    for d in dims:
        if item.id in d.ids and PL.parallel(d.u, u, ang):
            return ("dim", None)
    u = PL.unit(u)
    for g in grids:
        n = PL.normal(g.dir)
        if not PL.parallel(n, u, ang):
            continue
        gp = PL.dot(g.p0, u)        # the grid line's position along u
        if item.measure == "center":
            if abs(PL.dot(item.pt, u) - gp) <= tol:
                return ("grid", g.name)
        else:
            e = _edges_along(item, u)
            if e is not None and min(abs(e[0] - gp), abs(e[1] - gp)) <= edge_tol:
                return ("grid", g.name)
    for d in others:
        if item.id in d.ids and PL.parallel(d.u, u, ang) and _inside(item.pt, d.rect):
            return ("view", d.view)
    return None


class Result(object):
    """One item's coverage: by = what locates it per direction (same order as item.dirs)."""

    def __init__(self, item, by):
        self.item = item
        self.by = by

    @property
    def missing(self):
        return [d for d, b in zip(self.item.dirs, self.by) if b is None]

    @property
    def status(self):
        n = len(self.missing)
        if n == 0:
            return "covered"
        return "missing" if n == len(self.item.dirs) else "partial"


def check(items, dims, grids=(), others=(), tol=1.0 / 256.0):
    return [Result(it, [located(it, u, dims, grids, others, tol) for u in it.dirs]) for it in items]


def summary(results, reqs):
    """{req key: (covered, partial, missing)} in requirement order, rows with no items left out."""
    out = []
    for r in reqs:
        rows = [x for x in results if x.item.req == r.key]
        if not rows:
            continue
        out.append((r, sum(1 for x in rows if x.status == "covered"), sum(1 for x in rows if x.status == "partial"),
                    sum(1 for x in rows if x.status == "missing")))
    return out


def direction_name(u):
    """E-W for a direction along x, N-S along y, else the angle."""
    import math
    u = PL.canon(u)
    if abs(u[1]) < 1e-3:
        return u"E-W"
    if abs(u[0]) < 1e-3:
        return u"N-S"
    return u"{0:.0f}°".format(math.degrees(math.atan2(u[1], u[0])))


def suggest(results, fams, rule, scale, p2m, min_gap_in, eitems=None):
    """Dimensions for the missing directions: center items center to the nearest grid (planner.to_grid), edge
    items edge to the nearest grid (planner.to_edge, eitems: {id: planner.EItem} with their edge references),
    only along the directions still missing. Returns (dims, item ids that got none)."""
    dims, none = [], []
    for res in results:
        miss = res.missing
        if not miss:
            continue
        it = res.item
        if it.measure == "edge" and eitems and it.id in eitems:
            got = PL.to_edge(fams, [eitems[it.id]], rule, scale, p2m, min_gap_in, only={it.id: miss})[0]
            if got:
                dims += got
            else:
                none.append(it.id)
            continue
        if it.measure != "center" or len(it.dirs) < 1:
            none.append(it.id)
            continue
        by = it.dirs[1] if len(it.dirs) > 1 else PL.normal(it.dirs[0])
        got = []
        for d in PL.to_grid(fams, [PL.Item(it.id, it.pt, it.dirs[0], by)], rule, scale, p2m, min_gap_in)[0]:
            u = (d.b[0] - d.a[0], d.b[1] - d.a[1])
            if any(PL.parallel(PL.unit(u), m, 1e-3) for m in miss):
                got.append(d)
        if got:
            dims += got
        else:
            none.append(it.id)
    return dims, none
