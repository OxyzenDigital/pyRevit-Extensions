# -*- coding: utf-8 -*-
"""Elevation / section strings, planned in the view's frame (x across, y up), writing nothing.

What an elevation dimensions (03_Engine.md section 16, phase 2):
  levels     a chain of the levels at the right of the view, and the overall height when there are three or more;
  openings   per door / window: the level below, its sill, its head (beside it); one per type and height, TYP.;
  heights    per mounted item (grab bars, accessories, fixtures, devices): level below to its bottom edge,
             one per type and height, TYP.;
  across     along the bottom: the grids and each opening's sides, and the grids overall when there are openings
             between them.
Every Dim carries u (its direction) and at_u (each reference's position along u), so the writer finds the
planes by position. Items: dicts {id, req, kind "opening" | "mount", box (x0, y0, x1, y1), type}.
"""
from autodim import planner as PL

TOL = 1.0 / 256.0


def _row(pts, tol=TOL):
    """[(position, ref)] sorted, coincident positions measured once (the first kept)."""
    out = []
    for p in sorted(pts, key=lambda r: r[0]):
        if not out or abs(p[0] - out[-1][0]) > tol:
            out.append(p)
    return out


def _dim(key, row, n, t, note=u""):
    """A Dim along n (unit (0, 1) or (1, 0)) through the row, its line at t across."""
    if n[1]:
        a, b = (t, row[0][0]), (t, row[-1][0])
    else:
        a, b = (row[0][0], t), (row[-1][0], t)
    d = PL.Dim(key, [r[1] for r in row], a, b, note=note)
    d.u, d.at_u = n, [r[0] for r in row]
    return d


def level_below(levels, y, tol=TOL):
    """The highest level at or below y, else the nearest."""
    below = [g for g in levels if g.p0[1] <= y + tol]
    if below:
        return max(below, key=lambda g: g.p0[1])
    return min(levels, key=lambda g: abs(g.p0[1] - y)) if levels else None


def plan(levels, grids, items, bounds, first_ft, gap_ft, tol=TOL):
    """levels: horizontal planner.GridLines; grids: vertical ones; bounds: (x0, y0, x1, y1) of what the view shows.
    Returns (dims, notes)."""
    dims, notes = [], []
    levels = sorted(levels, key=lambda g: g.p0[1])
    grids = sorted(grids, key=lambda g: g.p0[0])
    x0, y0, x1, y1 = bounds

    # levels at the right
    if len(levels) >= 2:
        row = _row([(g.p0[1], ("grid", g.id)) for g in levels], tol)
        if len(row) >= 2:
            dims.append(_dim("elev_levels", row, (0.0, 1.0), x1 + first_ft))
            if len(row) >= 3:
                dims.append(_dim("elev_overall", [row[0], row[-1]], (0.0, 1.0), x1 + first_ft + gap_ft))

    # heights: openings (sill and head) and mounted items (bottom), one per type and height
    if levels:
        seen = {}
        for it in sorted(items, key=lambda i: (i["box"][0], i["box"][1])):
            if it.get("typ"):
                continue                        # its type's height is already given, TYP.
            bx = it["box"]
            lv = level_below(levels, bx[1], tol)
            base = lv.p0[1]
            if it["kind"] == "opening":
                pts = [(bx[1], ("item", it["id"], "B")), (bx[3], ("item", it["id"], "T"))]
            else:
                pts = [(bx[1], ("item", it["id"], "B"))]
            sig = (it.get("type"), lv.id, tuple(round((p - base) / tol) for p, _r in pts))
            if sig in seen:
                seen[sig][1] += 1
                continue
            row = _row([(base, ("grid", lv.id))] + pts, tol)
            if len(row) < 2:
                continue                        # on the level: nothing to measure
            seen[sig] = [len(dims), 1]
            dims.append(_dim("elev_openings" if it["kind"] == "opening" else "elev_heights", row, (0.0, 1.0),
                             bx[2] + first_ft / 2.0))
        for k, n in seen.values():
            if n > 1:
                dims[k].note = u"TYP."

    # across the bottom: grids and opening sides
    ops = [it for it in items if it["kind"] == "opening"]
    pts = [(g.p0[0], ("grid", g.id)) for g in grids]
    for it in ops:
        pts += [(it["box"][0], ("item", it["id"], "E")), (it["box"][2], ("item", it["id"], "E"))]
    row = _row(pts, tol)
    if len(row) >= 2 and (grids or len(ops) >= 2):
        y = y0 - first_ft
        dims.append(_dim("elev_across", row, (1.0, 0.0), y))
        if ops and len(grids) >= 2:
            g = _row([(g.p0[0], ("grid", g.id)) for g in grids], tol)
            dims.append(_dim("elev_grids", [g[0], g[-1]], (1.0, 0.0), y - gap_ft))
    if not levels:
        notes.append(u"No levels in this view: heights left out.")
    return dims, notes
