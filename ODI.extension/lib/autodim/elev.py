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


def heights(levels, rows, first_ft, tol=TOL, labels=None):
    """Heights from the level below (decided 2026-12-11): ceilings (their jogs show as two heights), top of parapet
    and roof, shelves, clearance under lights, top of steel, beam bearing, equipment. rows: dicts {id, what, y (the
    edge's height), x (where the string stands), side "T" | "B", type}. One string per what, type, level and
    height: more of the same get TYP. Returns dims, the label below each (labels: what -> text)."""
    dims, seen = [], {}
    levels = sorted(levels, key=lambda g: g.p0[1])
    if not levels:
        return dims
    for r in sorted(rows, key=lambda r: (r["what"], r["x"], r["y"])):
        lv = level_below(levels, r["y"] - tol, tol)
        base = lv.p0[1]
        if abs(r["y"] - base) <= tol:
            continue
        sig = (r["what"], r.get("type"), lv.id, int(round((r["y"] - base) / tol)))
        if sig in seen:
            seen[sig][1] += 1
            continue
        row = _row([(base, ("grid", lv.id)), (r["y"], ("face", r["id"], r["side"], r["y"], (0.0, 1.0)))], tol)
        label = (labels or {}).get(r["what"], u"")
        seen[sig] = [len(dims), 1, label]
        dims.append(_dim("elev_" + r["what"], row, (0.0, 1.0), r["x"] + first_ft / 2.0, note=label))
    for k, n, label in seen.values():
        if n > 1:
            dims[k].note = (label + u" TYP.").strip()
    return dims


def reach_check(levels, shelves, lo_in, hi_in, tol=TOL):
    """Shelves and other reach items against the reach range: each one's top (y1) and bottom (y0) above the
    level below, in inches. shelves: dicts {id, y0, y1}. Returns [(id, why)] for those out of range."""
    out = []
    levels = sorted(levels, key=lambda g: g.p0[1])
    if not levels:
        return out
    for s in shelves:
        base = level_below(levels, s["y0"] - tol, tol).p0[1]
        top = (s["y1"] - base) * 12.0
        bot = (s["y0"] - base) * 12.0
        if top > hi_in + 1e-6:
            out.append((s["id"], u"top {0:.0f}\" above the floor: over the {1:.0f}\" reach".format(top, hi_in)))
        elif bot < lo_in - 1e-6 and top < lo_in - 1e-6:
            out.append((s["id"], u"{0:.0f}\" above the floor: under the {1:.0f}\" reach".format(top, lo_in)))
    return out


def wall_jogs(faces, y, max_jog_ft=2.0, tol=TOL):
    """Sections: walls cut by the section whose faces step - two faces looking the same way within max_jog_ft
    of each other, at different positions. faces: [(x, ref, facing +1 / -1)] across the view. Returns one Dim
    per jog along the bottom at y."""
    dims = []
    for sgn in (1, -1):
        fs = sorted([f for f in faces if f[2] == sgn], key=lambda f: f[0])
        for a, b in zip(fs, fs[1:]):
            if tol < b[0] - a[0] <= max_jog_ft:
                dims.append(_dim("elev_wall_jog", [(a[0], a[1]), (b[0], b[1])], (1.0, 0.0), y))
    return dims


def hand_string(picks, snap, off_ft, tol=TOL):
    """Add string in an elevation / section (decided 2026-12-11): the levels, grids, walls and items clicked, in
    the view's frame. A level picked makes it a height string (levels; an item's bottom, a wall's top); else a
    grid makes it a string across (grids; an item's or wall's left side); else the way the picks spread.
    picks: [(kind, id)]; snap: check.elevation_snapshot. Returns (dict for dim_from, None) or (None, why)."""
    grids = dict((g["id"], g) for g in snap.get("grids", []))
    boxes = dict((m["id"], m["box"]) for m in snap.get("marks", []) if m.get("box"))
    walls = {}
    for w in snap.get("walls", []):
        xs = [q[0] for q in w["poly"]]
        ys = [q[1] for q in w["poly"]]
        walls[w["id"]] = (min(xs), min(ys), max(xs), max(ys))

    def level(g):
        return abs(g["p1"][1] - g["p0"][1]) < abs(g["p1"][0] - g["p0"][0])
    kinds = [(k, i) for k, i in picks if (k == "grid" and i in grids) or (k == "item" and i in boxes) or
             (k == "wall" and i in walls)]
    if len(kinds) < 2:
        return None, u"pick two or more levels, grids, walls or items"
    if any(k == "grid" and level(grids[i]) for k, i in kinds):
        up = True
    elif any(k == "grid" for k, i in kinds):
        up = False
    else:
        cs = [boxes.get(i) or walls.get(i) for _k, i in kinds]
        up = (max(c[3] for c in cs) - min(c[1] for c in cs)) > (max(c[2] for c in cs) - min(c[0] for c in cs))
    pts, xs, ys = [], [], []
    for k, i in kinds:
        if k == "grid":
            g = grids[i]
            if level(g) != up:
                continue                        # a grid across a height string (or a level across) measures nothing
            pts.append((g["p0"][1] if up else g["p0"][0], ("grid", i)))
            continue
        b = boxes.get(i) if k == "item" else walls[i]
        xs += [b[0], b[2]]
        ys += [b[1], b[3]]
        if up:
            pts.append((b[3], ("face", i, "T", b[3], (0.0, 1.0))) if k == "wall" else (b[1], ("item", i, "B")))
        else:
            pts.append((b[0], ("face", i, "L", b[0], (1.0, 0.0))) if k == "wall" else (b[0], ("item", i, "E")))
    row = _row(pts, tol)
    if len(row) < 2:
        return None, u"the picks are all at one place along the string"
    if up:
        x = (max(xs) if xs else max(g["p0"][0] for g in grids.values())) + off_ft
        a, b = (x, row[0][0]), (x, row[-1][0])
        u = (0.0, 1.0)
    else:
        y = (min(ys) if ys else min(g["p0"][1] for g in grids.values())) - off_ft
        a, b = (row[0][0], y), (row[-1][0], y)
        u = (1.0, 0.0)
    return {"rule": "hand", "refs": [r for _p, r in row], "a": a, "b": b, "u": u, "at_u": [p for p, _r in row]}, None


def dim_from(rec):
    """A hand_string dict as a planner Dim (the writer's)."""
    d = PL.Dim(rec.get("rule", "hand"), [tuple(r) for r in rec["refs"]], tuple(rec["a"]), tuple(rec["b"]))
    d.u, d.at_u = tuple(rec["u"]), list(rec["at_u"])
    return d
