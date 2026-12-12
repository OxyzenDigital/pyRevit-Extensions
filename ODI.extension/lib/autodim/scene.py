# -*- coding: utf-8 -*-
"""What the assistant window draws, as plain data (no Revit, no WPF), so it can be tested anywhere.

A snapshot (autodim.assist_io.snapshot) holds the view's walls, openings, rooms, grids, existing dimensions,
limits, coverage results and the planned strings, all in model feet on the plan. build() turns it into layers
of primitives the window draws in order:

  base      walls (interior muted, exterior heavy), rooms (circulation tinted), openings
  emphasis  outside-to-outside extents, grids with bubbles, major openings
  purpose   required items by coverage (covered / one way / missing)
  plan      existing dimensions (grey) and the planned strings (color per rule kind)
  limits    title block / annotation crop limit, model crop
"""

import math

from autodim import coverage as CV
from autodim import planner as PL

# rule kind -> palette slot (the window maps slots to brushes for light and dark themes)
KIND_SLOT = {"exterior": "ext", "grid_chain": "grid", "grid_overall": "grid", "interior": "inner",
             "callout": "inner", "to_grid": "item", "to_edge": "equip", "hand": "inner"}
CIRCULATION = (u"corridor", u"hall", u"exit", u"stair", u"vestibule", u"lobby", u"egress", u"ramp")
STATUS_SLOT = {"covered": "ok", "partial": "warn", "missing": "bad", "elsewhere": "far"}


class Prim(object):
    """One thing to draw. kind: poly (closed), line, polyline, circle, text, dim.
    pts in model feet; style: palette slot; key: what a click on it means (None = not clickable)."""

    def __init__(self, kind, pts, style, key=None, text=u"", width=1.0, tip=u"", dash=False, size=0.0):
        self.kind = kind
        self.pts = pts
        self.style = style
        self.key = key
        self.text = text
        self.width = width      # stroke width on screen, pixels
        self.tip = tip
        self.dash = dash
        self.size = size        # circles: radius in model feet; text: height in pixels

    def __repr__(self):
        return "<Prim {0} {1} {2}>".format(self.kind, self.style, self.key)


def ft_in(ft, round_in=0.5):
    """Feet as architectural feet-inches, rounded to round_in: 12'-6 1/2"."""
    sign = u"-" if ft < 0 else u""
    total = abs(ft) * 12.0
    total = round(total / round_in) * round_in
    f = int(total // 12)
    i = total - f * 12
    whole = int(i)
    frac = i - whole
    fr = u""
    if frac > 1e-6:
        den = int(round(1.0 / round_in))
        num = int(round(frac * den))
        g = _gcd(num, den)
        fr = u" {0}/{1}".format(num // g, den // g)
    return u"{0}{1}'-{2}{3}\"".format(sign, f, whole, fr)


def _gcd(a, b):
    while b:
        a, b = b, a % b
    return a or 1


def arc_wall_poly(centre, r, a0, a1, width, n=24):
    """A curved wall's footprint: the band width wide round its location arc (radius r about centre, from angle
    a0 to a1 counter-clockwise, radians), as one polygon - the outer arc, then the inner one back."""
    while a1 <= a0:
        a1 += 2.0 * math.pi
    h = width / 2.0
    angs = [a0 + (a1 - a0) * i / float(n) for i in range(n + 1)]
    outer = [(centre[0] + (r + h) * math.cos(a), centre[1] + (r + h) * math.sin(a)) for a in angs]
    inner = [(centre[0] + (r - h) * math.cos(a), centre[1] + (r - h) * math.sin(a)) for a in reversed(angs)]
    return outer + inner


def wall_poly(w):
    """A planner PWall's footprint: the location line run between its exterior and interior finish faces."""
    u = PL.unit((w.p1[0] - w.p0[0], w.p1[1] - w.p0[1]))
    o = w.o

    def at_face(p, face):
        off = face - PL.dot(p, o)
        return (p[0] + o[0] * off, p[1] + o[1] * off)
    _ = u
    return [at_face(w.p0, w.faces["ext"]), at_face(w.p1, w.faces["ext"]),
            at_face(w.p1, w.faces["int"]), at_face(w.p0, w.faces["int"])]


def ticks(d):
    """Where a planned string's witness lines meet its line: every reference when the planner kept them,
    else its two ends."""
    if getattr(d, "at_u", None) and getattr(d, "u", None):
        u = d.u
        base = PL.dot(d.a, u)
        return [(d.a[0] + u[0] * (t - base), d.a[1] + u[1] * (t - base)) for t in d.at_u]
    return [d.a, d.b]


def seg_texts(d, round_in=0.5):
    """The text on each segment of a planned record: its override (EQ, n @ spacing) or its length."""
    out = []
    for i, s in enumerate(segments(d["ticks"])):
        o = (d.get("over") or {}).get(i)
        if o == "EQ":
            out.append(u"EQ")
        elif o:
            out.append(u"{0} @ {1}".format(o[1], ft_in(o[2], round_in)))
        else:
            out.append(ft_in(s, round_in))
    return out


def segments(pts):
    """Lengths between consecutive ticks, in feet."""
    out = []
    for i in range(len(pts) - 1):
        out.append(math.hypot(pts[i + 1][0] - pts[i][0], pts[i + 1][1] - pts[i][1]))
    return out


def is_circulation(name):
    n = (name or u"").lower()
    return any(w in n for w in CIRCULATION)


def bounds(prims, pad=0.05):
    """((xmin, ymin), (xmax, ymax)) around every primitive, padded by a share of the size."""
    xs, ys = [], []
    for p in prims:
        for q in p.pts:
            xs.append(q[0])
            ys.append(q[1])
    if not xs:
        return ((0.0, 0.0), (1.0, 1.0))
    lo, hi = (min(xs), min(ys)), (max(xs), max(ys))
    dx, dy = max(hi[0] - lo[0], 1.0), max(hi[1] - lo[1], 1.0)
    return ((lo[0] - dx * pad, lo[1] - dy * pad), (hi[0] + dx * pad, hi[1] + dy * pad))


def build(snap, skip=(), round_in=0.5, labels=None, cover_rows=None, add=(), show_alts=True):
    """snap: dict from assist_io.snapshot. skip: dim ids left out (drawn faint). labels: {rule key: label}.
    Returns {"base": [...], "emphasis": [...], "purpose": [...], "plan": [...], "limits": [...]}."""
    labels = labels or {}
    skip = set(skip)
    L = {"base": [], "emphasis": [], "purpose": [], "plan": [], "limits": []}

    # base: rooms under the walls
    for rm in snap.get("rooms", []):
        circ = is_circulation(rm["name"])
        for loop in rm["loops"]:
            if len(loop) >= 3:
                L["base"].append(Prim("poly", loop, "circ" if circ else "room", ("room", rm["id"]),
                                      tip=u"{0}{1}".format(rm["name"], u" (CLEAR)" if rm.get("clear") else u"")))
        if rm.get("pt"):
            L["base"].append(Prim("text", [rm["pt"]], "circ_text" if circ else "room_text", None,
                                  text=rm["name"] + (u"  CLEAR" if rm.get("clear") else u""), size=11))

    for w in snap.get("walls", []):
        style = "wall_ext" if w["exterior"] else ("wall_str" if w["structural"] else "wall")
        if w.get("datum"):
            style = "wall_datum"
        if w.get("phase") == "existing":
            style = "wall_old"                  # existing to remain: shown grey, as the view halftones it
        L["base"].append(Prim("poly", w["poly"], style, ("wall", w["id"]),
                              tip=u"{0}{1}{2}{3}".format(w["type"], u", exterior" if w["exterior"] else u"",
                                                         u", ODI Dim Datum" if w.get("datum") else u"",
                                                         u", existing" if w.get("phase") == "existing" else u"")))

    # emphasis on roof plans: each roof's outline, crickets marked (the purpose layer marks drains, curbs...)
    for rf in snap.get("roofs", []):
        for loop in rf["loops"]:
            if len(loop) >= 3:
                L["emphasis"].append(Prim("poly", loop, "cricket" if rf.get("cricket") else "roof", ("roof", rf["id"]),
                                          width=1.5, tip=rf.get("name") or u"Roof"))

    for op in snap.get("openings", []):
        major = op["width"] >= 6.0 or op["exterior"]
        L["emphasis" if major else "base"].append(
            Prim("line", op["span"], "open_major" if major else "open", ("item", op["id"]),
                 width=4.0 if major else 2.0, tip=u"{0}, {1}".format(op["name"], ft_in(op["width"], round_in))))

    for og in snap.get("opening_lines", []):  # doors and windows as drawn: leaf, swing, frame
        for pts, closed in og["lines"]:
            if len(pts) >= 2:
                L["base"].append(Prim("poly" if closed else "polyline", list(pts), "open_detail", None, width=0.8))

    for mk in snap.get("marks", []):          # columns and items the engine locates
        c, r = mk["pt"], max(mk.get("r", 0.5), 0.25)
        sq = [(c[0] - r, c[1] - r), (c[0] + r, c[1] - r), (c[0] + r, c[1] + r), (c[0] - r, c[1] + r)]
        L["base"].append(Prim("poly", sq, "column" if mk["kind"] == "column" else "mark", ("item", mk["id"]),
                              tip=mk["label"]))

    # emphasis: extents and grids
    ext = [w for w in snap.get("walls", []) if w["exterior"]]
    if ext:
        xs = [p[0] for w in ext for p in w["poly"]]
        ys = [p[1] for w in ext for p in w["poly"]]
        lo, hi = (min(xs), min(ys)), (max(xs), max(ys))
        L["emphasis"].append(Prim("poly", [lo, (hi[0], lo[1]), hi, (lo[0], hi[1])], "extent", None, dash=True,
                                  tip=u"Outside to outside {0} x {1}".format(ft_in(hi[0] - lo[0], round_in),
                                                                            ft_in(hi[1] - lo[1], round_in))))
    for g in snap.get("grids", []):
        L["emphasis"].append(Prim("line", [g["p0"], g["p1"]], "grid", ("grid", g["id"]), dash=True,
                                  tip=u"Grid {0}".format(g["name"])))
        for end, show in ((g["p0"], g["b0"]), (g["p1"], g["b1"])):
            if show:
                L["emphasis"].append(Prim("circle", [end], "grid", ("grid", g["id"]), size=g.get("r", 1.0)))
                L["emphasis"].append(Prim("text", [end], "grid_text", None, text=g["name"], size=11))

    # purpose: required items by coverage
    for it in (cover_rows if cover_rows is not None else snap.get("coverage", [])):
        slot = STATUS_SLOT.get("elsewhere" if it.get("where") and it["status"] == "covered" else it["status"],
                               "bad")
        L["purpose"].append(Prim("circle", [it["pt"]], slot, ("item", it["id"]), size=it.get("r", 0.75),
                                 width=2.5, tip=u"{0}: {1}".format(it["label"], it["text"])))

    # plan: existing dims, then the planned strings
    for e in snap.get("existing", []):
        L["plan"].append(Prim("line", [e["a"], e["b"]], "dim_old", None, width=1.0,
                              tip=u"Existing dimension"))
    for d in snap.get("planned", []):
        off = d["id"] in skip
        slot = "skip" if off else KIND_SLOT.get(d["kind"], "item")
        segs = seg_texts(d, round_in)
        text = u" | ".join(segs) if len(segs) <= 6 else \
            u"{0} segments, {1}".format(len(segs), ft_in(sum(segments(d["ticks"])), round_in))
        L["plan"].append(Prim("dim", d["ticks"], slot, ("dim", d["id"]), text=text, width=2.0, dash=off,
                              tip=u"{0}{1}\n{2}{3}".format(labels.get(d["rule"], d["rule"]),
                                                          u" (left out)" if off else u"", text, refs_tip(d))))

    add = set(add)
    for d in snap.get("alternates", []):
        on = d["id"] in add
        if not on and not show_alts:
            continue
        text = u" | ".join(seg_texts(d, round_in))
        L["plan"].append(Prim("dim", d["ticks"], KIND_SLOT.get(d["kind"], "item") if on else "alt", ("alt", d["id"]),
                              text=text, width=2.0 if on else 1.2, dash=not on,
                              tip=u"Alternative: {0}{1}\n{2}".format(labels.get(d["rule"], d["rule"]),
                                                                    u" (added)" if on else u" - click to add",
                                                                    text)))

    # limits
    for name, r in (("limit", snap.get("limit")), ("crop", snap.get("crop"))):
        if r:
            lo, hi = r
            L["limits"].append(Prim("poly", [lo, (hi[0], lo[1]), hi, (lo[0], hi[1])], name, None, dash=True,
                                    tip=u"Title block / annotation crop limit" if name == "limit" else
                                    u"Model crop"))
    return L


def refs_tip(d, most=8):
    """The hover's list of what a string measures to (assist_io._ref_names), or ""."""
    refs = d.get("refs") or []
    if not refs:
        return u""
    more = u"\n  ... {0} more".format(len(refs) - most) if len(refs) > most else u""
    return u"\nTo:\n  " + u"\n  ".join(refs[:most]) + more


def all_prims(layers):
    out = []
    for k in ("base", "emphasis", "purpose", "plan", "limits"):
        out += layers.get(k, [])
    return out


def planned_record(d, rule_kinds, dim_id):
    """A planner Dim as the plain dict a snapshot carries."""
    return {"id": dim_id(d), "rule": d.rule_key, "kind": rule_kinds.get(d.rule_key, ""),
            "ticks": ticks(d), "a": d.a, "b": d.b, "local": bool(getattr(d, "local", False)), "note": d.note,
            "ids": [r[1] for r in d.refs] + list(getattr(d, "counted", [])),
            "over": dict(getattr(d, "overrides", {}) or {}),
            "u": PL.unit((d.b[0] - d.a[0], d.b[1] - d.a[1]))}


ORDER = {"missing": 0, "partial": 1, "covered": 2}


def coverage(snap, skip=(), add=(), others=True):
    """Required items as they will be after Apply: located by the dimensions already in the view, grids,
    enlarged plans (others=False: this view alone), and the planned strings not left out. Returns (rows, now
    counts, after counts); a row's "where" lists the other views locating it [(name, view id, [dimension ids])],
    and the counts have "elsewhere": located, but some of it only in another view."""
    cov = snap.get("cov")
    if not cov:
        return [], {}, {}
    skip = set(skip)
    add = set(add)
    live = [p for p in snap.get("planned", []) if p["id"] not in skip] +         [p for p in snap.get("alternates", []) if p["id"] in add]
    planned = [CV.DimRec(p["ids"], p["u"]) for p in live
               if p.get("ids") and (abs(p["u"][0]) + abs(p["u"][1])) > 1e-9]
    items = cov["items"]
    oth = cov["others"] if others else []
    now = CV.check(items, cov["dims"], cov["datums"], oth, cov["tol"])
    after = CV.check(items, cov["dims"] + planned, cov["datums"], oth, cov["tol"])
    rows, n_now, n_after = [], {}, {}
    for a, b in zip(now, after):
        n_now[a.status] = n_now.get(a.status, 0) + 1
        n_after[b.status] = n_after.get(b.status, 0) + 1
        where = {}
        for x in b.by:
            if x and x[0] == "view":
                w = where.setdefault(x[1], (x[1], x[2], []))
                if x[3] is not None and x[3] not in w[2]:
                    w[2].append(x[3])
        where = sorted(where.values())
        if where and b.status == "covered":
            n_after["elsewhere"] = n_after.get("elsewhere", 0) + 1
        if any(x and x[0] == "view" for x in a.by) and a.status == "covered":
            n_now["elsewhere"] = n_now.get("elsewhere", 0) + 1
        pt = cov["pts"].get(b.item.id)
        if pt is None:
            continue
        miss = b.missing
        text = u"located" if not miss else u"needs " + u", ".join(CV.direction_name(u) for u in miss)
        if where:
            text += u" - in " + u"; ".join(w[0] for w in where)
        if a.status != b.status:
            text += u" (after Apply)"
        rows.append({"id": b.item.id, "pt": pt, "status": b.status, "label": b.item.label, "text": text,
                     "req": b.item.req, "r": cov.get("r", 0.75), "by_plan": a.status != b.status,
                     "where": where})
    rows.sort(key=lambda c: (ORDER.get(c["status"], 3), c["label"]))
    return rows, n_now, n_after


# ---------------------------------------------------------------------------
# Gestures (decided 2026-12-11): Ctrl+drag boxes an area, a click at a wall corner sets the datum, a string
# dragged across its line moves its offset. Pure geometry, so the window and the tests share it.
# ---------------------------------------------------------------------------
def strings_in_box(planned, box):
    """Ids of the planned strings with every tick inside box ((x0, y0), (x1, y1), either order)."""
    (ax, ay), (bx, by) = box
    x0, x1, y0, y1 = min(ax, bx), max(ax, bx), min(ay, by), max(ay, by)
    return [d["id"] for d in planned
            if d.get("ticks") and all(x0 <= q[0] <= x1 and y0 <= q[1] <= y1 for q in d["ticks"])]


def _seg_dist(p, a, b):
    vx, vy = b[0] - a[0], b[1] - a[1]
    L2 = vx * vx + vy * vy
    t = 0.0 if L2 <= 0 else max(0.0, min(1.0, ((p[0] - a[0]) * vx + (p[1] - a[1]) * vy) / L2))
    return math.hypot(p[0] - a[0] - t * vx, p[1] - a[1] - t * vy)


def _poly_dist(p, poly):
    return min(_seg_dist(p, poly[i], poly[(i + 1) % len(poly)]) for i in range(len(poly)))


def _poly_dir(poly):
    return PL.unit((poly[1][0] - poly[0][0], poly[1][1] - poly[0][1]))


def corner_walls(walls, pt, tol):
    """The two walls meeting at a corner under pt: the nearest two wall footprints within tol of pt that are not
    parallel. walls: snapshot wall records {id, poly}. Returns (id, id) or None."""
    near = [(_poly_dist(pt, w["poly"]), w) for w in walls if w.get("poly") and len(w["poly"]) >= 3]
    near = sorted([x for x in near if x[0] <= tol], key=lambda x: x[0])
    for i in range(len(near)):
        for j in range(i + 1, len(near)):
            a, b = near[i][1], near[j][1]
            if not PL.parallel(_poly_dir(a["poly"]), _poly_dir(b["poly"]), 1e-2):
                return (a["id"], b["id"])
    return None


def drag_offset(d, start, now):
    """How far a dragged string moves: the drag's part across the string's line (model feet, along the line's
    normal), as (dx, dy)."""
    u = d.get("u") or PL.unit((d["b"][0] - d["a"][0], d["b"][1] - d["a"][1]))
    n = PL.normal(u)
    k = (now[0] - start[0]) * n[0] + (now[1] - start[1]) * n[1]
    return (n[0] * k, n[1] * k)


def moved(d, off):
    """A planned record with its line moved by off (dx, dy): what the preview draws."""
    if not off:
        return d
    m = dict(d)
    m["ticks"] = [(q[0] + off[0], q[1] + off[1]) for q in d["ticks"]]
    m["a"] = (d["a"][0] + off[0], d["a"][1] + off[1])
    m["b"] = (d["b"][0] + off[0], d["b"][1] + off[1])
    return m

