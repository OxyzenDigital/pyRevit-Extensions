# -*- coding: utf-8 -*-
"""ADA restroom layouts: independent audit + plan gallery.

    python dev_tools/restroom_gallery.py            # writes dev_tools/out/restroom_layouts.html

`audit(lay)` re-measures the main rules from the finished geometry alone (item positions, the door
opening), with its own literal code values and point sampling - it does not call the engine's checks,
so a mistake in the engine's rule code cannot hide itself. The gallery draws every case as the user
sees it from the corridor, with the engine's explanation and the audit result.
"""

import io
import math
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "ODI.extension", "lib"))

from adarestroom import catalog as C   # noqa: E402
from adarestroom import layout as L    # noqa: E402

# Literal code values (ADA 2010 / IPC 2021), on purpose not read from catalog.py
WC_CL = (16.0, 18.0)          # ADA 604.2
WC_ZONE = (60.0, 56.0)        # ADA 604.3.1
CFS = (30.0, 48.0)            # ADA 305.3
KNEE_MAX = 25.0               # ADA 306.3.3: clear floor may run 25" max under an element
TURN_R = 30.0                 # ADA 304.3.1
DOOR_CLEAR = 32.0             # ADA 404.2.3
PULL = (60.0, 18.0)           # ADA 404.2.4.1 front approach, pull side: depth, latch side
PUSH = (48.0, 0.0)            # push side, no closer + latch
IPC_SIDE, IPC_CC = 15.0, 30.0  # IPC 405.3.1
SIDE_BAR = (42.0, 12.0, 54.0)  # ADA 604.5.1: length, start max from rear wall, end min
TP = (7.0, 9.0)               # ADA 604.7


def body(lay, it, open_=False):
    """(u0, v0, u1, v1) of an item recomputed from wall / along / width / projection."""
    W, D = lay.W, lay.D
    proj = getattr(C.ACC.get(it.key), "proj_open", it.proj) if open_ else it.proj
    a0, a1 = it.along - it.width / 2.0, it.along + it.width / 2.0
    return {"back": (a0, 0.0, a1, proj), "front": (a0, D - proj, a1, D),
            "left": (0.0, a0, proj, a1), "right": (W - proj, a0, W, a1)}[it.wall]


def inside(r, W, D, tol=0.01):
    return r[0] >= -tol and r[1] >= -tol and r[2] <= W + tol and r[3] <= D + tol


def hit(a, b, tol=0.01):
    return a[0] < b[2] - tol and b[0] < a[2] - tol and a[1] < b[3] - tol and b[1] < a[3] - tol


def from_wall(wall, a0, a1, d0, d1, W, D):
    """Rect between along a0..a1 and d0..d1 from the face of `wall`."""
    return {"back": (a0, d0, a1, d1), "front": (a0, D - d1, a1, D - d0),
            "left": (d0, a0, d1, a1), "right": (W - d1, a0, W - d0, a1)}[wall]


def swing_points(lay, n=24):
    """Points sampled over the quarter disc an in-swing leaf sweeps."""
    d = lay.door
    W, D = lay.W, lay.D
    hinge_a = d["a1"] if d["end"] == "hi" else d["a0"]
    to_latch = -1.0 if d["end"] == "hi" else 1.0
    hu, hv = {"back": (hinge_a, 0.0), "front": (hinge_a, D), "left": (0.0, hinge_a), "right": (W, hinge_a)}[d["wall"]]
    nu, nv = {"back": (0, 1), "front": (0, -1), "left": (1, 0), "right": (-1, 0)}[d["wall"]]
    tu, tv = (to_latch, 0.0) if d["wall"] in ("front", "back") else (0.0, to_latch)
    pts = []
    for i in range(n + 1):
        ang = 0.5 * math.pi * i / n
        for k in range(1, n + 1):
            r = d["leaf"] * k / float(n) - 0.05
            pts.append((hu + r * (math.cos(ang) * tu + math.sin(ang) * nu),
                        hv + r * (math.cos(ang) * tv + math.sin(ang) * nv)))
    return pts


def pt_in(p, r):
    return r[0] + 0.01 < p[0] < r[2] - 0.01 and r[1] + 0.01 < p[1] < r[3] - 0.01


def audit(lay):
    """List of rule failures found by re-measuring (empty = clean)."""
    W, D = lay.W, lay.D
    bad = []
    items = dict((it.key, it) for it in lay.items)
    wc, lav, ur, baby = items.get("wc"), items.get("lav"), items.get("urinal"), items.get("baby")
    fixtures = [i for i in (wc, lav, ur) if i is not None]

    for it in lay.items:
        if it.plane == "wall" and not inside(body(lay, it), W, D):
            bad.append("%s outside the room" % it.key)
    if not (wc.wall == "back" and WC_CL[0] - 0.01 <= wc.along <= WC_CL[1] + 0.01):
        bad.append("WC centreline %.1f from the side wall" % wc.along)
    zone = (0.0, 0.0) + WC_ZONE
    if not inside(zone, W, D):
        bad.append("WC clearance runs outside the room")
    for it in (lav, ur):
        if it is not None and hit(body(lay, it), zone):
            bad.append("%s inside the WC clearance (604.3.2)" % it.key)
    if baby is not None and hit(body(lay, baby, True), zone):
        bad.append("open baby station inside the WC clearance")

    cfs = {}
    for it, under in ((lav, min(KNEE_MAX, lav.proj)), (ur, 0.0)):
        if it is None:
            continue
        d0 = it.proj - under
        r = from_wall(it.wall, it.along - CFS[0] / 2.0, it.along + CFS[0] / 2.0, d0, d0 + CFS[1], W, D)
        cfs[it.key] = r
        if not inside(r, W, D):
            bad.append("%s clear floor outside the room" % it.key)
        for o in fixtures:
            if o is not it and hit(r, body(lay, o)):
                bad.append("%s clear floor blocked by %s" % (it.key, o.key))

    # IPC 405.3.1
    for it in fixtures:
        Lw = W if it.wall in ("back", "front") else D
        if min(it.along, Lw - it.along) < IPC_SIDE - 0.01:
            bad.append("%s centreline %.1f from a side wall" % (it.key, min(it.along, Lw - it.along)))
    for i, a in enumerate(fixtures):
        for b in fixtures[i + 1:]:
            if a.wall == b.wall and abs(a.along - b.along) < IPC_CC - 0.01:
                bad.append("%s-%s %.1f c-c" % (a.key, b.key, abs(a.along - b.along)))

    # Grab bars, toilet paper
    sb = items.get("grab_side")
    s0, s1 = sb.along - sb.width / 2.0, sb.along + sb.width / 2.0
    if not (sb.wall == "left" and sb.width >= SIDE_BAR[0] - 0.01 and s0 <= SIDE_BAR[1] + 0.01 and s1 >= SIDE_BAR[2] - 0.01):
        bad.append("side grab bar %.0f-%.0f" % (s0, s1))
    if s1 > D + 0.01:
        bad.append("side wall too short for the grab bar")
    tp = items.get("tp")
    if not TP[0] - 0.01 <= tp.along - wc.proj <= TP[1] + 0.01:
        bad.append("toilet paper %.1f in front of the WC" % (tp.along - wc.proj))

    # Door
    d = lay.door
    if d["leaf"] - C.DOOR_STOP_ALLOWANCE < DOOR_CLEAR - 0.01:
        bad.append("door clear width")
    depth, latch = PULL if d["swing"] == "in" else PUSH
    m0 = d["a0"] - (latch if d["end"] == "hi" else 0.0)
    m1 = d["a1"] + (latch if d["end"] == "lo" else 0.0)
    man = from_wall(d["wall"], m0, m1, 0.0, depth, W, D)
    if not inside(man, W, D):
        bad.append("door maneuvering clearance runs past a wall")
    for o in fixtures:
        if hit(man, body(lay, o)):
            bad.append("door maneuvering clearance blocked by %s" % o.key)
    if d["swing"] == "in":
        pts = swing_points(lay)
        for o in fixtures:
            if any(pt_in(p, body(lay, o)) for p in pts):
                bad.append("door swing hits %s" % o.key)
        zones = [zone] + list(cfs.values())
        if any(pt_in(p, z) for p in pts for z in zones):
            # 603.2.3 exception: a 30x48 clear space beyond the swing
            ok = False
            for (w, h) in ((CFS[0], CFS[1]), (CFS[1], CFS[0])):
                u = 0.0
                while not ok and u + w <= W + 0.01:
                    v = 0.0
                    while v + h <= D + 0.01:
                        r = (u, v, u + w, v + h)
                        if (not any(pt_in(p, r) for p in pts) and
                                not any(hit(r, body(lay, o)) for o in fixtures)):
                            ok = True
                            break
                        v += 3.0
                    u += 3.0
            if not ok:
                bad.append("door swings into a clearance with no 30x48 beyond the swing (603.2.3)")

    # Turning circle anywhere (knee space under the lavatory may be used: ADA 304.3). Decision shared
    # with the engine: a changing table counts folded here and for the door clearance (it is folded
    # before anyone leaves), open for the WC clearance and other clear floor spaces.
    obst = [body(lay, o) for o in (wc, ur) if o is not None]
    if baby is not None:
        obst.append(body(lay, baby))
    found = False
    u = TURN_R
    while not found and u <= W - TURN_R + 0.01:
        v = TURN_R
        while v <= D - TURN_R + 0.01:
            if all(math.hypot(max(r[0] - u, 0, u - r[2]), max(r[1] - v, 0, v - r[3])) >= TURN_R - 0.01 for r in obst):
                found = True
                break
            v += 1.0
        u += 1.0
    if not found:
        bad.append("no 60\" turning circle")
    return bad


# ---------------------------------------------------------------------------
# SVG plan (user's view: corridor at the bottom)
# ---------------------------------------------------------------------------
def svg(lay, hand=None, scale=3.0):
    f, Wx, Dy = L.view(lay, hand)
    pad, cor = 24.0, min(lay.cfg.corridor_w or 48.0, 60.0)
    w_px = (Wx + 2 * pad) * scale
    h_px = (Dy + cor + 2 * pad) * scale
    out = ['<svg xmlns="http://www.w3.org/2000/svg" width="%d" height="%d" viewBox="0 0 %d %d" '
           'font-family="sans-serif" font-size="11">' % (w_px, h_px, w_px, h_px)]

    def P(u, v):
        x, y = f(u, v)
        return ((pad + x) * scale, (pad + Dy - y) * scale)

    def rect(r, fill, stroke, dash=False, op=1.0):
        (x0, y0), (x1, y1) = P(r[0], r[1]), P(r[2], r[3])
        out.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" fill="%s" fill-opacity="%.2f" '
                   'stroke="%s" %s/>' % (min(x0, x1), min(y0, y1), abs(x1 - x0), abs(y1 - y0), fill, op, stroke,
                                         'stroke-dasharray="4 3"' if dash else ''))

    def text(u, v, s, col="#333"):
        x, y = P(u, v)
        out.append('<text x="%.1f" y="%.1f" fill="%s" text-anchor="middle">%s</text>' % (x, y, col, s))

    # corridor
    out.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" fill="#0ea5e9" fill-opacity="0.08" '
               'stroke="#0ea5e9" stroke-dasharray="4 3"/>' % (0, (pad + Dy + 3) * scale, w_px, cor * scale))
    out.append('<text x="%.1f" y="%.1f" fill="#0369a1">corridor %s</text>' % (
        6, (pad + Dy + cor) * scale, ('%g"' % lay.cfg.corridor_w) if lay.cfg.corridor_w else "?"))
    rect((0, 0, lay.W, lay.D), "none", "#111")
    cols = {"wc_clear": "#3b82f6", "lav_cfs": "#eab308", "urinal_cfs": "#a855f7", "baby_cfs": "#ec4899"}
    for c in lay.clearances:
        if c.circle is not None:
            u, v, r = c.circle
            x, y = P(u, v)
            out.append('<circle cx="%.1f" cy="%.1f" r="%.1f" fill="#22c55e" fill-opacity="0.12" stroke="#16a34a" '
                       'stroke-dasharray="4 3"/>' % (x, y, r * scale))
        elif c.rect is not None:
            col = cols.get(c.key, "#888")
            rect(c.rect.as_tuple(), col, col, True, 0.12)
    d = lay.door
    rect(d["man"].as_tuple(), "none", "#ef4444", True)
    # door leaf + arc
    hu, hv = d["hinge"]
    nu, nv = L.wall_normal(d["wall"])
    sgn = 1.0 if d["swing"] == "in" else -1.0
    open_end = (hu + sgn * nu * d["leaf"], hv + sgn * nv * d["leaf"])
    latch = L.wall_point(d["wall"], d["latch_a"], 0.0, lay.W, lay.D)
    (x0, y0), (x1, y1), (x2, y2) = P(hu, hv), P(*open_end), P(*latch)
    sweep = 1 if ((x1 - x0) * (y2 - y0) - (y1 - y0) * (x2 - x0)) > 0 else 0
    out.append('<line x1="%.1f" y1="%.1f" x2="%.1f" y2="%.1f" stroke="#111" stroke-width="2"/>' % (x0, y0, x1, y1))
    out.append('<path d="M %.1f %.1f A %.1f %.1f 0 0 %d %.1f %.1f" fill="none" stroke="#777" stroke-dasharray="3 3"/>' % (
        x1, y1, d["leaf"] * scale, d["leaf"] * scale, sweep, x2, y2))
    for it in lay.items:
        if it.plane in ("ceiling", "exterior") or it.rect is None:
            continue
        r = it.rect.as_tuple()
        if it.key.startswith("grab"):
            rect(r, "#475569", "#475569")
        elif getattr(it, "fixture", False):
            rect(r, "#e2e8f0", "#111")
            text((r[0] + r[2]) / 2.0, (r[1] + r[3]) / 2.0, {"wc": "WC", "lav": "LAV", "urinal": "UR",
                                                          "floor_drain": "FD"}.get(it.key, it.key))
        else:
            rect(r, "#94a3b8", "#64748b")
            if it.key in ("switch", "baby", "dryer", "towel"):
                text((r[0] + r[2]) / 2.0, (r[1] + r[3]) / 2.0, {"switch": "sw", "baby": "baby", "dryer": "dryer",
                                                              "towel": "twl"}[it.key], "#334155")
    out.append('<text x="%.1f" y="%.1f" fill="#555" text-anchor="middle">%s</text>' % (
        w_px / 2.0, pad * scale - 6, C.fmt_ft_in(Wx)))
    out.append('</svg>')
    return "\n".join(out)


CASES = [
    ("Unisex, defaults", dict()),
    ("Unisex, WC on the left", dict(hand="left")),
    ("Unisex, lavatory beside the WC", dict(lav_pos="beside")),
    ("Unisex, baby station + dryer", dict(acc=("mirror", "soap", "towel", "dryer", "hook", "switch", "gfci", "sign", "baby"))),
    ("Unisex, baby station set to drop", dict(acc=("mirror", "soap", "towel", "hook", "switch", "gfci", "sign", "baby"),
                                         acc_drop=("baby",))),
    ("Unisex, 80\" corridor (out-swing possible)", dict(corridor_w=80.0)),
    ("Unisex, door swings out (forced, 60\" corridor)", dict(swing="out")),
    ("Men, urinal", dict(room_type="men", urinal=C.URINALS[0])),
    ("Men, urinal, lavatory beside the WC", dict(room_type="men", urinal=C.URINALS[0], lav_pos="beside")),
    ("Women, napkin disposal", dict(room_type="women", acc=("mirror", "soap", "towel", "hook", "switch", "gfci", "sign", "napkin"))),
    ("Row (door in a wall parallel to the row)", dict(row=True)),
    ("Unisex, 42\" door leaf", dict(door_leaf=42.0)),
]
TARGETS = [("Target 44 sf, defaults", dict(), 44.0), ("Target 48 sf, baby station", CASES[3][1], 48.0),
           ("Target 50 sf, men + urinal + baby", dict(room_type="men", urinal=C.URINALS[0],
                                                      acc=CASES[3][1]["acc"]), 50.0)]


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def card(title, cfg, lay, extra=()):
    bad = audit(lay)
    eng = [c for c in lay.checks if not c.ok]
    why = L.explain(cfg, lay)
    lines = ["<b>%s</b>" % esc(lay.describe())] + [esc(w) for w in why]
    lines += [esc(e) for e in extra]
    lines.append('<span style="color:%s">engine: %s</span>' % (
        "#15803d" if lay.passed else "#b91c1c",
        "all checks pass" if not eng else "; ".join(esc("%s (%s)" % (c.text, c.ref)) for c in eng)))
    lines.append('<span style="color:%s">independent audit: %s</span>' % (
        "#15803d" if not bad else "#b91c1c", "clean" if not bad else esc("; ".join(bad))))
    return ('<div class="card"><h3>%s</h3>%s<div class="t">%s</div></div>' %
            (esc(title), svg(lay), "<br>".join(lines))), bad


def main():
    cards, problems = [], 0
    for title, kw in CASES:
        cfg = L.Config(**kw)
        best, per = L.optimize(cfg, use_cache=False)
        h, bad = card(title, cfg, best)
        problems += len(bad) + (0 if best.passed or cfg.swing == "out" else 1)
        cards.append(h)
        for i, alt in enumerate(L.alternatives(cfg, best, per, 2)):
            h, bad = card(u"%s - alternative %d (%+.1f sf)" % (title, i + 1, alt.area_sf - best.area_sf), cfg, alt)
            problems += len(bad)
            cards.append(h)
    for title, kw, t in TARGETS:
        cfg = L.Config(**kw)
        best, _per = L.optimize(cfg, use_cache=False)
        rep = L.target_report(cfg, t, best)
        h, bad = card(title, cfg, best, rep["lines"])
        cards.append(h)
    html = ('<html><head><meta charset="utf-8"><title>ADA restroom layouts</title><style>'
            'body{font-family:sans-serif;margin:16px;background:#f8fafc}'
            '.card{display:inline-block;vertical-align:top;background:#fff;border:1px solid #ddd;border-radius:8px;'
            'margin:6px;padding:8px;width:420px}.t{font-size:12px;line-height:1.5}h3{font-size:14px;margin:0 0 4px}'
            '</style></head><body><h2>ADA restroom layouts (seen from the corridor)</h2>%s</body></html>') % "".join(cards)
    out_dir = os.path.join(HERE, "out")
    if not os.path.isdir(out_dir):
        os.makedirs(out_dir)
    path = os.path.join(out_dir, "restroom_layouts.html")
    with io.open(path, "w", encoding="utf-8") as fh:
        fh.write(html)
    print("wrote %s, %d audit problem(s)" % (path, problems))
    return problems


if __name__ == "__main__":
    sys.exit(1 if main() else 0)
