# -*- coding: utf-8 -*-
"""Your own family in place of a generated one: a catalog item mapped to an .rfa you downloaded (a manufacturer's, KCL's).
The mapping lives in Config.own: {key: {"path", "name", "box": [minx, miny, minz, maxx, maxy, maxz] in inches in the
family's own coordinates, "turn": quarter turns counter-clockwise, "conns": how many connectors it has}}.

The generated families stand with their back on y = 0, centred on x = 0, projecting toward -y, on z = 0. A downloaded
family has its origin anywhere (often the left rear corner) and its front any way round, so it is measured by its box,
turned by the quarter turns asked for, and shifted so its box stands where the generated one would. Pure Python.
"""

import os


def entry(path, box, conns=0, turn=0):
    return {"path": path, "name": os.path.splitext(os.path.basename(path))[0], "box": [round(float(v), 3) for v in box],
            "turn": int(turn) % 4, "conns": int(conns)}


def _turned(o):
    """(minx, maxx, miny, maxy) of the box after its quarter turns about the family's origin."""
    x0, y0, _z0, x1, y1, _z1 = o["box"]
    pts = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
    for _k in range(int(o.get("turn", 0)) % 4):
        pts = [(-y, x) for x, y in pts]
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    return min(xs), max(xs), min(ys), max(ys)


def size(o):
    """(w along the counter, d out from the wall, h) in inches."""
    a, b, c, d = _turned(o)
    return b - a, d - c, o["box"][5] - o["box"][2]


def offset(o):
    """(dx, dy, dz): where the family's origin goes, from the item's anchor (the centre of its back, on the counter),
    in station inches: x along the counter, y out from the wall, z up."""
    a, b, _c, d = _turned(o)
    return -(a + b) / 2.0, d, -o["box"][2]


def of(cfg, key):
    """The mapping of a kind, or None."""
    o = (getattr(cfg, "own", None) or {}).get(key)
    return o if o and len(o.get("box", ())) == 6 else None


def turn(o):
    n = dict(o)
    n["turn"] = (int(o.get("turn", 0)) + 1) % 4
    return n
