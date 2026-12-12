# -*- coding: utf-8 -*-
"""Your own family in place of a generated one: a catalog item mapped to an .rfa you downloaded (a manufacturer's, KCL's).
The mapping lives in Config.own: {key: {"path", "name", "box": [minx, miny, minz, maxx, maxy, maxz] in inches in the
family's own coordinates, "turn": quarter turns counter-clockwise, "conns": how many connectors it has,
"util": {"kw", "volts", "cw", "drain"} as its own connectors give them (sizes in inches; what it does not say is
left out, and the catalog's value stands)}}.

The generated families stand with their back on y = 0, centred on x = 0, projecting toward -y, on z = 0. A downloaded
family has its origin anywhere (often the left rear corner) and its front any way round, so it is measured by its box,
turned by the quarter turns asked for, and shifted so its box stands where the generated one would. Pure Python.
"""

import copy
import os

UTIL = ("kw", "volts", "cw", "drain")


def entry(path, box, conns=0, turn=0, util=None):
    o = {"path": path, "name": os.path.splitext(os.path.basename(path))[0], "box": [round(float(v), 3) for v in box],
         "turn": int(turn) % 4, "conns": int(conns)}
    u = dict((k, v) for k, v in (util or {}).items() if k in UTIL and v)
    if u:
        o["util"] = u
    return o


def stamp(path):
    """What says a family file is the one read before: its modified time and size, or None when it is not there."""
    try:
        s = os.stat(path)
    except (OSError, TypeError):
        return None
    return u"{0}-{1}".format(int(s.st_mtime), int(s.st_size))      # an int in IronPython, a float in CPython


def with_util(entries, cache, read):
    """Gives every entry {key: own entry} that has no "util" yet the power, water and drain its family file states:
    from cache {path: {"stamp", "util"}} while the file is unchanged, else from read(path) (None when it could not be
    read), which is then kept in the cache. Returns True when the cache changed."""
    changed = False
    for o in entries.values():
        if "util" in o or not o.get("path"):
            continue
        st = stamp(o["path"])
        if st is None:
            continue
        got = cache.get(o["path"])
        if not got or got.get("stamp") != st:
            u = read(o["path"])
            if u is None:
                continue
            got = {"stamp": st, "util": dict((k, v) for k, v in u.items() if k in UTIL and v)}
            cache[o["path"]] = got
            changed = True
        if got["util"]:
            o["util"] = dict(got["util"])
    return changed


def util(o):
    """{what: value} the family itself says about its power, water and drain; empty when it says nothing."""
    u = (o or {}).get("util") or {}
    out = {}
    try:
        if u.get("kw") and float(u["kw"]) > 0.0:
            out["kw"] = round(float(u["kw"]), 3)
        if u.get("volts") and 100.0 <= float(u["volts"]) <= 600.0:     # its voltage stands even with no load given
            out["volts"] = int(round(float(u["volts"])))
        for k in ("cw", "drain"):
            if u.get(k) and 0.1 <= float(u[k]) <= 4.0:
                out[k] = round(float(u[k]), 4)
    except (TypeError, ValueError):
        return {}
    return out


def equip(cfg, key, base):
    """The catalog item `base` with the family's own power, water and drain values where the family has them."""
    u = util(of(cfg, key))
    if not u:
        return base
    e = copy.copy(base)
    for k, v in u.items():
        setattr(e, k, v)
    e.from_family = sorted(u)
    return e


def util_text(o, fmt_pipe):
    """"3.2 kW 208 V, water 3/8", drain 3/4"" of what the family says, or u""."""
    u = util(o)
    t = []
    if "kw" in u or "volts" in u:
        t.append(u" ".join(([u"{0:g} kW".format(u["kw"])] if "kw" in u else []) +
                           ([u"{0} V".format(u["volts"])] if "volts" in u else [])))
    if "cw" in u:
        t.append(u"water " + fmt_pipe(u["cw"]))
    if "drain" in u:
        t.append(u"drain " + fmt_pipe(u["drain"]))
    return u", ".join(t)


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
