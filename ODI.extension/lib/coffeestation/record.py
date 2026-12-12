# -*- coding: utf-8 -*-
"""The record of a placed coffee station: what the window needs to open it again, update it in place and check it
against the model. It is kept in the model as JSON (builder.py stores and finds it). Pure Python.

    {"v": 1, "unit": "CS-1A2B3C", "cfg": {Config}, "opts": {what was drawn},
     "origin": [x, y, z], "U": [x, y, z], "V": [x, y, z],     the wall line as it was picked (feet)
     "level": id, "L": inches,                                the main run as placed
     "items": {"run|kind|number": [element id, x, y, z]}}     where every item was put (feet)
"""

from commkitchen.rules import Check
from coffeestation import catalog as C
from coffeestation import layout as L
from coffeestation import rules as R

VERSION = 1
MOVED = 0.5                  # inches an item may be off before it counts as moved by hand
PROBE = 96.0                 # how far in front of the counter the room is read
EDGE = 1.0                   # what touches the ends of a run, or its front edge, is not in front of it
OPTS = ("pipes", "circuits", "clearances", "panel")


def tag_text(tag):
    return u"{0}|{1}|{2}".format(*tag)


def pack(cfg, opts, origin, U, V, level_id, length, uid, items):
    """items: {rules.tag: (element id, (x, y, z))}; origin, U, V: 3 floats each."""
    return {"v": VERSION, "unit": uid, "cfg": dict((k, v) for k, v in cfg.__dict__.items()),
            "opts": dict((k, getattr(opts, k, None)) for k in OPTS),
            "origin": [float(c) for c in origin], "U": [float(c) for c in U], "V": [float(c) for c in V],
            "level": int(level_id), "L": float(length),
            "items": dict((tag_text(t), [int(i)] + [float(c) for c in p]) for t, (i, p) in items.items())}


def good(rec):
    return isinstance(rec, dict) and rec.get("v") == VERSION and isinstance(rec.get("cfg"), dict) and \
        all(isinstance(rec.get(k), list) and len(rec[k]) == 3 for k in ("origin", "U", "V"))


def config(rec):
    """The design as it was placed. What a later version no longer knows is left out."""
    cfg = L.Config()
    for k, v in rec["cfg"].items():
        if hasattr(cfg, k):
            setattr(cfg, k, v)
    return cfg.copy()


def origin_for(rec, cfg, length):
    """The origin of the wall line for a station `length` inches long that takes the place of the recorded one: the
    corner of an L stays where it is; a straight run keeps the customer's left end. (odishared.placing's frame: the
    origin is the customer's right end, U runs to their left.)"""
    o, u = rec["origin"], rec["U"]
    old = float(rec.get("L") or length)
    if cfg.ell and cfg.ell_at == "end":
        return list(o)
    d = (old - float(length)) / 12.0
    return [o[k] + u[k] * d for k in range(3)]


def corner_origin(origin, U, length, cfg, ends):
    """The origin of the wall line for a station `length` inches long whose L has its corner at an end of the line
    that was picked. origin, U: as odishared.placing's frame gives them for that length (feet); ends: (the line's end
    at the customer's right, the one at their left), each a point or None. A straight run, or an end that is not
    known, keeps the origin it has."""
    if not cfg.ell or not ends:
        return list(origin)
    right, left = ends
    if cfg.ell_at == "end":
        return list(right) if right is not None else list(origin)
    if left is None:
        return list(origin)
    return [left[k] - U[k] * float(length) / 12.0 for k in range(3)]


def ids(rec):
    """{tag text: element id} of the items as placed."""
    return dict((t, v[0]) for t, v in (rec.get("items") or {}).items())


def tags(rec):
    """{rules.tag: element id} of the items as placed."""
    out = {}
    for t, v in (rec.get("items") or {}).items():
        p = t.split(u"|")
        try:
            out[(int(p[0]), p[1], int(p[2]))] = v[0]
        except (IndexError, ValueError):
            pass
    return out


def compare(rec, st, now):
    """Checks (group Model) of a placed station against the model. now: {element id: (x, y, z) feet, or None when it
    is no longer there}. Each check names its items (rules.items_of)."""
    by_tag = dict((tag_text(R.tag(i)), i) for g in st.legs for i in g.items)
    gone, moved = [], []
    for t, v in sorted((rec.get("items") or {}).items()):
        inst = by_tag.get(t)
        if inst is None:
            continue
        p = now.get(v[0])
        if p is None:
            gone.append(inst)
            continue
        d = 12.0 * sum((p[k] - v[1 + k]) ** 2 for k in range(3)) ** 0.5
        if d > MOVED:
            moved.append((inst, d))
    out = []
    G = u"Model"

    def add(ok, text, items):
        c = Check(ok, u"Model", text, "warn", keys=[i.key for i in items], group=G)
        c.items = list(items)
        out.append(c)
    add(not gone, u"Everything that was placed is still in the model" if not gone else
        u"Taken out of the model since it was placed: " + u", ".join(i.name for i in gone) +
        u". Update puts it back; or take it out of the design too", gone)
    add(not moved, u"Everything stands where it was placed" if not moved else
        u"Moved by hand in the model: " + u", ".join(u"{0} ({1})".format(i.name, C.fmt_ft_in(round(d * 2.0) / 2.0))
                                                     for i, d in moved) +
        u". Update puts it back where the design has it", [i for i, _d in moved])
    return out


# ---------------------------------------------------------------------------------------------------------------------
# The room around a placed station, as the model has it
# ---------------------------------------------------------------------------------------------------------------------
def strip_min_y(poly, xa, xb):
    """(the least y, the x where it is) of a convex polygon [(x, y)] between x = xa and x = xb, or None when it has
    nothing there."""
    pts = [(x, y) for x, y in poly if xa <= x <= xb]
    n = len(poly)
    for k in range(n):
        (x0, y0), (x1, y1) = poly[k], poly[(k + 1) % n]
        for xc in (xa, xb):
            if (x0 - xc) * (x1 - xc) < 0.0:
                pts.append((xc, y0 + (y1 - y0) * (xc - x0) / (x1 - x0)))
    if not pts:
        return None
    x, y = min(pts, key=lambda p: (p[1], p[0]))
    return y, x


def _reach(poly, x0, x1, y0, y1):
    """Does a convex polygon reach into the rectangle? (Its least y between x0 and x1 is below y1, and it is not all
    below y0.)"""
    got = strip_min_y(poly, x0, x1)
    if got is None or got[0] >= y1:
        return False
    top = strip_min_y([(x, -y) for x, y in poly], x0, x1)
    return top is not None and -top[0] > y0


def swing_side(offsets, half, width):
    """[(side, depth)] a door leaf sweeps, from the offsets (feet, signed along the wall's normal, from its centre
    line) of the door's plan lines: +1 and/or -1 with how far past the centre line it reaches. A side is swept when
    the lines reach past the wall's face (`half`) by more than a few inches. No lines, or none past a face: both
    sides, the door's `width` deep, as nothing better is known."""
    out = []
    past = half + 3.0 / 12.0
    hi = max(offsets) if offsets else 0.0
    lo = min(offsets) if offsets else 0.0
    if hi > past:
        out.append((1, hi))
    if -lo > past:
        out.append((-1, -lo))
    return out or [(1, half + width), (-1, half + width)]


def _near(leg, x):
    its = leg.counter
    return [min(its, key=lambda i: abs(i.x - x))] if its else []


def room_checks(st, seen):
    """Checks (group Room) of a placed station against what stands around it in the model. seen: {run (0 the main
    run, 1 the return): [{"name", "kind": wall | door | object, "poly": [(x, y)] in that run's frame, "id"}]}, as
    builder.around() reads it; None when the room was not read. The rules are the design's: the clear width in front
    (rules.r_aisle) and the clear floor spaces."""
    out = []
    if seen is None:
        return out
    G = u"Room"

    def add(ok, ref, text, sev, items, elems=()):
        c = Check(ok, ref, text, sev, keys=[i.key for i in items], group=G)
        c.items = list(items)
        c.elements = [e for e in elems if e]             # the model elements in the way, to select in Revit
        out.append(c)
    for n, leg in enumerate(st.legs):
        obs = seen.get(n, seen.get(str(n))) or []
        D = leg.D
        run = (u"the return" if n else u"the main run") if st.ret is not None else u"the counter"
        f0, f1 = leg.front[0] + EDGE, leg.front[1] - EDGE
        best = None
        for o in obs:
            poly = [tuple(p) for p in o["poly"]]
            if max(y for _x, y in poly) <= D + EDGE:        # behind the front edge: the wall, what is on the counter
                continue
            got = strip_min_y(poly, f0, f1)
            if got is None:
                continue
            clear = max(got[0] - D, 0.0)
            if best is None or clear < best[0]:
                best = (clear, o, got[1])
        want = st.cfg.aisle
        if best is None:
            add(True, C.REFS["route"], u"Measured in the model: nothing stands within {0} in front of {1}".format(
                C.fmt_ft_in(PROBE), run), "warn", [])
        else:
            a, o, x = best
            a = round(a * 2.0) / 2.0
            text = u"Measured in the model: {0} clear in front of {1}, to {2}".format(C.fmt_ft_in(a), run, o["name"])
            if a < C.ADA_ROUTE - 0.01:
                text += u": an accessible route is 36\" wide at least"
            elif a < C.AISLE_GOOD - 0.01:
                text += u": passable, but nobody gets by a customer at the machines. 48\" lets two pass"
            elif a < C.AISLE_QUEUE - 0.01:
                text += u": two can pass. 60\" lets a queue form and a wheelchair turn"
            if abs(a - want) > 1.0:
                text += u". The design was given {0}".format(C.fmt_ft_in(want))
            add(a >= C.AISLE_QUEUE - 0.01, C.REFS["route"], text, "fail" if a < C.ADA_ROUTE - 0.01 else "warn",
                _near(leg, x), [o.get("id")])
        hit = []
        for z in leg.zones:
            if z.kind != "ada":
                continue
            for o in obs:
                if _reach([tuple(p) for p in o["poly"]], z.x0 + EDGE, z.x1 - EDGE, z.y0 + EDGE, z.y1 - EDGE):
                    hit.append((z, o))
        if hit:
            add(False, C.REFS["cfs"], u"Not clear in the model: " + u"; ".join(
                u"{0} stands in the {1}".format(o["name"], z.name[:1].lower() + z.name[1:]) for z, o in hit[:4]) +
                u". Each is 30\" x 48\" of clear floor", "fail", [z.of for z, _o in hit if z.of is not None],
                [o.get("id") for _z, o in hit])
        elif [z for z in leg.zones if z.kind == "ada"]:
            add(True, C.REFS["cfs"], u"Measured in the model: every 30\" x 48\" clear floor space in front of {0} "
                u"is clear".format(run), "fail", [])
    return out
