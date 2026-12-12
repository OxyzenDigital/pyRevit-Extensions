# -*- coding: utf-8 -*-
"""The record of a placed coffee station: what the window needs to open it again, update it in place and check it
against the model. It is kept in the model as JSON (builder.py stores and finds it). Pure Python.

    {"v": 1, "unit": "CS-1A2B3C", "cfg": {Config}, "opts": {what was drawn},
     "origin": [x, y, z], "U": [x, y, z], "V": [x, y, z],     the wall line as it was picked (feet)
     "level": id, "L": inches,                                the main run as placed
     "items": {"run|kind|number": [element id, x, y, z]}}     where every item was put (feet)
"""

import math

from commkitchen.rules import Check
from coffeestation import catalog as C
from coffeestation import layout as L
from coffeestation import own as OWN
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


# ---------------------------------------------------------------------------------------------------------------------
# A station placed before the record: its design read back from what it placed
# ---------------------------------------------------------------------------------------------------------------------
IN = 1.0 / 12.0
TOP_MATS = ("solid", "quartz", "steel", "laminate")
COMMENT = u"ODI Coffee Station: "
FIT = 1.5                    # inches: a design read back that puts the countertops this close is the station
NEAR = 24.0                  # inches: the placed element of an item is the nearest of its kind within this


def base_of(st, i):
    """(x, y, z, facing) of an item's family origin; facing: 0 toward the customer, +1 / -1 toward station +x / -x."""
    m = i.eq.mount
    if m in (C.FLOORSINK, C.ABOVE):
        return i.x, i.y + i.d / 2.0, i.z, 0
    if i.key == "filter":
        return i.x - i.turn * i.w / 2.0, i.y + i.d / 2.0, i.z, i.turn
    return i.x, i.y, i.z, 0


class Frame2(object):
    """builder.Frame in plan, without Revit: o the customer's left end, X along the run, V out from the wall (feet)."""

    def __init__(self, o, X, V):
        self.o, self.X, self.V = tuple(o), tuple(X), tuple(V)

    def at(self, x, y):
        """(x, y) station inches -> model feet."""
        return (self.o[0] + (self.X[0] * x + self.V[0] * y) * IN, self.o[1] + (self.X[1] * x + self.V[1] * y) * IN)

    def local(self, p):
        """model feet -> (x, y) station inches."""
        d = (p[0] - self.o[0], p[1] - self.o[1])
        return ((d[0] * self.X[0] + d[1] * self.X[1]) / IN, (d[0] * self.V[0] + d[1] * self.V[1]) / IN)


def frames2(st, origin, U, V):
    """[(run, Frame2)] as builder.frames places them, from the wall line (origin, U, V: feet, as recorded)."""
    cfg = st.cfg
    u = _unit2(U)
    v = _unit2(V)
    X = (-u[0], -u[1])
    off = C.FINISH_T[cfg.finish] if cfg.backing == "wall" else 0.0
    o = (origin[0] + u[0] * st.L * IN + v[0] * off * IN, origin[1] + u[1] * st.L * IN + v[1] * off * IN)
    out = [(st, Frame2(o, X, v))]
    if st.ret is not None:
        g = st.ret.leg
        toward = 1.0 if (cfg.ell == "in") == (cfg.ell_at == "start") else -1.0
        dx = toward * (C.FINISH_T[cfg.finish] if st.ret.cfg.backing == "wall" else 0.0)
        q = float(g.q)
        o1 = (o[0] + (X[0] * (g.ox + dx) + v[0] * g.oy) * IN, o[1] + (X[1] * (g.ox + dx) + v[1] * g.oy) * IN)
        out.append((st.ret, Frame2(o1, (v[0] * q, v[1] * q), (-X[0] * q, -X[1] * q))))
    return out


def _unit2(a):
    n = math.hypot(a[0], a[1]) or 1.0
    return (a[0] / n, a[1] / n)


def _quarters(a, b):
    """Quarter turns counter-clockwise from direction a to direction b."""
    t = math.atan2(b[1], b[0]) - math.atan2(a[1], a[0])
    return int(round(t / (math.pi / 2.0))) % 4


def _top_frame(t):
    """Frame2 of the run a countertop was placed on (it stands at the middle of the run, its front to the customer)."""
    V = _unit2((-t["dir"][0], -t["dir"][1]))
    X = (-V[1], V[0])
    h = float(t["params"]["Counter Length"]) / 2.0 * IN
    return Frame2((t["p"][0] - X[0] * h, t["p"][1] - X[1] * h), X, V)


def _own_entry(part, V):
    """A Config.own entry for a machine that is not the generated family: the family as it is loaded."""
    o = OWN.entry(u"", part.get("box") or [-6.0, -12.0, 0.0, 6.0, 0.0, 12.0], part.get("conns", 0),
                  _quarters(V, _unit2((-part["dir"][0], -part["dir"][1]))))
    o["name"] = part["fam"]
    return o


def _on(fr, part, length, depth, own):
    """(x of the item it stands for, in the run's frame) when the part stands on this run, else None."""
    x, y = fr.local(part["p"])
    if not (-6.0 <= x <= length + 6.0 and -6.0 <= y <= depth + 6.0):
        return None
    o = own.get(part["id"])
    if o is not None:
        x -= OWN.offset(o)[0]
    return x


def _fit(cfg, ret, keys, xs, tries=6):
    """cfg with the order of a run and its gaps fitted so the items stand at xs (inches; None for a clear stretch):
    the main run, or the return. Returns (cfg, the largest miss in inches), or (cfg, None) when the design does not
    put these items on the run."""
    ko, kg = ("ret_order", "ret_gaps") if ret else ("order", "gaps")
    c = cfg.copy(**{ko: list(keys), kg: [0.0] * (len(keys) + 1)})
    real = [k for k, v in enumerate(keys) if v != C.SPACE]      # a clear stretch is no item of the counter

    def placed():
        st = L.plan(c)
        g = st.ret if ret else st
        if g is None or [i.key for i in g.counter] != [keys[k] for k in real]:
            return None
        return dict((k, g.counter[n].x) for n, k in enumerate(real))
    for _n in range(tries):
        at = placed()
        if at is None:
            return c, None
        err, prev = [], 0.0
        for k in range(len(keys)):
            prev = prev if xs[k] is None or k not in at else xs[k] - at[k]
            err.append(prev)
        if max([abs(xs[k] - at[k]) for k in real if xs[k] is not None] or [0.0]) <= MOVED:
            break
        gaps = list(getattr(c, kg))
        prev = 0.0
        for k, e in enumerate(err):
            gaps[k] = max(0.0, gaps[k] + e - prev)
            prev = e
        setattr(c, kg, gaps)
    at = placed()
    if at is None:
        return c, None
    return c, max([abs(xs[k] - at[k]) for k in real if xs[k] is not None] or [0.0])


def _fill(cfg, ret, keys, xs, length):
    """(cfg, keys, xs) with the run as long as its countertop (`length` inches) when what is left on it needs less:
    machines taken out by hand leave counter. The condiment space of the main run takes it; else clear stretches go in
    the widest opening between the parts. xs of a clear stretch is None."""
    keys, xs = list(keys), list(xs)
    ko = "ret_order" if ret else "order"

    def run_len(c):
        st = L.plan(c.copy(**{ko: list(keys), ("ret_gaps" if ret else "gaps"): None}))
        g = st.ret if ret else st
        return g.L if g is not None else None
    have = run_len(cfg)
    if have is None or have >= length - 0.5:
        return cfg, keys, xs
    for _n in range(40):                           # clear stretches where machines were taken out
        if run_len(cfg) >= length - 0.5:
            break
        known = [x for x in xs if x is not None]
        edges = [0.0] + sorted(known) + [length]
        k = max(range(len(edges) - 1), key=lambda j: edges[j + 1] - edges[j])
        at = len([x for x in known if x <= edges[k]])
        pos = [n for n, x in enumerate(xs) if x is not None]
        n = pos[at] if at < len(pos) else len(xs)
        keys.insert(n, C.SPACE)
        xs.insert(n, None)
    if run_len(cfg) > length + 0.5 and C.SPACE in keys:     # one too many: the condiment space takes the rest
        n = max(k for k, v in enumerate(keys) if v == C.SPACE)
        del keys[n]
        del xs[n]
    if not ret and "condiment" in keys:
        for _n in range(4):
            have = run_len(cfg)
            if have >= length - 0.5:
                break
            cfg = cfg.copy(prep_len=max(cfg.prep_len, L._width(cfg, "condiment")) + (length - have))
    return cfg, keys, xs


def adopt(parts, prepared=()):
    """The design of a station placed before the record, read back from the parts it placed. parts: [{"id", "key"
    (ODI Item key), "fam" (family name), "p": (x, y) feet, "z": feet above its level, "dir": (x, y) of the instance's
    local Y, "params": {name: inches}, "comment", "box": [lo x y z, hi x y z] inches in the family, "conns", "level"}].
    prepared: names of families prepared with Prepare Family (they stand for their items on their own).
    Returns {"cfg", "origin", "U", "V", "L", "level", "frames", "notes", "off"}; raises ValueError with the reason when
    it cannot be read."""
    notes = []
    tops = [p for p in parts if p.get("key") == "countertop" and (p.get("params") or {}).get("Counter Length")]
    if not tops:
        raise ValueError(u"it has no countertop to measure it by")
    if len(tops) > 2:
        raise ValueError(u"it has {0} countertops: only a straight run or an L can be read".format(len(tops)))
    cfg = L.Config()
    t0 = max(tops, key=lambda t: t["params"]["Counter Length"])
    pr = t0["params"]
    cfg.counter_d = float(pr.get("Counter Depth") or cfg.counter_d)
    cfg.counter_h = float(pr.get("Counter Top") or cfg.counter_h)
    cfg.top_t = float(pr.get("Counter Thickness") or cfg.top_t)
    cfg.top_mat = ([m for m in TOP_MATS if C.top_family(m) == t0.get("fam")] or [cfg.top_mat])[0]
    sp = [p for p in parts if p.get("key") == "backsplash"]
    cfg.splash_h = float((sp[0].get("params") or {}).get("Splash Height") or 0.0) if sp else 0.0
    cabs = [p for p in parts if (p.get("key") or u"").startswith("cabinet_")]
    if any((p.get("fam") or u"").split(u" D")[0].endswith(u" SS") for p in cabs):
        cfg.cab_mat = "steel"
    comments = [(p.get("comment") or u"")[len(COMMENT):] for p in parts if (p.get("comment") or u"").startswith(COMMENT)]
    for f, text in C.FINISH_NAMES.items():
        if any(c.startswith(text.split(u",")[0]) for c in comments):
            cfg.finish = f
    built = [p for p in parts if (p.get("comment") or u"") in (COMMENT + u"wall", COMMENT + u"half wall")]
    keys = set(p.get("key") for p in parts)
    cfg.lights = "pendant" if "pendant" in keys else "ceiling" if "downlight" in keys else "none"
    levels = [p.get("level") for p in parts if p.get("level") is not None]
    level = max(set(levels), key=levels.count) if levels else None
    machines = [p for p in parts if p.get("key") in C.EQUIP and C.EQUIP[p["key"]].mount in (C.COUNTER, C.INCOUNTER)]
    best = None
    for main in tops:
        fr = _top_frame(main)
        ownp = {}
        for p in machines:
            if p.get("fam") and p["fam"] != C.EQUIP[p["key"]].family and p["fam"] not in prepared:
                ownp[p["id"]] = _own_entry(p, fr.V)
        cfg.own = dict((p["key"], ownp[p["id"]]) for p in machines if p["id"] in ownp)
        Lm = float(main["params"]["Counter Length"])
        on = sorted([(x, p) for x, p in [(_on(fr, p, Lm, cfg.counter_d, ownp), p) for p in machines] if x is not None],
                    key=lambda t: t[0])
        mk, mx = [p["key"] for _x, p in on], [x for x, _p in on]
        used = set(p["id"] for _x, p in on)
        others = [t for t in tops if t is not main]
        cands = []
        if not others:
            cfg.backing = "half" if any(b["comment"].endswith(u"half wall") for b in built) else \
                "new" if built else "wall"
            c, mk2, mx2 = _fill(cfg, False, mk, mx, Lm)
            c, err = _fit(c, False, mk2, mx2)
            if err is not None:
                cands.append((err + abs(L.plan(c).L - Lm), c, []))
        else:
            ret = others[0]
            fr1 = _top_frame(ret)
            Lr = float(ret["params"]["Counter Length"])
            on1 = sorted([(x, p) for x, p in [(_on(fr1, p, Lr, cfg.counter_d, ownp), p) for p in machines
                                              if p["id"] not in used] if x is not None], key=lambda t: t[0])
            rk, rx = [p["key"] for _x, p in on1], [x for x, _p in on1]
            bk = _backings(built, fr, Lm, fr1, Lr)          # where a wall was built: behind which run
            for ell in ("in", "out"):
                for at in ("start", "end"):
                    c0 = cfg.copy(ell=ell, ell_at=at, backing=bk[0], ret_backing=bk[1] if bk[1] != bk[0] else None,
                                  order=list(mk), ret_order=list(rk))
                    probe = L.plan(c0.copy(ell_len=96.0))
                    if probe.ret is None:
                        continue
                    f1 = frames2(probe, (0.0, 0.0), (-fr.X[0], -fr.X[1]), fr.V)[1][1]
                    if f1.X[0] * fr1.X[0] + f1.X[1] * fr1.X[1] < 0.9 or f1.V[0] * fr1.V[0] + f1.V[1] * fr1.V[1] < 0.9:
                        continue
                    lens = []                              # the return lengths that give it about its countertop
                    for n in range(4, 41):
                        r = L.plan(c0.copy(ell_len=6.0 * n)).ret
                        if r is not None and -6.0 - FIT <= Lr - r.L <= 13.0 + FIT:
                            lens.append(6.0 * n)
                    for ln in lens:
                        c = c0.copy(ell_len=ln)
                        c, mk2, mx2 = _fill(c, False, mk, mx, Lm)
                        c = c.copy(order=mk2)
                        c, rk2, rx2 = _fill(c, True, rk, rx, Lr)
                        c = c.copy(ret_order=rk2)
                        c, e0 = _fit(c, False, mk2, mx2)
                        if e0 is None:
                            continue
                        c, e1 = _fit(c, True, rk2, rx2)
                        if e1 is None:
                            continue
                        st = L.plan(c)
                        if st.ret is None or abs(st.ret.L - Lr) > FIT or abs(st.L - Lm) > FIT:
                            continue
                        o = _origin_of(fr, st)
                        f1 = frames2(st, o, (-fr.X[0], -fr.X[1]), fr.V)[1][1]
                        d = math.hypot(f1.o[0] - fr1.o[0], f1.o[1] - fr1.o[1]) / IN
                        if d <= 2.0 * FIT:
                            cands.append((d + e0 + e1, c, []))
                            if d + e0 + e1 <= MOVED:       # as placed: nothing better to find
                                break
        for score, c, nn in cands:
            if best is None or score < best[0]:
                best = (score, c, fr, nn)
    if best is None:
        raise ValueError(u"no design of this tool puts its countertops where they are")
    score, cfg, fr, nn = best
    st = L.plan(cfg)
    if abs(st.L - float(_main_top(tops, fr)["params"]["Counter Length"])) > 0.5:
        notes.append(u"It is read as {0} long; it was placed {1} long".format(
            C.fmt_ft_in(st.L), C.fmt_ft_in(float(_main_top(tops, fr)["params"]["Counter Length"]))))
    if cfg.own:
        notes.append(u"Your own families stand in for: " + u", ".join(
            u"{0} ({1})".format(C.EQUIP[k].short, o["name"]) for k, o in sorted(cfg.own.items())))
    notes.append(u"Read from the model: the walk order is taken from left to right, the floor sink and the filter "
                 u"where the design puts them")
    o = _origin_of(fr, st)
    U = (-fr.X[0], -fr.X[1])
    return {"cfg": cfg, "origin": [o[0], o[1], 0.0], "U": [U[0], U[1], 0.0], "V": [fr.V[0], fr.V[1], 0.0],
            "L": st.L, "level": level, "frames": frames2(st, o, U, fr.V), "notes": notes + nn, "off": score}


def _backings(built, fr, Lm, fr1, Lr):
    """(main run, return) backing of an L from the walls built with it: "new" or "half" behind the run a wall stands
    behind, "wall" (the finish on one that was there) where none was built."""
    out = ["wall", "wall"]
    for b in built:
        kind = "half" if (b.get("comment") or u"").endswith(u"half wall") else "new"
        x, y = fr.local(b["p"])
        x1, y1 = fr1.local(b["p"])
        if -24.0 <= x <= Lm + 24.0 and -24.0 <= y <= 0.0:
            out[0] = kind
        elif -24.0 <= x1 <= Lr + 24.0 and -24.0 <= y1 <= 0.0:
            out[1] = kind
    return tuple(out)


def _main_top(tops, fr):
    return min(tops, key=lambda t: abs(_top_frame(t).o[0] - fr.o[0]) + abs(_top_frame(t).o[1] - fr.o[1]))


def _origin_of(fr, st):
    """The wall line's origin (feet) for the main run whose frame is fr (as placed, finish included)."""
    cfg = st.cfg
    off = C.FINISH_T[cfg.finish] if cfg.backing == "wall" else 0.0
    U = (-fr.X[0], -fr.X[1])
    return (fr.o[0] - U[0] * st.L * IN - fr.V[0] * off * IN, fr.o[1] - U[1] * st.L * IN - fr.V[1] * off * IN)


def pair(st, frames, parts):
    """{rules.tag: (element id, (x, y, z))} for the record of a station read back: each item of the design, the
    nearest placed part of its kind within NEAR, or the only one of its kind left wherever it stands. Its place is
    where the design puts it, so Check shows what stands elsewhere as moved, and Update puts it there. An item with no
    part is recorded as taken out (id -1)."""
    out = {}
    free = list(parts)
    for g, fr in frames:
        for i in g.items:
            if i.eq.family is None:
                continue
            x, y, _z, _f = base_of(st, i) if g is st else base_of(g, i)
            o = OWN.of(st.cfg, i.key) if i.eq.mount == C.COUNTER else None
            if o:
                dx, dy, _dz = OWN.offset(o)
                x, y = x + dx, y + dy
            p = fr.at(x, y)
            near = [q for q in free if q.get("key") == i.key]
            q = min(near, key=lambda q: math.hypot(q["p"][0] - p[0], q["p"][1] - p[1])) if near else None
            if q is not None and (len(near) == 1 or math.hypot(q["p"][0] - p[0], q["p"][1] - p[1]) <= NEAR * IN):
                free.remove(q)
                out[R.tag(i)] = (q["id"], (p[0], p[1], q.get("pz", 0.0)))
            else:
                out[R.tag(i)] = (-1, (p[0], p[1], 0.0))
    return out
