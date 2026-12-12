# -*- coding: utf-8 -*-
"""The record of a placed counter space: what the window needs to open it again, check it against the model and
update it in place. Kept in the model as JSON (builder.py stores and finds it). Pure Python.

    {"v": 1, "unit": "CT-1A2B3C", "cfg": {Config}, "opts": {what was drawn},
     "origin": [x, y, z], "U": [x, y, z], "V": [x, y, z],     the main wing's frame as placed (feet)
     "level": id, "L": inches,                                the main run as placed
     "items": {"wing|key|number": [element id, x, y, z]}}     where every piece was put (feet)

It also holds the proposals: what a counter space usually has that this design leaves out, each with the change
that puts it back (the window offers them; Update builds them).
"""

import math

from commkitchen.rules import Check
from counterspace import catalog as C
from counterspace import layout as L

VERSION = 1
MOVED = 0.5                  # inches a piece may be off before it counts as moved by hand
OPTS = ("circuits", "clearances", "panel")
G_MODEL = u"Model"
G_PROPOSE = u"Proposed"


def tag(wing, key, k):
    return u"{0}|{1}|{2}".format(wing, key, k)


class Counter(object):
    """Numbers the pieces of one kind in one wing in the order they are placed (builder._place_all's order)."""

    def __init__(self):
        self.n = {}

    def next(self, wing, key):
        k = self.n.get((wing, key), 0) + 1
        self.n[(wing, key)] = k
        return tag(wing, key, k)


def items_of(wings):
    """[(tag, name)] of every piece the wings place, in the builder's order: bases, tops, parts."""
    out = []
    cnt = Counter()
    for w, wg in enumerate(wings):
        sp = getattr(wg, "sp", wg)
        pre = u"Second wing: " if w else u""
        for b in sp.bases:
            out.append((cnt.next(w, b.kind), pre + C.BASE_NAMES[b.kind]))
        for _t in sp.tops:
            out.append((cnt.next(w, "countertop"), pre + u"Countertop"))
        for p in sp.parts:
            out.append((cnt.next(w, p.key), pre + p.name))
    return out


def pack(cfg, opts, origin, U, V, level_id, length, uid, items):
    """items: {tag: (element id, (x, y, z))}; origin, U, V: 3 floats each."""
    d = dict((k, v) for k, v in cfg.__dict__.items())
    d["wing"] = "main"
    return {"v": VERSION, "unit": uid, "cfg": d,
            "opts": dict((k, getattr(opts, k, None)) for k in OPTS),
            "origin": [float(c) for c in origin], "U": [float(c) for c in U], "V": [float(c) for c in V],
            "level": int(level_id), "L": float(length),
            "items": dict((t, [int(i)] + [float(c) for c in p]) for t, (i, p) in items.items())}


def good(rec):
    return isinstance(rec, dict) and rec.get("v") == VERSION and isinstance(rec.get("cfg"), dict) and \
        all(isinstance(rec.get(k), list) and len(rec[k]) == 3 for k in ("origin", "U", "V"))


def config(rec):
    """The design as it was placed. What a later version no longer knows is left out."""
    cfg = L.Config()
    for k, v in rec["cfg"].items():
        if hasattr(cfg, k):
            setattr(cfg, k, v)
    cfg.wing = "main"
    return cfg.copy()


def origin_for(rec, length):
    """The origin (the customers' right end) of a main run `length` inches long that takes the place of the recorded
    one: the corner of an L stays where it is (an L's corner is at the left end, x = 0; an inverted L's at the
    origin); otherwise the right end stays."""
    o, u = rec["origin"], rec["U"]
    old = float(rec.get("L") or length)
    if (rec.get("cfg") or {}).get("shape") == "L":
        d = (old - float(length)) / 12.0
        return [o[k] + u[k] * d for k in range(3)]
    return list(o)


def ids(rec):
    """{tag: element id} of the pieces as placed."""
    return dict((t, v[0]) for t, v in (rec.get("items") or {}).items())


def compare(rec, now):
    """Checks (group Model) of a placed counter space against the model. now: {element id: (x, y, z) feet, or None
    when it is no longer there}."""
    names = dict(items_of(L.plan_all(config(rec))))
    gone, moved = [], []
    for t, v in sorted((rec.get("items") or {}).items()):
        name = names.get(t, t.split(u"|")[1])
        p = now.get(v[0], now.get(str(v[0])))
        if p is None:
            gone.append(name)
            continue
        d = 12.0 * sum((p[k] - v[1 + k]) ** 2 for k in range(3)) ** 0.5
        if d > MOVED:
            moved.append((name, d))
    out = [Check(not gone, u"Model", u"Everything that was placed is still in the model" if not gone else
                 u"Taken out of the model since it was placed: " + _list(gone) + u". Update puts it back",
                 "warn", group=G_MODEL),
           Check(not moved, u"Model", u"Everything stands where it was placed" if not moved else
                 u"Moved by hand in the model: " + _list([u"{0} ({1})".format(n, C.fmt_ft_in(round(d * 2.0) / 2.0))
                                                          for n, d in moved]) +
                 u". Update puts it back where the design has it", "warn", group=G_MODEL)]
    ad = rec.get("adopted")
    if ad:
        m, p, d = ad.get("matched", 0), ad.get("placed", 0), ad.get("design", 0)
        out.append(Check(m == p == d, u"Model", u"Placed before records were kept: its design was read back from its "
                         u"pieces ({0} of the {1} placed match it{2}). Check the design before Update{3}".format(
                             m, p, u"" if d == m else u"; it has {0} more".format(d - m),
                             u"" if m == p else u": the pieces it does not explain are taken out by Update"),
                         "warn" if m != p or d != m else "info", group=G_MODEL))
    return out


def _list(names):
    count = {}
    for n in names:
        count[n] = count.get(n, 0) + 1
    out = [(u"{0} x{1}".format(n, k) if k > 1 else n) for n, k in sorted(count.items())]
    return u", ".join(out[:8]) + (u" and {0} more".format(len(out) - 8) if len(out) > 8 else u"")


# ---------------------------------------------------------------------------------------------------------------------
# Proposals: what is missing, and the usual option for it
# ---------------------------------------------------------------------------------------------------------------------
class Proposal(object):
    def __init__(self, key, text, changes, keys=()):
        self.key, self.text, self.changes, self.keys = key, text, dict(changes), list(keys)

    def check(self):
        c = Check(False, u"Practice", self.text, "warn", keys=self.keys, group=G_PROPOSE)
        c.proposal = self
        return c


def proposals(cfg):
    """[Proposal]: what a counter space of this store usually has that the design leaves out, and the usual option.
    The user takes each one or not; none is applied without being asked."""
    f = C.format_for(cfg.store_sf)
    out = []

    def add(key, text, changes, keys=()):
        out.append(Proposal(key, text, changes, keys))
    if not cfg.ceiling:
        add("ceiling", u"No ceiling over the counter and the customers' floor: the usual is one at 9 ft",
            {"ceiling": True, "clg_h": max(cfg.clg_h, 108.0)})
    if cfg.lighting == "none":
        add("lighting", u"No lights over the counter: the usual is LED pendants about every 4 ft, hung to 7 ft",
            {"lighting": "pendant"})
    if not cfg.shelf_light:
        add("shelf_light", u"No light over the back bar's shelving: the usual is an LED valance over each section",
            {"shelf_light": True}, ["tobacco", "slat", "novelty"])
    if not cfg.cameras:
        add("cameras", u"No cameras: the usual is a dome over each register and one on the back bar and the safe",
            {"cameras": True})
    if not cfg.ledge and cfg.counter_h < C.LEDGE_H - 2.0:
        add("ledge", u"No ledge at the registers: the usual is a 42 in ledge on the customers' side",
            {"ledge": True}, ["pos"])
    if not cfg.safe:
        add("safe", u"No drop safe: the usual is one in the back bar behind the first register", {"safe": True})
    if not cfg.gate and cfg.shape not in C.L_SHAPES:
        add("gate", u"No staff gate: the usual is a 36 in gate at the open end of the aisle", {"gate": True})
    if not cfg.auto:
        if int(cfg.n_reg) < f.registers:
            add("n_reg", u"{0} register(s): a {1} store usually has {2}".format(cfg.n_reg, f.name.lower(),
                                                                                f.registers),
                {"n_reg": f.registers}, ["pos"])
        if int(cfg.n_tobacco) < f.tobacco:
            add("n_tobacco", u"{0} tobacco section(s): a {1} store usually has {2}".format(
                cfg.n_tobacco, f.name.lower(), f.tobacco), {"n_tobacco": f.tobacco}, ["tobacco"])
        if cfg.queue < f.queue - 0.01:
            add("queue", u"{0} clear in front: a {1} store usually keeps {2}".format(
                C.fmt_ft_in(cfg.queue), f.name.lower(), C.fmt_ft_in(f.queue)), {"queue": f.queue}, ["queue"])
        if cfg.aisle < f.aisle - 0.01:
            add("aisle", u"A {0} cashiers' aisle: a {1} store usually has {2}".format(
                C.fmt_ft_in(cfg.aisle), f.name.lower(), C.fmt_ft_in(f.aisle)), {"aisle": f.aisle}, ["aisle"])
    if cfg.shape in C.L_SHAPES and 0.01 < cfg.offset < C.AISLE_ONE:
        add("offset", u"An opening under 36 in between the wings: the usual is to join them", {"offset": 0.0},
            ["gap"])
    return out


def apply(cfg, props):
    """A copy of cfg with the proposals' changes made."""
    c = cfg.copy()
    for p in props:
        for k, v in p.changes.items():
            setattr(c, k, v)
    return c


# ---------------------------------------------------------------------------------------------------------------------
# Adopting a counter space placed before records were kept: its design read back from the placed pieces
# ---------------------------------------------------------------------------------------------------------------------
NEAR = 12.0                  # inches: a placed piece this close to where a design has one of its kind is that piece
MISS = 2.0                   # the score of a piece the design has and the model has not, or the other way round


def key_of_family(name):
    """The kind of piece a Counter Space family is, from its name (for a piece placed without its key), or None."""
    from counterspace import famspecs as F
    fams = [(f, k) for k, f in F.BASE_FAMILY.items()]
    fams += [(it.family, k) for k, it in C.ITEMS.items() if getattr(it, "family", None)]
    if isinstance(getattr(F, "SIZED", None), dict):
        fams += [(f, k) for k, f in F.SIZED.items()]
    fams += [(C.top_family(m), "countertop") for m, _t in C.TOPS]
    best = None
    for f, k in fams:
        if (name == f or name.startswith(f + u" ")) and (best is None or len(f) > len(best[0])):
            best = (f, k)
    return best[1] if best else None


def expected(wings):
    """[(tag, key, family name, x, y, z)] of every piece the wings place, in the main wing's frame (inches), in the
    builder's order."""
    from counterspace import famspecs as F
    out = []
    cnt = Counter()
    for w, wg in enumerate(wings):
        sp = getattr(wg, "sp", wg)
        tm = getattr(wg, "to_main", lambda x, y: (x, y))
        for b in sp.bases:
            x, y = tm(b.x, b.y0)
            out.append((cnt.next(w, b.kind), b.kind, F.base_name(b), x, y, 0.0))
        for t in sp.tops:
            x, y = tm((t.x0 + t.x1) / 2.0, t.y0)
            out.append((cnt.next(w, "countertop"), "countertop", C.top_family(sp.cfg.top_mat), x, y, 0.0))
        for p in sp.parts:
            x, y = tm(*p.origin)
            out.append((cnt.next(w, p.key), p.key, F.part_name(p), x, y, p.z0))
    return out


def anchor(exp):
    """(x, y) of the main wing's leftmost back bar base, where a model's pieces are measured from."""
    back = [e for e in exp if e[0].startswith(u"0|") and e[1].startswith("back")]
    if not back:
        return None
    e = min(back, key=lambda e: e[3])
    return e[3], e[4]


def score(exp, model):
    """(how far the design is from the model, {tag: index in model}). model: [(key, family name, x, y)] measured
    from the main wing's leftmost back bar base, in the main wing's frame (inches)."""
    a = anchor(exp)
    if a is None:
        return 1e9, {}
    free = {}
    for i, m in enumerate(model):
        free.setdefault(m[0], []).append(i)
    cost, match = 0.0, {}
    for t, key, name, x, y, _z in exp:
        x, y = x - a[0], y - a[1]
        best, bd = None, NEAR
        for i in free.get(key, ()):
            d = ((model[i][2] - x) ** 2 + (model[i][3] - y) ** 2) ** 0.5
            if d < bd:
                best, bd = i, d
        if best is None:
            cost += MISS
            continue
        free[key].remove(best)
        match[t] = best
        cost += bd / NEAR + (0.0 if model[best][1] == name else 0.5)
    cost += MISS * sum(len(v) for v in free.values())
    return cost, match


def _counts(model):
    n = {}
    for m in model:
        n[m[0]] = n.get(m[0], 0) + 1
    return n


def first_guess(model, shape="straight", ceiling=False, clg_h=None):
    """The design the placed pieces' kinds suggest, before their places are looked at."""
    n = _counts(model)
    cfg = L.Config(auto=False, shape=shape)
    cfg.n_reg = max(1, n.get("pos", 0))
    cfg.n_tobacco = n.get("tobacco", 0)
    cfg.food = "service" if (n.get("hand_sink") or n.get("back_sink")) else ("case" if n.get("food_case") else "none")
    cfg.drive = "back" if n.get("dt_pos") else "none"
    cfg.safe = bool(n.get("back_safe"))
    cfg.gate = bool(n.get("gate"))
    cfg.ledge = bool(n.get("ledge"))
    cfg.cameras = bool(n.get("camera"))
    cfg.glazing = bool(n.get("glazing"))
    cfg.shelf_light = bool(n.get("shelf_light"))
    cfg.lighting = "pendant" if n.get("pendant") else ("panel" if n.get("panel") else "none")
    cfg.back_shelf = "slat" if n.get("slat") else "case"
    cfg.ceiling = bool(ceiling)
    if clg_h:
        cfg.clg_h = float(clg_h)
    return cfg


def _plan(cfg):
    try:
        ws = L.plan_all(cfg)
        return ws, score(expected(ws), _model[0])
    except Exception:
        return None, (1e9, {})


_model = [None]


def guess(model, shape="straight", ceiling=False, clg_h=None, passes=2):
    """(Config, wings, cost, {tag: index in model}): the design that best explains the placed pieces. Each setting
    in turn is tried at every value it can take, the best kept; twice over."""
    _model[0] = model
    cfg = first_guess(model, shape, ceiling, clg_h)
    ws, (cost, match) = _plan(cfg)
    fmts = sorted(set((f.bins, f.queue, f.aisle) for f in C.FORMATS))
    dims = [("food", [k for k, _t in C.FOODS]), ("drive", [k for k, _t in C.DRIVES]),
            ("gate_end", [k for k, _t in C.GATE_ENDS]), ("closed_end", [k for k, _t in C.ENDS]),
            (("counter_d", "aisle"), [(d, a) for d in C.DEPTHS for a in sorted(set([36.0, 42.0, 48.0] +
                                                                                 [f[2] for f in fmts]))]),
            (("closed_end", "counter_d"), [(e, d) for e, _t in C.ENDS for d in C.DEPTHS]),
            ("queue", sorted(set([48.0, 60.0] + [f[1] for f in fmts]))),
            ("lottery_bins", sorted(set(f[0] for f in fmts))),
            ("under_set", [k for k, _t in C.BASES]), ("under_lotto", [k for k, _t in C.BASES]),
            ("under_disp", [k for k, _t in C.BASES]), ("top_mat", [k for k, _t in C.TOPS]),
            ("back_shelf", [k for k, _t in C.BACK_SHELVES]), ("lighting", [k for k, _t in C.LIGHTINGS]),
            ("safe", [False, True]), ("gate", [False, True]), ("ledge", [False, True]),
            ("shelf_light", [False, True]), ("cameras", [False, True]), ("glazing", [False, True])]
    if shape in C.L_SHAPES:
        w2s = [0.0] + [96.0 + 6.0 * k for k in range(40)]
        dims += [("offset", [0.0, 36.0, 42.0, 48.0, 60.0]), ("wing2", w2s),
                 (("food", "wing2"), [(f, w) for f, _t in C.FOODS for w in w2s])]
    for _p in range(passes):
        cfg, ws, cost, match = _longer(cfg, ws, cost, match)
        for attr, values in dims:
            names = attr if isinstance(attr, tuple) else (attr,)
            for v in values:
                vs = v if isinstance(attr, tuple) else (v,)
                if all(getattr(cfg, a) == x for a, x in zip(names, vs)):
                    continue
                c = cfg.copy()
                for a, x in zip(names, vs):
                    setattr(c, a, x)
                w2, (k2, m2) = _plan(c)
                if w2 is not None and k2 < cost - 1e-6:
                    cfg, ws, cost, match = c, w2, k2, m2
        cfg, ws, cost, match = _longer(cfg, ws, cost, match)
    _model[0] = None
    return cfg, ws, cost, match


def _longer(cfg, ws, cost, match):
    """A run longer than its pieces need (the line it was placed on was longer): every length up to 30 ft more, with
    the gate at either end (the end the room left over goes to)."""
    start = cfg
    for end, _t in C.GATE_ENDS:
        c0 = start.copy(gate_end=end, length=None)
        try:
            w0 = L.plan_all(c0)
        except Exception:
            continue
        base = math.ceil(w0[0].sp.L / 6.0 - 1e-9) * 6.0     # the layout keeps a length to 6 in
        for k in range(0, 62):
            c = c0.copy(length=None if k == 0 else base + 6.0 * k)
            w2, (k2, m2) = _plan(c)
            if w2 is not None and k2 < cost - 1e-6:
                cfg, ws, cost, match = c, w2, k2, m2
    return cfg, ws, cost, match
