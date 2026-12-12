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
