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
