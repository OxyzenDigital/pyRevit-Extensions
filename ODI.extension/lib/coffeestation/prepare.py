# -*- coding: utf-8 -*-
"""Prepare Family for the coffee station: a vendor family prepared with the Kitchens > Prepare Family button stands for
a coffee station item, machines and base cabinets alike. The process and the records are odishared.prepfamily's
(_Resources/Standards/standards.json, shared with the kitchen); the coffee station's records have their keys prefixed
"cs." so a kitchen item of the same name keeps its own. (records(), own_entries() and cabinets() are pure Python.)"""

from coffeestation import catalog as C
from coffeestation import own as OWN

PREFIX = u"cs."
CAB = u"cab_"
CAB_KINDS = ("doors", "drawers", "trash")          # the cabinets a vendor family can stand for
TITLE = u"Coffee station: "


def items():
    """[(record key, label)] of what a family can be prepared as."""
    out = [(PREFIX + k, TITLE + e.label) for k, e in sorted(C.EQUIP.items(), key=lambda t: t[1].label)
           if e.mount == C.COUNTER]
    out += [(PREFIX + CAB + k, TITLE + C.CAB_KINDS[k] + u" (sized to each bay when it has a width parameter)")
            for k in CAB_KINDS]
    return out


def is_key(key):
    return (key or u"").startswith(PREFIX)


def records(data):
    """{coffee station key: record} out of the standards (prepfamily.load)."""
    return dict((k[len(PREFIX):], r) for k, r in (data or {}).items() if is_key(k) and r.get("family"))


def own_entries(data, folder):
    """{equipment key: Config.own entry} of the prepared machines. The record has the size with the turn in it; the
    family is placed by its real box (builder), so the box here only says how large it is."""
    import os
    out = {}
    for k, r in records(data).items():
        eq = C.EQUIP.get(k)
        if eq is None or eq.mount != C.COUNTER:
            continue
        try:
            w, d, h = float(r["w"]), float(r["d"]), float(r["h"])
        except Exception:
            continue
        o = OWN.entry(os.path.join(folder, r.get("file", u"")), [-w / 2.0, -d, 0.0, w / 2.0, 0.0, h])
        o["name"], o["rec"] = r["family"], r
        out[k] = o
    return out


def cabinets(data):
    """{cabinet kind: record} of the prepared cabinets."""
    return dict((k[len(CAB):], r) for k, r in records(data).items() if k.startswith(CAB) and k[len(CAB):] in CAB_KINDS)


def guess(sym):
    """The coffee station item a family was prepared as, or None."""
    from odishared import prepfamily as PF
    k = PF.item_of(sym)
    return k if is_key(k) else None
