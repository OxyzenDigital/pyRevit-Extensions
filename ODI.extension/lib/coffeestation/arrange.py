# -*- coding: utf-8 -*-
"""Arranging the counter by hand: what stands along it is one list of keys in the order a customer walks it
(Config.order). Every function here takes a Config and returns a Result with a new Config; none changes its input.
A slot is an index in that list (layout.Inst.slot). Pure Python.
"""

from coffeestation import catalog as C
from coffeestation import layout as L
from coffeestation import own as OWN


class Result(object):
    def __init__(self, cfg, sel=None, text=u"", ok=True):
        self.cfg, self.sel, self.text, self.ok = cfg, sel, text, ok


def name(key):
    return C.EQUIP[key].short


def count(cfg, key):
    return L.order_of(cfg).count(key)


def _with(cfg, order):
    return cfg.copy(order=list(order))


def move(cfg, slot, d):
    """The item changes places with its neighbour. d: -1 toward the left as the customer faces the counter, +1 right."""
    order = L.order_of(cfg)
    if slot is None or not 0 <= slot < len(order):
        return Result(cfg, None, u"Click an item first.", False)
    to = slot + (d if cfg.flow != "rl" else -d)
    if not 0 <= to < len(order):
        return Result(cfg, slot, u"{0} is at the end of the counter.".format(name(order[slot])), False)
    order[slot], order[to] = order[to], order[slot]
    return Result(_with(cfg, order), to, u"{0} and {1} changed places.".format(name(order[to]), name(order[slot])))


def add(cfg, key, after=None):
    """One more of a kind: beside the others of its kind, or where the usual order has it. after: a slot to put it
    behind instead."""
    order = L.order_of(cfg)
    eq = C.EQUIP[key]
    if order.count(key) >= C.MAX_OF_A_KIND:
        return Result(cfg, None, u"{0} of a kind is the most.".format(C.MAX_OF_A_KIND), False)
    if after is not None and 0 <= after < len(order):
        at = after + 1
    else:
        same = [n for n, k in enumerate(order) if k == key]
        before = [n for n, k in enumerate(order) if C.EQUIP[k].rank <= eq.rank]
        at = (same[-1] + 1) if same else ((before[-1] + 1) if before else 0)
    order.insert(at, key)
    return Result(_with(cfg, order), at, u"{0} added. Click it and use the arrows to move it.".format(eq.short))


def remove(cfg, slot=None, key=None):
    """Takes out the item in a slot, or the last one of a kind."""
    order = L.order_of(cfg)
    if slot is None and key is not None:
        got = [n for n, k in enumerate(order) if k == key]
        slot = got[-1] if got else None
    if slot is None or not 0 <= slot < len(order):
        return Result(cfg, None, u"Nothing to take out.", False)
    k = order.pop(slot)
    return Result(_with(cfg, order), None, u"{0} taken out.".format(name(k)))


def swap(cfg, slot, key):
    """Another kind of machine in the same place."""
    order = L.order_of(cfg)
    if slot is None or not 0 <= slot < len(order) or key not in C.EQUIP:
        return Result(cfg, slot, u"", False)
    old = order[slot]
    if old == key:
        return Result(cfg, slot, u"", False)
    order[slot] = key
    return Result(_with(cfg, order), slot, u"{0} in place of {1}.".format(name(key), name(old)))


def auto(cfg):
    """The usual order again: cups, hot drinks, cold drinks, condiments, lids, trash, food. Kinds stay together and
    keep the order they had among themselves."""
    order = L.order_of(cfg)
    first = {}
    for n, k in enumerate(order):
        first.setdefault(k, n)
    new = sorted(order, key=lambda k: (C.EQUIP[k].rank, first[k]))
    if new == order:
        return Result(cfg, None, u"It is in the usual order already.", False)
    return Result(_with(cfg, new), None, u"Back in the order a customer uses them: cups, hot, cold, condiments, lids, "
                                         u"trash, food.")


def describe(st, inst):
    """One line about a placed item: its size and what it needs."""
    eq = inst.eq
    if eq.mount == C.SPACE:
        return u"{0}: {1} of clear counter. {2}".format(inst.name, C.fmt_ft_in(inst.s1 - inst.s0), eq.ref)
    need = []
    if eq.powered:
        need.append(u"{0:g} kW {1} V".format(eq.kw, eq.volts if eq.volts <= 120 else 208))
    if eq.cw:
        need.append(u"cold water " + C.fmt_pipe(eq.cw))
    if eq.drain:
        need.append(u"drain " + C.fmt_pipe(eq.drain))
    o = OWN.of(st.cfg, inst.key)
    return u"{0}{6}: {1:g} x {2:g} x {3:g} in{4}. {5}".format(
        inst.name, round(inst.w, 1), round(inst.d, 1), round(inst.h, 1),
        (u"; " + u", ".join(need)) if need else u"; no utilities", eq.ref,
        u" (your family {0})".format(o["name"]) if o else u"")
