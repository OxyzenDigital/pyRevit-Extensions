# -*- coding: utf-8 -*-
"""Arranging the counter by hand: what stands along it is one list of keys in the order a customer walks it
(Config.order), and with an L a second one for the return (Config.ret_order). Every function here takes a Config and
returns a Result with a new Config; none changes its input. A place is layout.Inst.sel: the index in the main run's
list, or (1, index) on the return. Pure Python.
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
    return sum(o.count(key) for o in L.legs_order(cfg))


def _at(sel):
    """(leg, slot) of a place."""
    if isinstance(sel, (tuple, list)):
        return (1 if sel[0] else 0), sel[1]
    return 0, sel


def _sel(leg, slot):
    return (1, slot) if leg else slot


def _orders(cfg):
    return [list(o) for o in L.legs_order(cfg)]


def _with(cfg, orders, leg=None, order=None):
    """A Config with these orders; with an L both runs are arranged by hand from here on."""
    if leg is not None:
        orders = list(orders)
        orders[leg] = order
    return cfg.copy(order=list(orders[0]), ret_order=list(orders[1]) if cfg.ell else None)


def _good(orders, leg, slot):
    return slot is not None and not isinstance(slot, (tuple, list)) and 0 <= slot < len(orders[leg])


def move(cfg, slot, d):
    """The item changes places with its neighbour. d: -1 toward the left as the customer faces the counter, +1 right.
    At the corner of an L it goes round it, to the end of the other run."""
    leg, slot = _at(slot)
    orders = _orders(cfg)
    order = orders[leg]
    if not _good(orders, leg, slot):
        return Result(cfg, None, u"Click an item first.", False)
    step = d if cfg.flow != "rl" else -d
    to = slot + step
    if not 0 <= to < len(order):
        walk = [1, 0] if L.ret_first(cfg) else [0, 1]
        k = walk.index(leg) + (1 if step > 0 else -1)
        if not cfg.ell or not 0 <= k < 2:
            return Result(cfg, _sel(leg, slot), u"{0} is at the end of the counter.".format(name(order[slot])), False)
        other = walk[k]
        key = order.pop(slot)
        if step > 0:
            orders[other].insert(0, key)
            to = 0
        else:
            orders[other].append(key)
            to = len(orders[other]) - 1
        return Result(_with(cfg, orders), _sel(other, to), u"{0} went round the corner to the {1}.".format(
            name(key), u"return" if other else u"main run"))
    order[slot], order[to] = order[to], order[slot]
    return Result(_with(cfg, orders), _sel(leg, to),
                  u"{0} and {1} changed places.".format(name(order[to]), name(order[slot])))


def add(cfg, key, after=None):
    """One more of a kind: beside the others of its kind, or where the usual order has it. after: a slot to put it
    behind instead."""
    orders = _orders(cfg)
    eq = C.EQUIP[key]
    if count(cfg, key) >= C.MAX_OF_A_KIND:
        return Result(cfg, None, u"{0} of a kind is the most.".format(C.MAX_OF_A_KIND), False)
    leg, after = _at(after)
    if after is not None and _good(orders, leg, after):
        order = orders[leg]
        at = after + 1
    else:
        leg = 1 if (key in orders[1] and key not in orders[0]) else 0     # beside the others of its kind
        order = orders[leg]
        same = [n for n, k in enumerate(order) if k == key]
        before = [n for n, k in enumerate(order) if C.EQUIP[k].rank <= eq.rank]
        at = (same[-1] + 1) if same else ((before[-1] + 1) if before else 0)
    order.insert(at, key)
    return Result(_with(cfg, orders), _sel(leg, at), u"{0} added{1}. Click it and use the arrows to move it.".format(
        eq.short, u" on the return" if leg else u""))


def remove(cfg, slot=None, key=None):
    """Takes out the item in a slot, or the last one of a kind."""
    orders = _orders(cfg)
    leg, slot = _at(slot)
    if slot is None and key is not None:
        for leg in ([0, 1] if L.ret_first(cfg) else [1, 0]):           # the last a customer comes to
            got = [n for n, k in enumerate(orders[leg]) if k == key]
            if got:
                slot = got[-1]
                break
    if not _good(orders, leg, slot):
        return Result(cfg, None, u"Nothing to take out.", False)
    k = orders[leg].pop(slot)
    return Result(_with(cfg, orders), None, u"{0} taken out.".format(name(k)))


def swap(cfg, slot, key):
    """Another kind of machine in the same place."""
    orders = _orders(cfg)
    sel = slot
    leg, slot = _at(slot)
    if not _good(orders, leg, slot) or key not in C.EQUIP:
        return Result(cfg, sel, u"", False)
    old = orders[leg][slot]
    if old == key:
        return Result(cfg, sel, u"", False)
    orders[leg][slot] = key
    return Result(_with(cfg, orders), sel, u"{0} in place of {1}.".format(name(key), name(old)))


def auto(cfg):
    """The usual order again: cups, hot drinks, cold drinks, condiments, lids, trash, food. Kinds stay together and
    keep the order they had among themselves."""
    main, ret = _orders(cfg)
    order = (ret + main) if L.ret_first(cfg) else (main + ret)        # as a customer walks both runs
    first = {}
    for n, k in enumerate(order):
        first.setdefault(k, n)
    new = sorted(order, key=lambda k: (C.EQUIP[k].rank, first[k]))
    out = cfg.copy(order=new, ret_order=None)                         # an L shares them out again
    if L.legs_order(out) == L.legs_order(cfg):
        return Result(cfg, None, u"It is in the usual order already.", False)
    return Result(out, None, u"Back in the order a customer uses them: cups, hot, cold, condiments, lids, trash, food.")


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
