# -*- coding: utf-8 -*-
"""Arranging the counter by hand: what stands along it is one list of keys in the order a customer walks it
(Config.order), and with an L a second one for the return (Config.ret_order). Every function here takes a Config and
returns a Result with a new Config; none changes its input. A place is layout.Inst.sel: the index in the main run's
list, or (1, index) on the return. Pure Python.
"""

from coffeestation import catalog as C
from coffeestation import layout as L
from coffeestation import own as OWN
from coffeestation import rules as R

STEP = 1.0                   # a move by the inch (Shift)


class Result(object):
    """fix: (button text, {Config attribute: value}) of the change that would let a refused move through."""

    def __init__(self, cfg, sel=None, text=u"", ok=True, fix=None):
        self.cfg, self.sel, self.text, self.ok, self.fix = cfg, sel, text, ok, fix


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


def _with(cfg, orders, leg=None, order=None, gaps=None):
    """A Config with these orders; with an L both runs are arranged by hand from here on. gaps: [main, return] as
    moved by the inch (None: as they were)."""
    if leg is not None:
        orders = list(orders)
        orders[leg] = order
    c = cfg.copy(order=list(orders[0]), ret_order=list(orders[1]) if cfg.ell else None)
    if gaps is not None:
        c.gaps = gaps[0] if gaps[0] and any(gaps[0]) else None
        c.ret_gaps = gaps[1] if cfg.ell and gaps[1] and any(gaps[1]) else None
    return c


def _gaps(cfg, orders):
    """[main, return]: the gaps moved by the inch, one more than the items of each run."""
    out = []
    for g, o in zip((cfg.gaps, cfg.ret_gaps if cfg.ell else None), orders):
        ok = g is not None and len(g) == len(o) + 1
        out.append([float(v) for v in g] if ok else [0.0] * (len(o) + 1))
    return out


def _run(cfg, leg):
    """The Config of one run."""
    return L.ret_cfg(cfg) if leg else cfg


def broken(old, new, who):
    """Why a move from old to new is refused, as (text, fix), or None when it breaks no rule: the return or the wall
    has no room for it, or a check that was met fails."""
    a, b = L.plan(old), L.plan(new)
    if b.ret is not None and b.ret.L > b.ret.want + 0.01 and (a.ret is None or b.ret.L > a.ret.L + 0.01):
        need = R.return_length(b)
        return (u"{0} stays where it is: the return is {1} and would have to be {2}.".format(
            who, C.fmt_ft_in(new.ell_len), C.fmt_ft_in(need)),
            (u"Make the return {0} longer".format(C.fmt_ft_in(need - new.ell_len)), {"ell_len": need}))
    if new.max_len and b.L > new.max_len + 0.01 and b.L > a.L + 0.01:
        return (u"{0} stays where it is: the counter would be {1} long and the wall has {2}.".format(
            who, C.fmt_ft_in(b.L), C.fmt_ft_in(new.max_len)), None)

    def failing(st):
        n = {}
        for c in R.check(st):
            if c.severity == "fail" and not c.ok:
                n.setdefault((c.group, c.ref), []).append(c)       # on either run: an item may change runs
        return n
    was, now = failing(a), failing(b)
    for k in sorted(now):
        if len(now[k]) > len(was.get(k, ())):
            return u"{0} stays where it is. {1}".format(who, now[k][-1].text), None
    return None


def _refused(cfg, sel, why):
    return Result(cfg, sel, why[0], False, why[1])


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
    gaps = _gaps(cfg, orders)
    step = d if cfg.flow != "rl" else -d
    to = slot + step
    if not 0 <= to < len(order):
        walk = [1, 0] if L.ret_first(cfg) else [0, 1]
        k = walk.index(leg) + (1 if step > 0 else -1)
        if not cfg.ell or not 0 <= k < 2:
            return Result(cfg, _sel(leg, slot), u"{0} is at the end of the counter.".format(name(order[slot])), False)
        other = walk[k]
        key = order.pop(slot)
        gaps[leg][slot] += gaps[leg].pop(slot + 1)
        if step > 0:
            orders[other].insert(0, key)
            gaps[other].insert(1, 0.0)
            to = 0
        else:
            orders[other].append(key)
            gaps[other].insert(len(gaps[other]) - 1, 0.0)
            to = len(orders[other]) - 1
        new = _with(cfg, orders, gaps=gaps)
        why = broken(cfg, new, name(key))
        if why:
            return _refused(cfg, _sel(leg, slot), why)
        return Result(new, _sel(other, to), u"{0} went round the corner to the {1}.".format(
            name(key), u"return" if other else u"main run"))
    order[slot], order[to] = order[to], order[slot]
    new = _with(cfg, orders, gaps=gaps)
    why = broken(cfg, new, name(order[to]))
    if why:
        return _refused(cfg, _sel(leg, slot), why)
    return Result(new, _sel(leg, to),
                  u"{0} and {1} changed places.".format(name(order[to]), name(order[slot])))


def nudge(cfg, slot, d, by=STEP):
    """The item moves by an inch (d: -1 left as the customer faces the counter, +1 right) into counter that nothing
    needs: a gap that was opened, or the clear stretch. What stands between moves with it, and nothing else does.
    Refused, with the reason, when there is no room."""
    leg, slot = _at(slot)
    orders = _orders(cfg)
    order = orders[leg]
    if not _good(orders, leg, slot):
        return Result(cfg, None, u"Click an item first.", False)
    sel, who = _sel(leg, slot), name(order[slot])
    step = d if cfg.flow != "rl" else -d
    run = _with(cfg, orders)                            # as arranged: both runs keep what they have
    g, grow, rest = L.spare(_run(run, leg))
    n = len(order)
    if grow is None and rest > 0.01:                    # shared by the two ends until now
        g[0] += rest / 2.0
        g[n] += rest / 2.0
        rest = 0.0
    if step > 0:
        got = [j for j in range(slot + 1, n + 1) if g[j] > 0.01]
        j = got[0] if got else None
        if grow is not None and grow > slot and rest > 0.01 and (j is None or grow < j):
            j, have = None, rest
        else:
            have = g[j] if j is not None else 0.0
        to = slot
    else:
        got = [j for j in range(0, slot + 1) if g[j] > 0.01]
        j = got[-1] if got else None
        if grow is not None and grow < slot and rest > 0.01 and (j is None or grow >= j):
            j, have = None, rest
        else:
            have = g[j] if j is not None else 0.0
        to = slot + 1
    side = u"right" if d > 0 else u"left"
    if have <= 0.01:
        nb = slot + step
        return Result(cfg, sel, (u"{0} cannot move to the {1}: {2} is {3:g}\" from it, the least between two items. "
                                 u"The arrow without Shift changes their places.").format(
                                     who, side, name(order[nb]), L.GAP) if 0 <= nb < n else
                      u"{0} cannot move to the {1}: it is at the end of the counter.".format(who, side), False)
    q = min(float(by), have)
    if j is not None:
        g[j] -= q
    g[to] += q
    gaps = _gaps(cfg, orders)
    gaps[leg] = [round(v, 3) for v in g]
    new = _with(cfg, orders, gaps=gaps)
    why = broken(cfg, new, who)
    if why:
        return _refused(cfg, sel, why)
    return Result(new, sel, u"{0} moved {1:g}\" to the {2}.".format(who, q, side))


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
    gaps = _gaps(cfg, orders)
    order.insert(at, key)
    gaps[leg].insert(at + 1, 0.0)
    return Result(_with(cfg, orders, gaps=gaps), _sel(leg, at), u"{0} added{1}. Click it and use the arrows to move it.".format(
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
    gaps = _gaps(cfg, orders)
    k = orders[leg].pop(slot)
    gaps[leg][slot] += gaps[leg].pop(slot + 1)
    return Result(_with(cfg, orders, gaps=gaps), None, u"{0} taken out.".format(name(k)))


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
    out = cfg.copy(order=new, ret_order=None, gaps=None, ret_gaps=None)      # an L shares them out again
    if L.legs_order(out) == L.legs_order(cfg) and not (cfg.gaps or cfg.ret_gaps):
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
