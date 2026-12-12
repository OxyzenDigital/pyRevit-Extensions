# -*- coding: utf-8 -*-
"""Arranging the front counter by hand. What moves is a block (layout.front_blocks): the food case with its pickup
counter, a register with its set-down counter, the lottery, a display space. The gate keeps its end. Every function
takes the Config and returns a Result with a new Config; the window plans it again. A move that cannot be made is
refused and says why. (Pure Python.)"""

from counterspace import layout as L

NAMES = {"food": u"The food case", "lottery": u"The lottery"}


class Result(object):
    def __init__(self, ok, cfg, sel=None, text=u""):
        self.ok, self.cfg, self.sel, self.text = ok, cfg, sel, text


def name(blk):
    if blk in NAMES:
        return NAMES[blk]
    if blk.startswith("reg"):
        return u"Register {0}".format(blk[3:])
    return u"The display space"


def describe(sp, blk):
    """What is selected, for the status bar."""
    segs = [s for s in sp.segs if s.blk == blk]
    if not segs:
        return u""
    w = sum(s.w for s in segs)
    tied = u" and its {0}".format(segs[1].name.lower()) if len(segs) > 1 else u""
    return u"{0}{1}: {2:g} in of counter. The arrows move it along the counter; Take out removes it.".format(
        name(blk), tied, w)


def move(cfg, blk, d):
    """One place toward the customer's left (d -1) or right (d +1), as the drawing shows it."""
    order = L.block_order(cfg)
    if blk not in order:
        return Result(False, cfg, None, u"")
    step = -d if cfg.gate_side == "left" else d              # the drawing is mirrored with the gate on the left
    i = order.index(blk)
    j = i + step
    if j < 0 or j >= len(order):
        at_gate = cfg.gate and j >= len(order)
        return Result(False, cfg, blk, u"{0} is at the {1} already{2}.".format(
            name(blk), u"gate" if at_gate else u"end", u": the gate keeps its end" if at_gate else u""))
    order[i], order[j] = order[j], order[i]
    return Result(True, cfg.copy(order=order), blk, u"{0} changed places with {1}.".format(
        name(blk), name(order[i]).lower()))


def remove(cfg, blk):
    """Take the block off the counter. Counts the store's format sets are then the designer's own."""
    if blk is None or blk not in L.block_order(cfg):
        return Result(False, cfg, None, u"")
    c = cfg.copy()
    own = u""
    if blk == "food":
        c.food = "none"
        text = u"The food case is taken out" + (u", and the pickup counter and hand sink with it." if
                                                cfg.food == "service" else u".")
    elif blk == "lottery":
        c.lottery_bins = 0
        if cfg.auto:
            c.auto, own = False, u" The counter is no longer sized for the store: the counts are yours."
        text = u"The lottery is taken out."
    elif blk.startswith("reg"):
        if int(cfg.n_reg) <= 1:
            return Result(False, cfg, blk, u"A counter keeps one register: it cannot be taken out.")
        c.n_reg = int(cfg.n_reg) - 1
        if cfg.auto:
            c.auto, own = False, u" The counter is no longer sized for the store: the counts are yours."
        text = u"One register is taken out: {0} left.".format(c.n_reg)
        if c.order:
            c.order = None                                  # the registers are numbered again
            text += u" The counter is back in its automatic order."
    else:
        c.removed = list(cfg.removed or []) + [blk]
        text = u"The display space is taken out: the counter is as long as what is left needs."
    return Result(True, c, None, text + own)


def auto(cfg):
    """Back to the order a counter is laid out in, with every display space."""
    if not cfg.order and not cfg.removed:
        return Result(False, cfg, None, u"The counter is in its automatic order already.")
    return Result(True, cfg.copy(order=None, removed=[]), None,
                  u"Arranged: food at the closed end, then each register with its set-down counter, the lottery by "
                  u"the first register, the gate at its end.")
