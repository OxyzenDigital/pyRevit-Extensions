# -*- coding: utf-8 -*-
"""Commercial Kitchen in window_harness.py: arranges the default kitchen by hand, then shows it in Check as if it had
been read from a room. (IronPython 2.7.)"""

from commkitchen import arrange as AR
from commkitchen import catalog as C
from commkitchen import report as RP
from commkitchen import rules as R


class Obj(object):
    def __init__(self, **k):
        self.__dict__.update(k)


def create(win, h):
    c = win.create
    h.check(c.ready and win.btnPlace.IsEnabled, u"the default kitchen is laid out, checked and can be placed")
    items = [i for i in c.sc.insts if AR.movable(i.key) and i.key in C.LINE_KEYS]
    c._plan_clicked(items[1])
    h.click(win.btnMoveHi)
    h.check(AR.active(c.cfg) and win.btnUndo.IsEnabled, u"a move is taken, and can be undone")
    n = len(c.sc.insts)                                  # the move may have changed what goes with the items
    h.click(win.btnSelLess)
    h.check(len(c.sc.insts) < n, u"Take out ({0} items, then {1})".format(n, len(c.sc.insts)))
    h.click(win.btnUndo)
    h.check(len(c.sc.insts) == n, u"Undo ({0} items, then {1})".format(n, len(c.sc.insts)))
    h.click(win.btnAuto)
    h.check(not AR.active(c.cfg), u"Arrange for me")


def check(win, h):
    sc = win.create.sc
    for n, i in enumerate(sc.insts):
        i.elem_id = 1000 + n
    sc.needs = []
    win.rr = Obj(scene=sc, room_name=u"KITCHEN (sample)", unknown=[Obj(name=u"Generic - Cart", elem_id=5)], notes=[],
                 strays=[], found=[], frame=None)
    win.ck_cfg = sc.cfg
    win.ckform.load()
    win.render_read()
    checks = R.run(sc)
    win.render_checks(checks, RP.calc_text(sc.cfg, sc))
    sc.changes = []
    win.render_after(sc, checks, None)
