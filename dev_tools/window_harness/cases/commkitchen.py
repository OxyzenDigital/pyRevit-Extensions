# -*- coding: utf-8 -*-
"""Commercial Kitchen in window_harness.py: arranges the default kitchen by hand, then shows it in Check as if it had
been read from a room. (IronPython 2.7.)"""

from commkitchen import arrange as AR
from System.Windows import FontWeights, Size
from System.Windows.Controls import Canvas, TextBlock

from commkitchen import catalog as C
from commkitchen import labels as LB
from commkitchen import report as RP
from commkitchen import rules as R


def names(plan, h, where):
    """No two texts on the plan overlap; and the room fills it."""
    got = []
    for x in plan.cv.Children:
        if isinstance(x, TextBlock) and x.Text and x.FontWeight == FontWeights.SemiBold:
            x.Measure(Size(1e4, 1e4))
            w, t = x.DesiredSize.Width, x.DesiredSize.Height
            got.append((x.Text, LB.box(Canvas.GetLeft(x) + w / 2.0, Canvas.GetTop(x) + t / 2.0, w, t)))
    over = [(a[0], b[0]) for i, a in enumerate(got) for b in got[:i] if LB.hit(a[1], b[1], 0.0)]
    h.check(got and not over, u"{0}: {1} names on the plan, none over another {2}".format(where, len(got), over))
    sc, cv = plan.sc, plan.cv
    fills = max(sc.W * plan.k / cv.ActualWidth, sc.D * plan.k / cv.ActualHeight)
    h.check(plan.whole or fills > 0.6, u"{0}: the room takes {1:.0f}% of the plan's width or height".format(where, 100 * fills))


class Obj(object):
    def __init__(self, **k):
        self.__dict__.update(k)


def create(win, h):
    c = win.create
    h.check(c.ready and win.btnPlace.IsEnabled, u"the default kitchen is laid out, checked and can be placed")
    names(c.plan, h, u"Fit")
    h.click(win.btnFitAll)
    names(c.plan, h, u"Fit all")
    h.shot(u"create-all")
    h.click(win.btnFit)
    c.plan.zoom_by(1.5)
    items = [i for i in c.sc.insts if AR.movable(i.key) and i.key in C.LINE_KEYS]
    c._plan_clicked(items[1])
    h.click(win.btnMoveHi)
    h.check(AR.active(c.cfg) and win.btnUndo.IsEnabled, u"a move is taken, and can be undone")
    h.check(abs(c.plan.zoom - 1.5) < 1e-6, u"the zoom in use stays after a move")
    n = len(c.sc.insts)                                  # the move may have changed what goes with the items
    h.click(win.btnSelLess)
    h.check(len(c.sc.insts) < n, u"Take out ({0} items, then {1})".format(n, len(c.sc.insts)))
    h.click(win.btnUndo)
    h.check(len(c.sc.insts) == n, u"Undo ({0} items, then {1})".format(n, len(c.sc.insts)))
    h.click(win.btnAuto)
    h.check(not AR.active(c.cfg), u"Arrange for me")
    h.click(win.pnlPresets.Children[1])
    h.check(c.plan.zoom == 1.0, u"a preset frames the room again")
    names(c.plan, h, u"Another preset")
    h.click(win.pnlPresets.Children[0])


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
