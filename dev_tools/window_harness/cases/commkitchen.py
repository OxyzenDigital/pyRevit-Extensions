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


def working(win, h, where, on):
    """The moving bar under a status line (odishared.ui.working): on while the tool works, gone once it is done."""
    from odishared.ui import working as UWK
    st = win.statusLabel if where == u"status bar" else win.txtStatus
    w = getattr(st, "Tag", None)
    shows = isinstance(w, UWK.Working) and w.on and w.bar is not None and w.bar.Visibility.ToString() == "Visible"
    text = st.Text or u""
    if on:
        h.check(shows, u"{0}: the bar moves while it works: \"{1}\"".format(where, text))
    else:
        h.check(not shows and not text.endswith(u"\u00a0s") and not text.startswith(u"Laying out"),
                u"{0}: no bar once done, and it says what to do next: \"{1}\"".format(where, text[:70]))


def create(win, h):
    c = win.create
    from odishared.ui import working as UWK
    h.check(c.ready and win.btnPlace.IsEnabled, u"the default kitchen is laid out, checked and can be placed")
    working(win, h, u"status bar", False)
    h.check(not UWK.first_use("commkitchen"), u"the first layout since the start is done: the next ones say what they do")
    names(c.plan, h, u"Fit")
    placed_as_drawn(win, h)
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
    rooms(win, h)


def rooms(win, h):
    """A selected room (roomfit.Room as reader.room_model() gives it): laid out, its offers, Arrange for me, one nothing can be
    laid out in, and back to a new room."""
    from Autodesk.Revit.DB import XYZ
    from commkitchen import builder as B
    from commkitchen import reader as RD
    from commkitchen import roomfit as RF
    c = win.create
    own = c.cfg.to_dict()

    def room(W, D, **kw):
        r = RF.rectangle(W, D, [(0, 24.0, 36.0, "in")], name=u"101 KITCHEN", **kw)
        fr = B.Frame(XYZ(0, 0, 0), XYZ(1, 0, 0), XYZ(0, 1, 0), Obj(Elevation=0.0))
        r.frames = dict((q, RD._turn(fr, W, D, q)[0]) for q in range(4))
        return r

    def use(*a):
        c.set_room(*(a + (True,)))
        h.settle(u"the room")
    use(room(216.0, 168.0), None, None)
    h.check(c.in_room and c.ready and win.btnPlace.IsEnabled and not c.sc.failures and not c.moves,
            u"a selected room is laid out in its walls")
    c.set_room(room(168.0, 156.0), None, None, True)    # its offers take a while: the bar shows meanwhile
    h.pump(0.3)
    working(win, h, u"status bar", True)
    h.shot(u"working")
    h.settle(u"the room")
    working(win, h, u"status bar", False)
    offers = [b for b in win.spFixes.Children if hasattr(getattr(b, "Tag", None), "moves")]
    h.check(c.sc.failures and offers and offers[0].Tag.kind == "walls", u"a small room is shown as it is, with offers {0}".format(
        [b.Tag.label for b in offers]))
    h.shot(u"room-offers")
    if offers:
        n = offers[0].Tag.plan.sc.W, offers[0].Tag.plan.sc.D
        h.click(offers[0])
        h.check(c.in_room and c.moves and not c.sc.failures and (c.sc.W, c.sc.D) == n and len(c.sc.moved) == 1 and
                u"Place moves" in win.txtHeadline.Text, u"an offer is taken: {0}".format(win.txtHeadline.Text))
        h.shot(u"room-moved")
        h.click(win.btnUndo)
        h.check(not c.moves and c.sc.failures, u"Undo takes the wall back")
        h.click(win.btnAuto)
        h.check(c.in_room and not c.moves, u"Arrange for me starts from the room as it stands")
    use(None, u"it has a curved wall", u"102 STORE")
    h.check(not c.in_room and not win.btnPlace.IsEnabled and c.sc is None and u"curved wall" in win.txtChecks.Text,
            u"a room nothing can be laid out in says why: {0}".format(win.txtChecks.Text))
    h.shot(u"room-blocked")
    c.cbRoom.SelectedIndex = 0
    h.settle(u"a new room")
    h.check(c.cfg.to_dict() == own and c.ready, u"back to a new room: the settings are as they were {0}".format(
        [k for k, v in c.cfg.to_dict().items() if v != own[k]]))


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
    working(win, h, u"status bar", False)
    working(win, h, u"Check", False)


def seen(points, right, up):
    """Model points as a Revit plan view with these directions shows them: to the right, and down the screen."""
    return [(p.X * right[0] + p.Y * right[1], -(p.X * up[0] + p.Y * up[1])) for p in points]


def side(pts, middle):
    """Where the middle of pts is from `middle`, on a screen."""
    x = sum(p[0] for p in pts) / len(pts) - middle[0]
    y = sum(p[1] for p in pts) / len(pts) - middle[1]
    return (u"right" if x > 0 else u"left") if abs(x) > abs(y) else (u"bottom" if y > 0 else u"top")


def placed_as_drawn(win, h):
    """The plan against where Place puts it, for every preset: the corners of every item go through the builder's own
    frame (builder.Frame) for a hood wall drawn either way with the kitchen on either side, and for each wall of a
    picked room, in a view as north and one turned; on the screen they have to land as the plan draws them."""
    from Autodesk.Revit.DB import XYZ
    from commkitchen import builder as B
    from commkitchen import choices as CH
    from commkitchen import layout as L
    from commkitchen import planview as PV
    from commkitchen import reader as RD
    from commkitchen import sprites as S
    from odishared import placing
    if not hasattr(XYZ, "Negate"):
        XYZ.Negate = lambda p: XYZ(-p.X, -p.Y, -p.Z)
    level = Obj(Elevation=0.0)
    plan, keep = win.create.plan, list(PV.VIEW)
    held = (plan.sc, plan.checks, plan.selected, plan.M, plan.view_note)
    win.create._turn_plan()
    said = plan.view_note
    try:
        for name, _tip, kw in CH.PRESETS:
            sc, _i = L.plan(L.Config(**kw))
            frames = [(u"as planned", XYZ(0, 0, 0), None, None)]
            for what, q, s in ((u"line to the right, kitchen above", XYZ(30, 0, 0), XYZ(5, 9, 0)),
                               (u"line to the left, kitchen above", XYZ(-30, 0, 0), XYZ(-5, 9, 0)),
                               (u"line to the right, kitchen below", XYZ(30, 0, 0), XYZ(5, -9, 0)),
                               (u"line up, kitchen on the left", XYZ(0, 30, 0), XYZ(-9, 5, 0)),
                               (u"line at 30 degrees", XYZ(26, 15, 0), XYZ(0, 9, 0))):
                frames.append((what,) + tuple(placing.base(XYZ(0, 0, 0), q, s).frame(sc.W * B.IN)))
            for k in range(4):
                fr, _w, _d = RD._turn(B.Frame(XYZ(0, 0, 0), XYZ(1, 0, 0), XYZ(0, 1, 0), level), sc.W, sc.D, k)
                frames.append((u"room, wall {0}".format("ABCD"[k]), fr.origin, fr.U, fr.V))
            worst, sides = 0.0, []
            for right, up in (((1.0, 0.0), (0.0, 1.0)), ((0.0, 1.0), (-1.0, 0.0))):
                for what, o, U, V in frames:
                    PV.VIEW[:] = [right, up]
                    if U is None and right != (1.0, 0.0):
                        continue                         # not placed yet: the view does not matter
                    plan.turn(PV.turn_of(U, V))
                    plan.show(sc, [], None)
                    fr = B.Frame(o, U or XYZ(1, 0, 0), V or XYZ(0, 1, 0), level)
                    uv = [(u, v) for i in sc.insts for u in (i.body[0], i.body[2]) for v in (i.body[1], i.body[3])]
                    real = seen([fr.pt(u, v) for u, v in uv], right, up)
                    drawn = [(p.X, p.Y) for p in [plan.xy(u, v) for u, v in uv]]
                    f = plan.k / B.IN
                    for a, b in zip(real, drawn):        # the same but for where the plan is on the screen
                        worst = max(worst, abs((a[0] - real[0][0]) * f - (b[0] - drawn[0][0])),
                                    abs((a[1] - real[0][1]) * f - (b[1] - drawn[0][1])))
                    wall = [(0.0, 0.0), (sc.W, 0.0)]     # the back wall: the hood's
                    mid = plan.xy(sc.W / 2.0, sc.D / 2.0)
                    at = side([(p.X, p.Y) for p in [plan.xy(u, v) for u, v in wall]], (mid.X, mid.Y))
                    built = side(seen([fr.pt(u, v) for u, v in wall], right, up),
                                 seen([fr.pt(sc.W / 2.0, sc.D / 2.0)], right, up)[0])
                    if U is None:
                        h.check(u"hood wall at the {0}:".format(at) in said,
                                u"{0}: the caption says where the hood wall is drawn, at the {1} (\"{2}\")".format(
                                    name, at, said.split(u":")[0]))
                    sides.append((what, at, built))
            h.check(all(a == b for _w, a, b in sides) and worst < 0.01,
                    u"{0}: drawn as it is placed, {1} ways, {2:.4f} px apart at most".format(name, len(sides), worst))
            if name == CH.PRESETS[0][0]:
                for w, a, b in sides[:10]:
                    h.check(a == b, u"    {0}: hood wall drawn at the {1}, placed at the {2}".format(w, a, b))
            if sc.hood is not None:                      # where the builder puts the hood family, and the way it faces
                u, v, _z, nu, nv = S.base_of(sc.hood, sc.W, sc.D, sc.cfg.ceiling_h)
                h.check(sc.hood.wall == "back" and abs(v) < 1.0 and (nu, nv) == (0.0, 1.0),
                        u"{0}: the hood family goes on the hood wall ({1:.1f}\" off it) and faces the room".format(name, v))
    finally:
        PV.VIEW[:] = keep
        plan.turn(held[3], held[4])
        plan.show(held[0], held[1], held[2])
