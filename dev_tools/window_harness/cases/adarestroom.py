# -*- coding: utf-8 -*-
"""ADA Restroom in window_harness.py: works every setting in Create and fails on one that can be changed and does
nothing: the layout, the plan or a text in the window must answer, unless the setting only says what is built
(BUILT_ONLY). For a new single-user room, one within walls and a multi-user room. (IronPython 2.7.)"""

from Autodesk.Revit.DB import XYZ
from System.Windows.Controls import Canvas

from adarestroom import layout as L
from adarestroom import settings as SET

# what these change is drawn in Revit: the plan has nothing of it to show
BUILT_ONLY = ("chkMirror", "cbWallFinish", "cbFloorFinish", "cbCeiling", "cbCeilingH", "chkPipes", "cbDwvSlope",
              "tbInvert", "chkHvacDuct", "chkElecCircuits", "chkConduit", "chkBaseWalls", "chkClearances",
              "chkRefPlanes", "chkRoom", "tbPsi", "tbElev", "tbLoss")
# these answer only when the layout runs into them
MAY_HOLD = ("chkMirrorPrivacy", "rbSwingIn", "rbSwingAuto", "chkTarget", "tbTarget", "chkFitSpace")
TYPED = {"tbAlong": u"9'-0\"", "tbDeep": u"9'-0\"", "tbHingeOff": u"0'-9\"", "tbCorridorW": u"3'-0\"", "tbCount": u"2",
         "tbOccLoad": u"600"}


def wait(c, h):
    h.pump(0.35)
    n = 0
    while (c._computing or c.timer.IsEnabled) and n < 1200:
        h.pump(0.05)
        n += 1


def seen(c):
    """What the window shows: the layout, the drawing, its texts."""
    lay = c.layout
    sig = None if lay is None else (lay.W, lay.D) + tuple(
        (i.key, i.wall, round(i.along, 1), round(i.width, 1)) for i in lay.items)
    marks = []
    for x in c.plan.cv.Children:
        if hasattr(x, "Points"):
            marks.append(tuple((round(p.X, 1), round(p.Y, 1)) for p in x.Points))
        else:
            marks.append((getattr(x, "Text", None), round(Canvas.GetLeft(x), 1), round(Canvas.GetTop(x), 1)))
    texts = tuple(sorted((k, v.Text) for k, v in c.c.items() if v is not None and k[:3] == "txt" and hasattr(v, "Text")))
    return sig, tuple(marks), texts


def change(c, h, name, kind):
    """Turn one setting to something else and back. None: it cannot be changed now; else did the window answer."""
    ctl = c.c[name]
    if not ctl.IsEnabled:
        return None
    a = seen(c)
    if kind == "combo":
        if ctl.Items.Count < 2:
            return None
        was = ctl.SelectedIndex
        ctl.SelectedIndex = (was + 1) % ctl.Items.Count
    elif kind == "check":
        was = ctl.IsChecked
        ctl.IsChecked = not was
    else:
        was = ctl.Text
        ctl.Text = TYPED.get(name, u"12")
    wait(c, h)
    b = seen(c)
    setattr(ctl, {"combo": "SelectedIndex", "check": "IsChecked"}.get(kind, "Text"), was)
    wait(c, h)
    return a != b


def every_setting(c, h, what):
    dead = []
    for r in SET.rows():
        if r[0] in ("combo", "check", "text") and r[1] not in BUILT_ONLY + MAY_HOLD:
            if change(c, h, r[1], r[0]) is False:
                dead.append(r[1])
    for k, cb in sorted(c.acc_boxes.items()):
        if cb.IsEnabled and c.c["accPanel"].IsEnabled:
            a = seen(c)
            cb.IsChecked = not cb.IsChecked
            wait(c, h)
            if seen(c) == a:
                dead.append(k)
            cb.IsChecked = not cb.IsChecked
            wait(c, h)
    h.check(not dead, u"{0}: every setting that can be changed shows {1}".format(what, dead or u""))


def compass(c, h, what, follows):
    """The four directions: the drain points there; a room that is free puts the WC's wall there too."""
    shown = set()
    for b, way in ((0.0, (0, 1)), (90.0, (1, 0)), (180.0, (0, -1)), (270.0, (-1, 0))):
        c.compass.set(b, notify=True)
        wait(c, h)
        d = c.plan.data
        p, q = [d.f(*x) for x in d.drain["out"][-2:]]
        off = (q[0] - p[0]) * way[0] + (q[1] - p[1]) * way[1]
        h.check(off > 30.0, u"{0}, sewer {1:g}: the drain in the plan points there".format(what, b))
        if follows:
            lay, near = c.layout, 0
            if c.space is not None:                 # within walls: the nearest any layout as good can have it
                cfg = c.config()
                near = min([L.sewer_side(l.cfg, l, l.cfg.hand) for l in L.room_layouts(cfg, c.clear_space(), None)
                            if l.passed and L.wet_spread(l) <= L.wet_spread(lay)])
            h.check(lay.passed and L.sewer_side(lay.cfg, lay, c.hand()) == near,
                    u"{0}, sewer {1:g}: {2}, the WC's wall {3}".format(
                        what, b, lay.short(), (u"on that side", u"square to it, the nearest", u"across")[near]))
        shown.add(seen(c)[1])
    h.check(len(shown) == 4, u"{0}: each direction shows".format(what))
    c.compass.set(None, notify=True)
    wait(c, h)


def arrows(c, h, what, key):
    """The right arrow goes right on the screen, or up."""
    c.select(key)

    def at():
        it = c.layout.item(key)
        return c.plan.data.f(*L.wall_point(it.wall, it.along, 0.0, c.layout.W, c.layout.D))
    p = at()
    c.step_item(1, True)
    wait(c, h)
    q = at()
    if q == p:
        c.step_item(-1, True)
        wait(c, h)
        p = at()
        c.step_item(1, True)
        wait(c, h)
        q = at()
    h.check((q[0] - p[0]) + (q[1] - p[1]) > 0.5, u"{0}: the right arrow moves {1} right or up".format(what, key))
    c.undo()
    wait(c, h)


def create(win, h):
    c = win.create
    every_setting(c, h, u"New room")
    compass(c, h, u"New room", True)
    c.compass.set(90.0, notify=True)
    wait(c, h)
    h.shot(u"create-sewer")
    c.undo()
    wait(c, h)
    h.check(c.flow_world is None and c.compass.value is None, u"Undo brings back the direction")
    c.c["tbCorridorW"].Text = u"3'-0\""
    wait(c, h)
    h.check(c.layout is not None and not c.layout.passed, u"a corridor too narrow is shown failing, not an error")
    c.c["tbCorridorW"].Text = u"5'-0\""
    wait(c, h)

    # within walls, the Revit view showing them turned half round
    c.space = dict(room=1, wall=1, level=None, along=111.0, deep=111.0, wall_t=5.0, a=XYZ(), R=XYZ(-1, 0, 0),
                   Y=XYZ(0, -1, 0), door=None, door_id=None, name=u"101", found=[], obstacles=(), wc=None)
    c._sync_enabled()
    c.recompute()
    wait(c, h)
    every_setting(c, h, u"Within walls")
    compass(c, h, u"Within walls", True)
    arrows(c, h, u"Within walls", "mirror")
    h.click(win.btnSmallest)
    h.check(c.space is not None and not c.user_pins, u"Arrange for me works within the walls")

    # several users
    c.select("lav")
    c.c["rbMen"].IsChecked = True
    c.c["rbMulti"].IsChecked = True
    wait(c, h)
    h.check(c.layout is None and c.plan.data is None and c.space is None,
            u"a multi-user room without a load shows nothing of the room before")
    for t in (u"3", u"30", u"300"):
        c.c["tbOccLoad"].Text = t
        wait(c, h)
    h.check(c.layout is not None and len(c.layout.stalls) == c.m_counts().wc, u"typing the occupant load arranges the room")
    h.check(c.layout.passed and c.sel_key is None, u"the arrangement passes, nothing selected")
    was = (c.layout.W, c.layout.D)
    c.c["chkFitSpace"].IsChecked = True
    wait(c, h)
    h.check((c.layout.W, c.layout.D) == was, u"Hold holds the size it is")
    c.c["chkFitSpace"].IsChecked = False
    wait(c, h)
    every_setting(c, h, u"Multi-user")
    compass(c, h, u"Multi-user", False)
    h.shot(u"create-multi")
    c.compass.set(None, notify=True)
    c.c["rbSingle"].IsChecked = True
    c.c["rbUnisex"].IsChecked = True
    wait(c, h)
