# -*- coding: utf-8 -*-
"""ADA Restroom in window_harness.py: works every setting in Create and fails on one that can be changed and does
nothing: the layout, the plan or a text in the window must answer, unless the setting only says what is built
(BUILT_ONLY). For a new single-user room, one within walls and a multi-user room. (IronPython 2.7.)"""

from Autodesk.Revit.DB import XYZ, ElementId
from adarestroom import modelscene as MS
from System.Windows.Controls import Canvas

from adarestroom import layout as L
from adarestroom import roomscene as RS
from adarestroom import settings as SET
from adarestroom import app as APP
from adarestroom import createtab as CT

# what these change is drawn in Revit: the plan has nothing of it to show
BUILT_ONLY = ("chkMirror", "cbWallFinish", "cbFloorFinish", "cbCeiling", "cbCeilingH", "chkPipes", "cbDwvSlope",
              "tbInvert", "chkHvacDuct", "chkElecCircuits", "chkConduit", "chkBaseWalls", "chkClearances",
              "chkRefPlanes", "chkRoom", "tbPsi", "tbElev", "tbLoss")
# these answer only when the layout runs into them
MAY_HOLD = ("chkMirrorPrivacy", "rbSwingIn", "rbSwingAuto", "chkTarget", "tbTarget", "chkFitSpace")
TYPED = {"tbAlong": u"9'-0\"", "tbDeep": u"9'-0\"", "tbHingeOff": u"0'-9\"", "tbCorridorW": u"3'-0\"", "tbCount": u"2",
         "tbOccLoad": u"900", "tbMWet": u"20"}


def wait(c, h):
    h.pump(0.35)
    n = 0
    while (c._computing or c.timer.IsEnabled or (c.layout is not None and (c.res or {}).get("fixes_for"))) and n < 1200:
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
            at = [round(v, 1) if v == v else None for v in (Canvas.GetLeft(x), Canvas.GetTop(x))]      # NaN: not set
            marks.append((getattr(x, "Text", None),) + tuple(at))
    texts = tuple(sorted((k, v.Text) for k, v in c.c.items() if v is not None and k[:3] == "txt" and hasattr(v, "Text")))
    return sig, tuple(marks), texts + (str(c.c["famPanel"].Visibility),)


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
            if r[1] == "cbOccupancy" and not c.c["tbOccLoad"].Text:
                continue                                    # no count without an occupant load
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


def makes_room(c, h, what, keys):
    """Each item to its next places and back by Undo: it goes, the window says what made room, nothing is lost."""
    for key in keys:
        c.select(key)
        wait(c, h)
        was, n = seen(c), 0
        have, fails = set(i.key for i in c.layout.items), len(c.layout.failures)
        for _ in range(3):
            p = (c.layout.item(key).wall, c.layout.item(key).along)
            c.step_item(1)
            wait(c, h)
            it = c.layout.item(key)
            if (it.wall, it.along) == p:
                h.check(u"not moved" in c.app.statusLabel.Text.lower() if hasattr(c.app, "statusLabel") else True,
                        u"{0}: {1} stays and it is said why".format(what, key))
                break
            n += 1
        h.check(set(i.key for i in c.layout.items) == have and len(c.layout.failures) <= fails,
                u"{0}: moving {1} {2} times loses nothing and breaks nothing".format(what, key, n))
        if n:
            h.check(c.by_hand()[:1] == [key] or key in c.by_hand(), u"{0}: {1} counts as placed by you".format(what, key))
        while n:
            c.undo()
            wait(c, h)
            n -= 1
        h.check(seen(c) == was, u"{0}: Undo brings {1} back".format(what, key))
    c.select(None)


class Info(object):
    """A placed restroom as edit.Info has it, as far as the Create tab needs it."""
    away, legacy, ok = (), False, True
    t, settings, gid, rid, name = 0.5, {}, 1, u"77", u"ADA Restroom 77"

    def __init__(self, lay):
        self.W, self.D, self.built, self.frame = lay.W, lay.D, (lay.W, lay.D), (XYZ(), XYZ(1, 0, 0), XYZ(0, 1, 0))


def placed(c, h):
    """A restroom the tool placed: its WC goes to the other corners too, in the room as it is."""
    c.c["chkFitSpace"].IsChecked = True
    c.c["tbAlong"].Text, c.c["tbDeep"].Text = u"10'", u"10'"
    wait(c, h)
    lay, rd = c.layout, MS.Reading()
    rd.extra, rd.mine, rd.tool, rd.changed, rd.missing = [], {}, {}, {}, []
    c.edit, c.reading, c.review = Info(lay), rd, {"pins": {}, "keep": {}, "redo": {}, "changed": {}, "checks": []}
    c.store["tpl"], c.pick, c.edit_alike, c.edit_problems = list(lay.tpl), tuple(lay.tpl), 1, []
    c._setup_edit()
    wait(c, h)
    h.check(c.edit is not None and c.layout.tpl == lay.tpl, u"a placed restroom is open for editing")
    frame = c.edit.frame
    wc_corners(c, h, u"Placed", 3)        # the fourth has the door hinged in it
    h.check(c.edit.frame is frame and not c.is_turned, u"Undo has the placed restroom's own frame again")
    c.select("wc")
    c.step_item(1)
    wait(c, h)
    h.check(c.is_turned and c.edit.frame is not frame and c.layout.passed and not c.c["chkSizeLock"].IsEnabled,
            u"the WC in another corner holds the room's size")
    h.shot(u"create-placed-wc")
    c.start_new()
    c.recompute()
    wait(c, h)


def wc_corners(c, h, what, least):
    """The arrow takes the WC round the room's corners, the same item still selected, and Undo brings it back."""
    c.select("wc")
    wait(c, h)
    was, spots, n, fails = seen(c), [], 0, len(c.layout.failures)
    size = sorted((c.layout.W, c.layout.D))
    for _ in range(8):
        before = len(c.sundo)
        c.step_item(1)
        wait(c, h)
        said = c.app.statusLabel.Text
        if len(c.sundo) == before:
            break
        n += 1
        vm = CT.view_walls(c.layout, c.hand())["canon"]
        spots.append((vm["back"], vm["left"]))
        h.check(c.wc_at == spots[-1] and (fails or c.layout.passed) and c.sel_key == "wc" and
                (c.space is None or sorted((c.layout.W, c.layout.D)) == size),
                u"{0}: the WC goes {1}: {2}".format(what, spots[-1], c.app.statusLabel.Text))
        if n == 1:
            h.shot(u"create-wc")
    h.check(len(set(frozenset(s) for s in spots)) >= least, u"{0}: the WC reaches {1} corners {2} {3}".format(
                what, least, spots, u"" if spots else (said, c._computing, c.sel_key)))
    while n:
        c.undo()
        wait(c, h)
        n -= 1
    now = seen(c)
    h.check(now == was, u"{0}: Undo brings the WC back {1}".format(what, u"" if now == was else (
        now[0] == was[0], now[1] == was[1], [(a, b) for a, b in zip(now[2], was[2]) if a != b][:3])))
    c.select("sign")
    c.step_item(1)
    wait(c, h)
    h.check(u"outside" in c.app.statusLabel.Text, u"{0}: what cannot move says why".format(what))
    c.select(None)


class Room(object):
    """A Room in the stand-in model: along x deep inside its walls (why: the reason it cannot be used)."""
    Area, IsValidObject = 50.0, True

    def __init__(self, n, along, deep, why=None):
        self.Id, self.Number, self.along, self.deep, self.why = ElementId(n), u"{0}".format(n), along, deep, why

    def space(self):
        if self.why:
            raise ValueError(self.why)
        return dict(room=self.Id, wall=ElementId(1), level=None, along=self.along, deep=self.deep, wall_t=8.0, a=XYZ(),
                    R=XYZ(0, -1, 0), Y=XYZ(1, 0, 0), door=dict(leaf=36.0, left=True, hinge=14.0, swing="in"),
                    door_id=ElementId(3), name=self.Number, found=[], obstacles=(), wc=None)


def follows_the_room(win, h):
    """Whatever way a room is selected, Create lays out in that room, and never shows another layout for it."""
    c, rooms = win.create, {}
    for r in (Room(100, 88.0, 76.0), Room(101, 110.0, 110.0), Room(102, 90.0, 90.0, u"The room is not a rectangle.")):
        rooms[r.Id] = r
    kept = (RS.corridor_walls, RS.read_space, win.load, win._doc_key, CT.HOST_APP)      # (its walls: not read here)

    class Doc(object):
        def GetElement(self, i):
            return rooms.get(i, i)

    class Host(object):
        doc = Doc()

        def __getattr__(self, name):
            return getattr(kept[4], name)

    def load(room):
        win.room_id, win.restroom = room.Id.Value, None
    RS.corridor_walls, RS.read_space = lambda d, r: [ElementId(1)], lambda d, r, w: r.space()
    win.load, win._doc_key = load, lambda d: win.doc_key
    CT.HOST_APP = APP.HOST_APP = Host()

    def on_screen(n):
        r, lay = rooms[ElementId(n)], c.layout
        t = 2.0 * c.sel("cbWallFinish").thickness
        return lay is not None and c.c["txtHeadline"].Text.startswith(u"Room {0}: ".format(n)) and \
            sorted((lay.W, lay.D)) == sorted((r.along - t, r.deep - t))
    try:
        c.start_new()
        wait(c, h)
        h.check(c.layout is not None and c.space is None, u"nothing selected: a layout of its own size")
        c.c["rbWomen"].IsChecked = True
        wait(c, h)
        win.tabs.SelectedItem = win.tabCheck
        wait(c, h)
        load(rooms[ElementId(100)])                     # selected in Revit while Check is open
        win.tabs.SelectedItem = win.tabCreate
        wait(c, h)
        h.check(on_screen(100), u"a room selected in Check: Create lays out within it")
        h.check(c.room_type().Key == "women", u"with the settings that were in the window")
        h.shot(u"create-in-room")
        c.c["cbLav"].SelectedIndex = 1 - min(c.c["cbLav"].SelectedIndex, 1)
        wait(c, h)
        h.check(on_screen(100), u"a setting changed: still within the room")
        load(rooms[ElementId(101)])                     # another room selected while Create is open
        win._create_follows(False)
        wait(c, h)
        h.check(on_screen(101), u"another room selected in Create: laid out within that one")
        rooms[ElementId(101)].along = 130.0
        c.room_changed(rooms[ElementId(101)])
        wait(c, h)
        h.check(on_screen(101), u"a wall of the room moved: laid out again to it")
        c.select("hook")
        c.step_item(1)
        wait(c, h)
        load(rooms[ElementId(100)])
        win._create_follows(False)
        wait(c, h)
        h.check(on_screen(101) and u"stays" in win.statusLabel.Text, u"items placed by hand are not let go by a selection")
        c.user_pins, c.sundo = {}, []
        load(rooms[ElementId(102)])
        win._create_follows(False)
        wait(c, h)
        c.c["rbMen"].IsChecked = True
        wait(c, h)
        h.check(c.layout is None and u"not a rectangle" in c.c["txtSub"].Text,
                u"a room that cannot be used: says why, and shows no other layout")
        rooms[ElementId(102)].why = None
        c.room_changed(rooms[ElementId(102)])
        wait(c, h)
        h.check(on_screen(102), u"put right in Revit: laid out within it")
        rooms[ElementId(102)].why = u"The room is not a rectangle."
        c.room_changed(rooms[ElementId(102)])
        wait(c, h)
        h.click(win.btnSmallest)
        wait(c, h)
        h.check(c.layout is not None and c.space is None, u"Arrange for me then makes a new one of its own size")
    finally:
        RS.corridor_walls, RS.read_space, win.load, win._doc_key, CT.HOST_APP = kept
        APP.HOST_APP = kept[4]
        win.room_id = None
    c.start_new()
    wait(c, h)


def create(win, h):
    follows_the_room(win, h)
    c = win.create
    every_setting(c, h, u"New room")
    compass(c, h, u"New room", True)
    wc_corners(c, h, u"New room", 4)
    placed(c, h)
    makes_room(c, h, u"New room", ("soap", "towel", "hook"))
    was = (c.layout.W, c.layout.D)
    c.select("lav")
    c.step_item(1)
    for _ in range(400):
        if c.layout.W * c.layout.D > was[0] * was[1]:
            break
        h.pump(0.05)
    wait(c, h)
    h.check(c.layout.passed and c.layout.W * c.layout.D > was[0] * was[1],
            u"no other place in the smallest room: it grows by the least, and passes: " + win.statusLabel.Text)
    h.shot(u"create-larger")
    if c.layout.W * c.layout.D > was[0] * was[1]:
        c.undo()
        wait(c, h)
        h.check((c.layout.W, c.layout.D) == was, u"Undo brings back the smallest room")
    c.select(None)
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
    c.space = dict(room=ElementId(1), wall=ElementId(1), level=None, along=111.0, deep=111.0, wall_t=5.0, a=XYZ(), R=XYZ(-1, 0, 0),
                   Y=XYZ(0, -1, 0), door=None, door_id=None, name=u"101", found=[], obstacles=(), wc=None)
    c._sync_enabled()
    c.recompute()
    wait(c, h)
    every_setting(c, h, u"Within walls")
    compass(c, h, u"Within walls", True)
    arrows(c, h, u"Within walls", "mirror")
    wc_corners(c, h, u"Within walls", 4)
    makes_room(c, h, u"Within walls", ("lav", "soap", "towel", "hook", "switch"))
    c.select("lav")
    c.step_item(1)
    wait(c, h)
    h.shot(u"create-moved")
    c.undo()
    wait(c, h)
    # a room as small as 7'-4" x 6'-4", its door 14" off the corner: nothing passes, and each corner is still shown
    was = c.space
    c.space = dict(was, room=ElementId(2), along=88.0 + 1.0, deep=76.0 + 1.0, name=u"102",
                   door=dict(leaf=36.0, left=True, hinge=14.0, swing="in"))
    c._sync_enabled()
    c.recompute()
    wait(c, h)
    h.check(c.layout is not None and not c.layout.passed, u"a room too small is laid out, failing")
    wc_corners(c, h, u"Too small a room", 3)
    h.check(c.plan.data is not None and c.plan.cv.Children.Count > 10, u"the plan is drawn: {0} {1} {2} {3}".format(
        c.plan.data is not None, c.plan.cv.Children.Count, c.plan.cv.ActualWidth, c.plan.cv.ActualHeight))
    h.shot(u"create-too-small")
    offers = [b for b in c.c["spFixes"].Children if hasattr(b, "Tag") and b.Tag is not None]
    walls = [b for b in offers if b.Tag["action"] == "walls"]
    h.check(len(walls) > 0 and all(b.Tag["left"] == 0 for b in offers),
            u"it offers a wall to move, and only what passes: {0}".format([b.Tag["label"] for b in offers]))
    if walls:
        before = seen(c)
        h.click(walls[0])
        wait(c, h)
        h.check(c.layout.passed and sum(c.wall_moves.values()) > 0 and c.plan.data.moved,
                u"taken: the room passes, and the plan shows where the wall stands now")
        h.check(u" out" in c.c["txtHeadline"].Text and u"moved out" in c._walls_question(),
                u"the headline and Place's question name the wall: " + c._walls_question())
        h.shot(u"create-wall-moved")
        c.undo()
        wait(c, h)
        h.check(seen(c) == before and not c.wall_moves, u"Undo puts the wall back in the plan")
    c.space = was
    c._sync_enabled()
    c.recompute()
    wait(c, h)
    h.click(win.btnSmallest)
    h.check(c.space is not None and not c.user_pins, u"Arrange for me works within the walls")

    several_users(c, h)


def too_small(c, h):
    """More stalls than the room holds: the wall that moves least, or a fixture less, each from its button."""
    was = c.space
    c.space = dict(was, room=ElementId(3), deep=140.0)
    c.recompute()
    wait(c, h)
    size, setup = (c.layout.W, c.layout.D), [(n, c.c[n].SelectedIndex) for n in ("cbMWc", "cbMUr", "cbMLav")]

    class Sender(object):
        pass

    def offers():
        for _i in range(60):
            if isinstance(c._m_offers, list):
                return c._m_offers
            h.pump(0.5)
        return []

    def take(f):
        s = Sender()
        s.Tag = f
        c._m_offer_clicked(s, None)
        wait(c, h)                              # the stalls are arranged again in the background
    c.c["cbMWc"].SelectedIndex, c.c["cbMUr"].SelectedIndex, c.c["cbMLav"].SelectedIndex = 2, 2, 1     # 2 WC, 1 urinal, 1 lav
    wait(c, h)
    walls = [] if c.layout.passed else [f for f in offers() if f["action"] == "walls"]
    h.check(walls and c.c["spFixes"].Children.Count > 1, u"stalls that do not fit the room: a wall is offered")
    if walls:
        take(walls[0])
        h.check(c.layout.passed and c.wall_moves == walls[0]["payload"][0] and (c.layout.W, c.layout.D) != size,
                u"the wall moved in the plan: the stalls pass ({0})".format(walls[0]["label"]))
        h.check(len(c.plan.data.moved) == len(c.wall_moves), u"the plan shows where the wall stands")
        h.shot(u"create-multi-walls")
        wait(c, h)
        h.check(c.layout.passed and c.wall_moves, u"the wall stays moved when the settings are read again")
        c.undo()
        h.check(not c.wall_moves and (c.layout.W, c.layout.D) == size, u"Undo puts the wall back")
        less = [f for f in offers() if f["action"] == "m_less"]
        h.shot(u"create-multi-offers")
        h.check(less, u"a fixture less is offered")
        if less:
            take(less[0])
            h.check(c.layout.passed and not c.wall_moves and (c.layout.W, c.layout.D) == size,
                    u"a fixture less: it passes within the walls ({0})".format(less[0]["label"]))
    for n, i in setup:
        c.c[n].SelectedIndex = i
    c.space = was
    c.recompute()
    wait(c, h)


def several_users(c, h):
    """Stalls: at once, within the room that is there, by the count or the stall setup, and a mirrored pair."""
    c.select("lav")
    c.c["rbMen"].IsChecked = True
    c.c["rbMulti"].IsChecked = True
    wait(c, h)
    def within():
        return c.layout is not None and c.space is not None and abs(c.layout.W - c.space["along"]) < 0.01 and \
            abs(c.layout.D - c.space["deep"]) < 0.01
    h.check(within() and c.layout.stalls and c.plan.data is not None and c.plan.cv.Children.Count > 20,
            u"several users, no load typed: stalls are drawn at once, within the room")
    h.check(c.layout.door["wall"] == "front" and c.mstate["door_fixed"] == (c.space["door"] is not None),
            u"the room's own door is the entry door")
    if c.mstate["door_fixed"]:
        at = c.layout.door["along"]
        c.select("door")
        c.m_step(1)
        c.m_flip()
        h.check(c.layout.door["along"] == at and not c.c["btnMLeft"].IsEnabled, u"a door that stands does not move")
    c.select(None)
    too_small(c, h)
    c.space = None
    c.c["rbUnisex"].IsEnabled = True
    c.c["rbUnisex"].IsChecked = True
    c._sync_enabled()
    c.recompute()
    wait(c, h)
    h.check(c.m_sex() == "men" and c.layout.passed and not c.c["rbUnisex"].IsEnabled,
            u"Unisex with stalls: a men's room, and it passes")
    for t in (u"3", u"30", u"300"):
        c.c["tbOccLoad"].Text = t
        wait(c, h)
    h.check(c.layout is not None and len(c.layout.stalls) == c.m_counts().wc, u"typing the occupant load arranges the room")
    h.check(c.layout.passed and c.sel_key is None, u"the arrangement passes, nothing selected")
    c.select("lav1")
    x0 = c.layout.lavs[0]["along"]
    c.m_step(-1 if c._on_screen("front") > 0 else 1, True)
    moved = c.layout.lavs[0]["along"] != x0
    n = len(c.layout.stalls)
    c.c["cbMWc"].SelectedIndex = n + 1
    wait(c, h)
    h.check(len(c.layout.stalls) == n + 1 and c.layout.passed, u"stall setup: one more stall")
    c.undo()
    h.check(not moved or (len(c.layout.stalls) == n and c.c["cbMWc"].SelectedIndex == 0), u"Undo brings the setup back too")
    c.c["cbMWc"].SelectedIndex = 0
    wait(c, h)
    c.c["tbOccLoad"].Text = u"200"
    wait(c, h)
    for i, axis in ((1, "back"), (2, "left"), (3, "right")):
        c.c["cbMPair"].SelectedIndex = i
        wait(c, h)
        d = c.plan.data
        h.check(c.m_pair() == axis and len(d.beside) == 1 and c.mother["sex"] == "women", u"mirrored " + axis + u": both rooms")
        h.check(abs(c.mother["W"] - c.mstate["W"]) < 0.01 if axis == "back" else abs(c.mother["D"] - c.mstate["D"]) < 0.01,
                u"mirrored " + axis + u": one size at the shared wall")
        h.shot(u"create-pair-" + axis)
    c._plan_clicked("beside")
    wait(c, h)
    h.check(c.m_sex() == "women" and c.mother["sex"] == "men", u"a click on the other room arranges that one")
    c.c["cbMPair"].SelectedIndex = 1
    wait(c, h)
    h.check(change(c, h, "tbMWet", "text"), u"the pipe space typed shows")
    c.c["cbMPair"].SelectedIndex = 0
    c.c["rbMen"].IsChecked = True
    c.c["tbOccLoad"].Text = u"1200"
    wait(c, h)
    c.m_arrange()
    wait(c, h)
    c.select(None)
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
