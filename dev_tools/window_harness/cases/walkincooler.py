# -*- coding: utf-8 -*-
"""Walk-In Cooler in window_harness.py: works Create with no room, in a room that fits, one that fails, one nothing
fits in and one that cannot be used, up to the question Place asks; then shows a placed cooler in Check.
(IronPython 2.7.)"""

import os
import sys

from System.Windows import LogicalTreeHelper, Visibility
from System.Windows.Controls import Grid, TextBlock

from walkincooler import app as APP
from walkincooler import asbuilt as AB
from walkincooler import layout as LY
from walkincooler import reader as RD
from walkincooler import roomfit as RO
from walkincooler import roomread as RR
from walkincooler import rules as R
from walkincooler import standing as ST


class Obj(object):
    def __init__(self, **k):
        self.__dict__.update(k)


def field(win, label):
    """The control of the settings row with this label."""
    todo = [win.pnlForm, win.pnlRoomForm]
    while todo:
        x = todo.pop()
        if isinstance(x, Grid):
            kids = [c for c in x.Children]
            if any(isinstance(c, TextBlock) and c.Text == label for c in kids):
                return [c for c in kids if not isinstance(c, TextBlock)][0]
        try:
            todo += [c for c in LogicalTreeHelper.GetChildren(x) if not isinstance(c, (str, unicode))]
        except Exception:
            pass
    raise Exception(u"no row {0}".format(label))


def type_in(win, h, label, text):
    field(win, label).Text = text
    h.settle(label)


def texts(panel):
    """Every text under a panel."""
    out, todo = [], [panel]
    while todo:
        x = todo.pop()
        if isinstance(x, TextBlock):
            out.append(x.Text)
        try:
            todo += [c for c in LogicalTreeHelper.GetChildren(x) if not isinstance(c, (str, unicode))]
        except Exception:
            pass
    return out


def buttons(panel):
    """[(text of its line, button)] of the fixes a panel offers."""
    from System.Windows.Controls import Button
    out = []

    def walk(x, line):
        if isinstance(x, Button):
            out.append((line, x))
            return
        try:
            kids = [c for c in LogicalTreeHelper.GetChildren(x) if not isinstance(c, (str, unicode))]
        except Exception:
            return
        for c in kids:
            walk(c, line)
    for c in panel.Children:
        walk(c, u" ".join(reversed(texts(c))))
    return out


def room(w, d, name=u"101 PREP", blocks=(), **sides):
    """A roomread.Read of a w x d ft room; sides: North=dict(fixed=...) and so on."""
    pts = [(0.0, 0.0), (w, 0.0), (w, d), (0.0, d)]
    edges = []
    for i, n in enumerate((u"South", u"East", u"North", u"West")):
        nb = u"102 STORAGE gets smaller" if n == u"East" else u""
        edges.append(RO.Edge(ids=(i + 1,), label=n + u" wall", side=Obj(effects=lambda t=nb: t), **sides.get(n, {})))
    rd = RR.Read()
    rd.o, rd.ex, rd.ey = (0.0, 0.0), (1.0, 0.0), (0.0, 1.0)
    rd.space = RO.Space(pts, edges, blocks, name)
    rd.level, rd.uid, rd.uids = Obj(Elevation=0.0), u"room", [u"w{0}".format(i) for i in range(4)]
    rd.box = (-5.0, -5.0, w + 5.0, d + 5.0)
    return RR.any_wall(rd)


def opened(win, h, got):
    """The window as the ribbon button opens it with this room selected (an Exception: the room cannot be used)."""
    def selected():
        if isinstance(got, Exception):
            raise got
        return got
    was, RR.selected = RR.selected, selected
    try:
        win.route()
        h.settle(u"a selected room")
    finally:
        RR.selected = was
    win.svPalette.ScrollToTop()


def size(win):
    return ST.size_of(win.vm)[:2]


def drawn(win, h, where):
    """The plan is inside its canvas and not a stamp in it."""
    cv = win.cvPlan
    xs, ys = [], []
    for x in cv.Children:
        b = x.TransformToAncestor(cv).TransformBounds(LogicalBounds(x))
        if b.Width > 0 and b.Height > 0:
            xs += [b.Left, b.Right]
            ys += [b.Top, b.Bottom]
    w, t = cv.ActualWidth, cv.ActualHeight
    ok = xs and min(xs) > -3 and min(ys) > -3 and max(xs) < w + 3 and max(ys) < t + 3
    h.check(bool(ok), u"{0}: the plan is inside its frame ({1:.0f} x {2:.0f}; drawn {3})".format(
        where, w, t, [int(v) for v in (min(xs), min(ys), max(xs), max(ys))] if xs else None))


def LogicalBounds(x):
    from System.Windows.Media import VisualTreeHelper
    b = VisualTreeHelper.GetDescendantBounds(x)
    from System.Windows import Rect
    return b if not b.IsEmpty else Rect(0, 0, 0, 0)


def create(win, h):
    no_room(win, h)
    fits(win, h)
    fails(win, h)
    nothing(win, h)


def no_room(win, h):
    vm = win.vm
    note = lambda: u" | ".join(texts(win.spChecks))
    h.check(vm.Smallest and size(win)[0] == 5 and u"The smallest that works" in note() and win.btnPlace.IsEnabled,
            u"no room: opens with the smallest for 5 doors, {0}".format(size(win)))
    h.check(u"the smallest that works" in win.txtChecks.Text, u"the line under the headline: {0}".format(win.txtChecks.Text))
    h.check(field(win, u"Storage area (sq ft)").IsVisible, u"the storage area has a row")
    drawn(win, h, u"no room")
    least = size(win)[1]
    type_in(win, h, u"Display doors", u"8")
    h.check(size(win) == (8, least) and vm.Smallest, u"typing doors: the smallest for them {0}".format(size(win)))
    type_in(win, h, u"Storage area (sq ft)", u"600")
    h.check(vm.Smallest and win.small[0].clear >= 599.9 and size(win)[1] > 12.0, u"typing an area: {0}".format(win.small[0].text()))
    more = [b for t, b in buttons(win.spOptions) if u"Not so deep" in t]
    h.check(len(more) == 1, u"a deep one has the 12 ft one offered beside it")
    h.shot(u"area")
    if more:
        deep = size(win)
        h.click(more[0])
        h.check(win.plan.door_n == size(win)[0] and size(win)[1] < deep[1] and size(win)[0] > deep[0], u"it can be taken: {0} then {1}".format(
            deep, size(win)))
        h.click(win.btnArrUndo)
        h.check(size(win) == deep and vm.StorageArea == u"600" and vm.Smallest, u"Undo: {0}".format(size(win)))
    type_in(win, h, u"Display doors", u"6")
    h.check(vm.StorageArea == u"" and field(win, u"Storage area (sq ft)").Text == u"" and size(win) == (6, least),
            u"typing doors empties the area {0}".format(size(win)))
    type_in(win, h, u"Clear depth (ft)", u"11")
    h.check(not vm.Smallest and size(win) == (6, 11.0) and win.view.form.ctl["Smallest"].IsChecked is False,
            u"typing a depth keeps it, and Smallest goes off {0}".format(size(win)))
    h.click(win.btnArrAuto)
    h.check(vm.Smallest and size(win) == (6, least), u"Arrange for me: the smallest again {0}".format(size(win)))
    h.click(win.btnArrUndo)
    h.check(not vm.Smallest and size(win) == (6, 11.0), u"Undo: the typed depth again {0}".format(size(win)))
    box = win.view.form.ctl["Smallest"]
    box.IsChecked = True
    h.click(box)
    h.check(size(win) == (6, least), u"the check box does the same {0}".format(size(win)))
    type_in(win, h, u"Clear depth (ft)", u"9")
    type_in(win, h, u"Storage area (sq ft)", u"150")
    h.check(vm.Smallest and win.small[0].clear >= 149.9, u"an area typed after a depth: the tool finds the size {0}".format(size(win)))


def fits(win, h):
    """A room with room for it: the best wall, the user's wall, the others in turn."""
    opened(win, h, room(30.0, 18.0))
    vm, sp = win.vm, win.room.space
    best = ST.now(vm, sp), size(win)
    h.check(win.fit is not None and win.fit.ok and win.btnPlace.IsEnabled and not win._fails(),
            u"a room: {0} doors, {1:g} ft deep at the {2}".format(size(win)[0], size(win)[1], sp.edges[sp.ref].label))
    h.check(u"{0}".format(win.cbRef.SelectedItem).startswith(u"Auto: ") or win.cbRef.SelectedIndex == 0, u"the back wall says Auto")
    h.check(not field(win, u"Storage area (sq ft)").IsVisible, u"in a room the storage area is not asked")
    drawn(win, h, u"in a room")
    h.shot(u"room-fits")
    h.click(win.btnArrNext)
    one = ST.now(vm, sp)
    h.check(one != best[0] and win.fit.ok, u"Next place: {0}".format(win.vm.StatusText))
    h.click(win.btnArrNext)
    h.check(ST.now(vm, sp) not in (one, best[0]), u"Next place again: {0}".format(win.vm.StatusText))
    h.click(win.btnArrUndo)
    h.check(ST.now(vm, sp) == one, u"Undo: the place before")
    h.click(win.btnArrAuto)
    h.check((ST.now(vm, sp), size(win)) == best and not vm.FixWall, u"Arrange for me: the best place again")
    k = [i for i in range(4) if i != sp.ref and sp.edges[i].label.startswith((u"East", u"West"))][0]
    win.cbRef.SelectedIndex = win._refs.index(k)
    h.settle(u"a wall")
    h.check(sp.ref == k and vm.FixWall and win.fit.ok, u"a wall set in the list stays: {0}, {1}".format(sp.edges[k].label, size(win)))
    h.shot(u"room-wall-set")
    win.planview.on_click("room:0") if hasattr(win.planview, "on_click") else win._plan_clicked("room:0")
    h.settle(u"a wall in the plan")
    h.check(sp.ref == 0 and win.cbRef.SelectedIndex == win._refs.index(0), u"a wall clicked in the plan is the back wall")
    win.cbRef.SelectedIndex = 0
    h.settle(u"Auto")
    h.check(not vm.FixWall and (ST.now(vm, sp), size(win)) == best, u"Auto: the tool picks again")


def asked(win, h, answer):
    """A click on Place, as far as its question: what it asks."""
    said = []
    was = APP.forms.alert, RR.find, RR.move

    def move(*a):
        raise ValueError(u"window_harness: there is no model")

    def alert(text, *a, **k):
        said.append(text)
        return answer
    APP.forms.alert, RR.find, RR.move = alert, lambda *a, **k: win.room, move
    try:
        h.click(win.btnPlace)
    finally:
        APP.forms.alert, RR.find, RR.move = was
    return said


def fails(win, h):
    """Too small for the typed size: shown as it is, with the offers; a wall move taken, asked about, undone."""
    opened(win, h, room(24.0, 16.0))
    auto = size(win)
    type_in(win, h, u"Display doors", u"8")
    type_in(win, h, u"Clear depth (ft)", u"8")
    got = buttons(win.spFixes) or buttons(win.spOptions)
    h.check(win._fails() and size(win) == (8, 8.0) and got, u"a size too large is kept and shown with {0} offers, from {1}".format(len(got), auto))
    h.check(u"to fix" in win.txtChecks.Text, u"the line under the headline: {0}".format(win.txtChecks.Text))
    h.shot(u"room-offers")
    walls = [(t, b) for t, b in buttons(win.spOptions) if u"Move the" in t]
    h.check(bool(walls) and u"What makes it fit" in u" ".join(texts(win.spOptions)), u"a wall move is offered: {0}".format(walls and walls[0][0]))
    if walls:
        h.click(walls[0][1])
        h.check(win.fit.ok and win.fit.moves and size(win) == (8, 8.0) and not win._fails(), u"it is taken, and the cooler fits")
        h.check(u"Place moves" in win.txtChecks.Text, u"the line under the headline: {0}".format(win.txtChecks.Text))
        h.check(any(u"Where this wall goes" in t for t in h.texts()), u"the plan draws where the wall goes")
        drawn(win, h, u"a wall moved")
        h.shot(u"room-moved")
        said = asked(win, h, u"Cancel")
        h.check(len(said) == 1 and said[0].startswith(u"Place moves the ") and u"One Undo" in said[0], u"Place asks: {0}".format(
            u" / ".join(said).replace(u"\n", u" ")))
        h.check(win.fit.moves and u"Not placed" in win.vm.StatusText, u"Cancel places nothing: {0}".format(win.vm.StatusText))
        asked(win, h, u"Move and place")
        h.check(u"there is no model" in win.vm.StatusText, u"a wall that does not move is said: {0}".format(win.vm.StatusText))
        h.click(win.btnArrUndo)
        h.check(win._fails() and not win._moves and size(win) == (8, 8.0), u"Undo: the wall is back, and it does not fit")
    few = [(t, b) for t, b in buttons(win.spOptions) if u"Fewer doors" in t]
    if few:
        h.click(few[0][1])
        h.check(win.fit.ok and not win.fit.moves and size(win)[0] < 8, u"fewer doors: {0}".format(size(win)))
        h.click(win.btnArrUndo)
        h.check(win._fails() and size(win) == (8, 8.0), u"Undo: the typed size again")
    h.size(1040, 600)
    h.shot(u"room-offers")
    h.size(1380, 860)
    win.vm.select_key("Shape", "L")
    win.vm.FitRoom = True
    win.recompute()
    h.settle(u"an L")
    h.check(win.vm.IsL and (win.nofit or win.fit is not None), u"an L in the same room: {0}".format(win.nofit or win.txtHeadline.Text))
    h.shot(u"room-L")


def nothing(win, h):
    """Not even one door fits; then a room that cannot be read."""
    for rd, shot, word in ((room(8.0, 8.0, u"103 CLOSET"), u"room-nothing", u"The smallest, 1 door"),
                           (ValueError(u"The room has a curved wall. Place the cooler there without a room: draw the line of its back "
                                       u"wall."), u"room-unusable", u"curved wall")):
        opened(win, h, rd)
        all_ = u" ".join(texts(win.spChecks))
        h.check(win.nofit and word in all_ and not win.btnPlace.IsEnabled, u"{0}: the reason, and Place is off ({1})".format(shot, win.txtChecks.Text))
        drawn(win, h, shot)
        h.shot(shot)
        if shot == u"room-nothing":
            h.check(bool(texts(win.spOptions)), u"offers or why there is none: {0}".format(texts(win.spOptions)[-1:]))
    h.click(win.btnClearRoom)
    h.check(win.nofit is None and win.btnPlace.IsEnabled and win.vm.Smallest, u"No room: a cooler is designed again")


def check(win, h):
    """A placed cooler, its shelving a little into the aisle."""
    dev = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    sys.path.append(dev)
    try:
        import verify_walkincooler as V
    finally:
        sys.path.remove(dev)
    from walkincooler.viewmodel import CoolerAppViewModel
    vm = CoolerAppViewModel()
    vm.DoorCount, vm.ClearDepthFt = "5", "10"
    _sel, _plan, found = V._placed(vm)
    shelf = [f for f in found if f.role == "DOOR_SHELF"][0]
    q = shelf.rect
    shelf.rect = LY.Rect(q.u0, q.v0 + 3.8, q.u1, q.v1 + 3.8)
    r = RD.Reading({"cooler_id": "x", "delete_ids": [], "extra_ids": []})
    r.vm, r.found = vm, found
    r.built = AB.evaluate(vm, found, AB.Site(roof_plane_z=12.0, roof_z=12.0, roof_edge_ft=20.0, receptacle_ft=10.0))
    win.reading, win.check_ids = r, []
    was = repr(vm.settings()), repr(win.vm.settings())
    win.render_check()
    h.settle(u"a placed cooler")
    bad = [f for f in r.built.findings if f.status == R.FAIL]
    h.check(bad and u"In the model" in win.txtHeadline.Text and u"to fix" in win.txtChecks.Text, u"Check: {0}; {1}".format(
        win.txtHeadline.Text, win.txtChecks.Text))
    h.check(win.btnPlace.Visibility != Visibility.Visible and not win.bdArrange.IsVisible, u"Check has no Place and no moves")
    for f in bad:
        win._check_picked(f)
    h.settle(u"a line of the list")
    h.check((repr(vm.settings()), repr(win.vm.settings())) == was, u"Check changes nothing")
    drawn(win, h, u"Check")
