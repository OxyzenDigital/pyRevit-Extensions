# -*- coding: utf-8 -*-
"""The Create tab for a multi-user (multi-stall) room: a mixin of createtab.CreateTab. The arrangement (a
multistall state) is made once from the fixture count and then changed only by the user (docs/UI_STANDARD.md
section 4): select in the plan, step with the arrow buttons or keys, another wall, take out, add, undo. A step that
leaves something in the way first lets what is in the way give way as little as it can (multiedit.make_room,
never the thing you moved); when that does not clear it the step is refused and the status bar says why, with the
moves that would clear it as buttons under How to pass. "Arrange for me" is the only thing that makes a new
arrangement."""

import copy
import traceback

import System
from System import Action
from System.Threading import Thread, ThreadStart
from System.Windows import Thickness, Visibility
from System.Windows.Controls import Button
from System.Windows.Input import Key, Keyboard, ModifierKeys

from Autodesk.Revit.DB import XYZ
from Autodesk.Revit.Exceptions import OperationCanceledException

from pyrevit import HOST_APP, forms

from adarestroom import builder as B
from adarestroom import catalog as C
from adarestroom import families as F
from adarestroom import layout as L
from adarestroom import multibuild as MB
from adarestroom import multiedit as ME
from adarestroom import multifix as MX
from adarestroom import multipair as MP
from adarestroom import multiread as MR
from adarestroom import multistall as M
from adarestroom import multiview as MV
from adarestroom import planview as PV
from odishared import placing
from odishared.ui import checks as UC
from odishared.ui import severity as SV
from odishared.ui import theme as UT

MULTI_CONTROLS = ("pnlMulti", "btnMLeft", "btnMRight", "btnMFlip", "btnMSwing", "btnMRemove", "cbMWall", "tbMOff", "cbMType",
                  "btnMAddLav", "btnMAddUrinal", "btnMAddStall", "btnMUndo", "btnMMakeRoom", "btnMArrange", "txtMHint",
                  "pnlMChecks")
TYPE_COMBO = {"wc": "cbWC", "lav": "cbLav", "urinal": "cbUrinal"}     # the room's setting a selected fixture's type is
WALL_OPTS = [C.Option("back", u"Back wall (the stalls)"), C.Option("front", u"Entry wall (corridor)"),
             C.Option("left", u"Left wall"), C.Option("right", u"Right wall")]
UNDO_MAX = 50


def _numbers(first, lo, hi):
    return [C.Option("auto", first)] + [C.Option(str(n), str(n)) for n in range(lo, hi + 1)]


def _inches(*values):
    return [C.Option(str(v), u"{0}\"".format(v)) for v in values]


SETUP = (("cbMWc", _numbers(u"From the count", 1, 20)),
         ("cbMAmb", [C.Option("auto", u"When the code asks"), C.Option("yes", u"Yes"), C.Option("no", u"No")]),
         ("cbMUr", _numbers(u"From the count", 0, 12)), ("cbMLav", _numbers(u"From the count", 1, 12)),
         ("cbMStdW", _inches(36, 34, 32, 30, 42)), ("cbMDepth", _inches(60, 62, 66, 72)))
SETUP_KEYS = {"cbMWc": "m_wc", "cbMAmb": "m_amb", "cbMUr": "m_urinals", "cbMLav": "m_lavs", "cbMStdW": "m_std_w",
              "cbMDepth": "m_depth", "cbMPair": "m_pair"}          # as saved (createtab.STORE_KEYS)
PAIRS = [C.Option("none", u"One room only"), C.Option("back", u"Mirrored back to back"),
         C.Option("left", u"Mirrored at the left wall"), C.Option("right", u"Mirrored at the right wall")]


def shift_down():
    return bool(Keyboard.Modifiers & ModifierKeys.Shift)


class MultiMixin(object):

    # -- set up ---------------------------------------------------------------------------------------------------
    def multi_init(self):
        self.mstate = None              # the arrangement (multistall state)
        self._m_offers = None           # what makes the stalls fit the room that is there (multifix); "…": being worked out
        self.mundo = []                 # earlier arrangements, newest last
        self.mmoved = None              # what the user moved last (fixes move the others first)
        self._multi_shown = None
        self.mfresh = False             # the arrangement is the count's own, nothing changed by hand yet
        c = self.c
        for n in MULTI_CONTROLS:
            c[n] = self.w.FindName(n)
        self.mother = None              # the other room of a mirrored pair (its arrangement), multipair.py
        self.mother_fresh = True
        filling, self._filling = self._filling, True
        for n, opts in SETUP + (("cbMPair", PAIRS),):
            c[n].ItemsSource = opts
            c[n].SelectedIndex = 0
        self._filling = filling
        c["cbMWall"].ItemsSource = WALL_OPTS
        c["btnMLeft"].Click += lambda s, e: self.step_item(-1)
        c["btnMRight"].Click += lambda s, e: self.step_item(1)
        c["btnMFlip"].Click += lambda s, e: self.m_flip()
        c["btnMSwing"].Click += lambda s, e: self.m_swing()
        c["btnMRemove"].Click += lambda s, e: self.take_out()
        c["cbMWall"].SelectionChanged += self._m_wall_picked
        c["tbMOff"].KeyDown += self._m_off_typed
        c["cbMType"].SelectionChanged += self._m_type_picked
        c["btnMAddLav"].Click += lambda s, e: self.m_add("lav")
        c["btnMAddUrinal"].Click += lambda s, e: self.m_add("urinal")
        c["btnMAddStall"].Click += lambda s, e: self.m_add("stall")
        c["btnMUndo"].Click += lambda s, e: self.undo()
        c["btnMMakeRoom"].Click += lambda s, e: self.m_make_room()
        c["btnMArrange"].Click += lambda s, e: self.m_arrange()
        self.w.PreviewKeyDown += self._m_key

    def is_multi(self):
        return bool(self.c["rbMulti"].IsChecked) if self.c.get("rbMulti") is not None else False

    def m_sex(self):
        k = self.room_type().Key
        return k if k in ("men", "women") else None

    def m_pair(self):
        """The mirror axis of the men's and women's rooms (multipair.AXES), or None: one room. Not within a room that is
        there, nor for a placed one: each of the two is edited by itself."""
        o = self.sel("cbMPair")
        return o.Key if o is not None and o.Key in MP.AXES and self.space is None and self.edit is None else None

    def m_baby(self):
        """A baby changing station is wanted (the accessory's box)."""
        cb = getattr(self, "acc_boxes", {}).get("baby")
        return bool(cb is not None and cb.IsChecked)

    def m_setup(self):
        """The stall setup as chosen, in the order of SETUP."""
        return [self.sel(n).Key if self.sel(n) is not None else "auto" for n, _o in SETUP]

    def _m_set_setup(self, setup):
        filling, self._filling = self._filling, True
        try:
            for (n, opts), v in zip(SETUP, setup or ()):
                keys = [o.Key for o in opts]
                self.c[n].SelectedIndex = keys.index(v) if v in keys else 0
        finally:
            self._filling = filling

    def m_asked(self, sex=None):
        """(Counts, typed): what the count asks for; with no occupant load a room to start from, typed False."""
        res, sex = self.fixture_count(), sex or self.m_sex()
        return (M.Counts.of(res[sex]), True) if res is not None else (M.first_counts(sex), False)

    def m_counts(self, setup=None, sex=None, base=None):
        """What the room is to hold: the stall setup, and what it leaves open from the count."""
        n = base or self.m_asked(sex)[0]
        wc, amb, ur, lav, std, deep = setup or self.m_setup()

        def pick(v, d):
            return d if v == "auto" else int(v)
        return M.Counts(pick(wc, n.wc), pick(ur, n.urinals) if (sex or self.m_sex()) == "men" else 0, pick(lav, n.lav),
                        None if amb == "auto" else amb == "yes", float(std), float(deep))

    def _m_specs(self):
        return self.sel("cbWC"), self.sel("cbLav"), self.sel("cbUrinal")

    def _m_space(self):
        """The room that is there with its walls where the plan has them, or None."""
        return L.moved_space(self.space, self.wall_moves) if self.space is not None else None

    def _m_size(self):
        """(W, D) the room has to have, or (None, None): the size it needs."""
        sp = self._m_space()
        if sp is not None:
            return float(sp["along"]), float(sp["deep"])
        if self.edit is not None and self.mstate is not None:      # editing: the walls stand, the size holds
            return self.mstate["W"], self.mstate["D"]
        if self.chk("chkFitSpace"):
            return self.length_in("tbAlong"), self.length_in("tbDeep")
        return None, None

    def _m_room(self):
        """What the arrangement was made for of the room that is there: its size, its door, what stands in it."""
        sp = self._m_space()
        if sp is None:
            return None
        d = sp["door"]
        return [B.eid_val(sp["room"]), round(sp["along"], 1), round(sp["deep"], 1),
                [round(d["hinge"], 1), bool(d["left"]), d["leaf"], d["swing"]] if d else None, len(sp["obstacles"])]

    def _m_standing(self):
        """(entry door, obstacles) of the room that is there, in the stalls' frame (v from the back wall)."""
        return MX.standing(self._m_space())

    # -- the arrangement follows the settings without being re-planned ---------------------------------------------
    def m_recompute(self):
        """Settings changed (debounced): keep the arrangement, take only what the settings say (fixture choices,
        what the count asks for, a held size). A new one when there is none yet, when the room's sex, the stall setup or
        the room it stands in changed, and while nothing was moved by hand."""
        c, said = self.c, None
        self._gen += 1                          # a single-user layout still being worked out is not shown any more
        self._computing = False
        self._m_panels(True)
        self._filling = True
        try:
            if self.chk("rbPlaceWall"):
                c["rbPlaceRoom"].IsChecked = True
            if self.m_sex() is None:            # stalls are in a men's or a women's room
                c["rbWomen" if (self.mstate or {}).get("sex") == "women" else "rbMen"].IsChecked = True
                said = u"Stalls go in a men's or a women's room: {0} is set. Change it under Room type.".format(
                    u"Women" if self.m_sex() == "women" else u"Men")
        finally:
            self._filling = False
        self._sync_enabled()
        if self.blocked is not None:
            self._no_layout(*self.blocked)
            c["btnPlace"].IsEnabled = not self._busy
            self.app.worked()
            return self.app.say(self.blocked[1], SV.WARN)
        sex, was = self.m_sex(), self.mstate
        if self.edit is not None and was is not None and was.get("sex") != sex:
            return self._m_message(u"This is a {0}'s room: Update keeps it one. Pick {1} again, or place a new "
                                   u"room.".format(was.get("sex"), was.get("sex", u"").title()))
        if was is not None and was.get("sex") != sex and self.m_pair() and (self.mother or {}).get("sex") == sex:
            self._m_swap()
            was = self.mstate
            said = u"The {0}'s room; the other one stays beside it as it is arranged.".format(sex)
        asked, typed = self.m_asked()
        setup, room = self.m_setup(), self._m_room()
        same = was is not None and was.get("sex") == sex and (self.edit is not None or was.get("room") == room)
        new_setup = same and was.get("setup", setup) != setup
        if not same or new_setup or (self.mfresh and self.edit is None):
            if new_setup and not self.mfresh:
                self.mundo.append(was)
                said = u"Arranged again for the stall setup. Undo brings yours back."
            elif not same:
                self.mundo = []
            return self._m_start(lambda st: self._m_new(st, said))
        else:
            st = copy.deepcopy(was)
            wc, lav, ur = self._m_specs()
            st["wc"] = wc.Key if wc is not None else st["wc"]
            st["lav"] = lav.Key if lav is not None else st["lav"]
            if ur is not None and st.get("urinals"):
                st["urinal"] = ur.Key
            st["setup"] = setup
            if typed:
                st["need"], st["assumed"] = [asked.wc, asked.urinals, asked.lav, asked.ambulatory], False
            W, D = self._m_size()
            if self.space is None and W and D and (abs(W - st["W"]) > 0.01 or abs(D - st["D"]) > 0.01):
                st = ME.resize(st, W, D)
            want = self.m_baby()
            if st.get("baby_on", bool(st.get("baby"))) != want:      # the box was ticked or cleared
                if want and not st.get("baby"):
                    st = M.place_baby(st, grow=not (W and D) and self.edit is None)
                    said = said or u"Baby station on a wall of the walkway."
                elif not want:
                    st["baby"] = None
                st["baby_on"] = want
            self.mstate = st
        self.app.worked()
        self._m_other()
        self.m_show(said)

    def _m_new(self, st, said):
        self.mstate, self.mfresh = st, True
        self._m_other()
        self.m_show(said)

    def _m_start(self, then):
        """A new arrangement for the count, the stall setup and the room: worked out in the background (with fewer
        fixtures, it can take a second or more), then then(it) on the window's thread."""
        try:
            job = self._m_job()
        except Exception:
            self.app.worked()
            raise
        gen = self._gen
        self._computing = True
        self.c["btnPlace"].IsEnabled = False
        self.app.working(u"Arranging the stalls…")

        def work():
            try:
                st, err = _m_arrange(job), None
            except Exception:
                st, err = None, traceback.format_exc()

            def apply():
                if gen != self._gen:
                    return self._stale_done()
                self._computing = False
                self.app.worked()
                if err is not None:
                    return self._no_layout(u"Layout error", err)
                then(st)
            self.w.Dispatcher.BeginInvoke(Action(apply))
        th = Thread(ThreadStart(work))
        th.IsBackground = True
        th.Start()

    def _m_job(self):
        """What a new arrangement is made from, read from the window (its thread)."""
        wc, lav, ur = self._m_specs()
        W, D = self._m_size()
        sex, setup = self.m_sex(), self.m_setup()
        (asked, typed), cnt = self.m_asked(), self.m_counts()
        pair = self.m_pair()
        if pair and not (W and D):              # room for the other one to match
            W, D = MP.sizes(pair, cnt, self.m_counts(self._m_other_setup(), MP.OTHER[sex]), lav)
        door, obstacles = self._m_standing()
        old = self.mstate if self.edit is not None else None
        if old is not None:
            obstacles = [tuple(o) for o in old.get("obstacles") or ()]
            door = copy.deepcopy(old.get("door")) if ME.door_held(old) else None
        less = [self.m_counts(setup, sex, M.Counts(*n)) for n in M.SMALLER[sex][1:]] if not typed and W and D else []
        return dict(cnt=cnt, less=less, size=(W, D), specs=(wc, lav, ur), sex=sex, door=door, obstacles=obstacles,
                    baby=self.m_baby(), asked=asked, typed=typed, old=old,
                    extra=dict(setup=setup, room=self._m_room(), walls=dict(self.wall_moves), door_fixed=door is not None,
                               in_room=self.space is not None))

    # -- the other room of a mirrored pair ---------------------------------------------------------------------------
    def _m_other_setup(self):
        """The other room's stall setup: its own when it has one, else from the count; in the same stall size."""
        mine = (self.mother or {}).get("setup") or ["auto"] * 4
        return list(mine[:4]) + self.m_setup()[4:]

    def _m_other(self):
        """Bring the other room along: this one's mirror image until you arrange it yourself; after that only the size
        they share follows."""
        pair, st = self.m_pair(), self.mstate
        if pair is None:
            self.mother, self.mother_fresh = None, True
            return
        sex = MP.OTHER[self.m_sex()]
        if self.mother is not None and self.mother.get("sex") != sex:
            self.mother, self.mother_fresh = None, True
        (asked, typed), setup = self.m_asked(sex), self._m_other_setup()
        if self.mother is None or self.mother_fresh:
            wc, lav, _ur = self._m_specs()
            cnt = self.m_counts(setup, sex)
            o = MP.other(st, pair, cnt, sex, wc, lav, C.URINALS[0] if cnt.urinals else None)
            need = asked if typed else cnt
            o["need"] = [need.wc, need.urinals, need.lav, need.ambulatory]
            o.update(assumed=not typed, setup=setup, room=None)
        else:
            o = self.mother
            W, D = (st["W"], o["D"]) if pair == "back" else (o["W"], st["D"])
            if abs(W - o["W"]) > 0.01 or abs(D - o["D"]) > 0.01:
                o = ME.resize(o, W, D)
            if typed:
                o = dict(o, need=[asked.wc, asked.urinals, asked.lav, asked.ambulatory], assumed=False)
        self.mother = o

    def _m_swap(self):
        """The other room of the pair is the one to arrange now; both stay as they are."""
        self.mstate, self.mother = self.mother, self.mstate
        self.mfresh = self.mother_fresh = self.mfresh and self.mother_fresh
        self.mundo, self.mmoved, self.sel_key = [], None, None
        self._m_set_setup(self.mstate.get("setup"))

    def m_gap(self, lay, other, axis):
        """(inches between the two rooms' finish faces, pipe space, why) of the pair."""
        ft = self.sel("cbWallFinish").thickness if self.sel("cbWallFinish") is not None else 0.0
        bw = self.sel("cbBaseWall")
        wt = getattr(bw, "wall_type", None) if self.chk("chkBaseWalls") and bw is not None else None
        space, why = MP.chase(lay, other)
        try:
            space, why = max(0.0, float(self.c["tbMWet"].Text.strip().strip(u'"'))), u"as you typed"
        except ValueError:
            pass
        return MP.gap(axis, ft, wt.Width * 12.0 if wt is not None else B.DEFAULT_PARTITION_IN, space), space, why

    def _m_message(self, text):
        c = self.c
        self._no_layout(u"Multi-user room", text)
        c["btnPlace"].IsEnabled = False
        self.app.say(text, SV.WARN)

    def _m_panels(self, multi):
        """The single-user parts (the ribbon, the Selection tab's rows) give way to Arrange."""
        c = self.c
        if self.sel_key is not None and self._multi_shown not in (None, multi):
            self.select(None)               # the other kind of room has other items
        if multi and not self._multi_shown:
            for k in ("count", "stalls"):       # what a multi-user room starts from
                self.cats[k].IsExpanded = True
        self._multi_shown = multi
        for n, on in (("pnlRibbon", not multi), ("btnSmallest", not multi), ("pnlMTools", multi), ("btnMArrange", multi)):
            c[n].Visibility = Visibility.Visible if on else Visibility.Collapsed
        c["pnlMulti"].Visibility = Visibility.Visible if multi else Visibility.Collapsed
        if multi:
            c["pnlSel"].Visibility = Visibility.Collapsed
            c["pnlWall"].Visibility = Visibility.Collapsed

    # -- showing it --------------------------------------------------------------------------------------------------
    def m_show(self, status=None, sev=None):
        c = self.c
        try:
            lay = M.realize(self.mstate)
        except Exception:
            c["txtHeadline"].Text = u"Layout error"
            c["txtSub"].Text = traceback.format_exc()
            return
        self.layout = lay
        self.res = {"fixes": [], "why": [], "alts": [lay], "mode": "multi"}
        dark = UT.is_dark(self.w)
        c["txtHeadline"].Text = u"{0} along the corridor x {1} deep  ·  {2:.1f} sf".format(
            C.fmt_ft_in(lay.W), C.fmt_ft_in(lay.D), lay.area_sf)
        if self.space is not None and self.wall_moves:
            c["txtHeadline"].Text += u"  ·  " + self.moves_text(self.wall_moves) + u" out"
        c["txtSub"].Text = lay.describe() + u".  What you move stays where you put it. Settings shown grey are for " \
                                            u"single-user rooms."
        c["txtRoomName"].Text = u"Restroom: {0}, multi-user".format(lay.sex.capitalize())
        need, have = lay.counts, (len(lay.stalls), len(lay.urinals), len(lay.lavs))
        asks = u"{0} WC, {1} urinal, {2} lavatory".format(need.wc, need.urinals, need.lav)
        free = bool(self.mstate.get("assumed"))
        c["txtRoomHead"].Text = (u"No occupant load typed: a room to start from. Pick the occupancy and type the load, or set "
                                 u"the stalls yourself.") if free else (
            u"The count asks for " + asks + (u" (one stall ambulatory)" if need.ambulatory else u""))
        c["txtMSetup"].Text = u"Here: {0} WC, {1} urinal, {2} lavatory.".format(*have) + (
            u"" if free else u" The count asks for {0}.".format(asks))
        fails = lay.failures
        c["txtChecks"].Text = SV.headline(lay.checks) + (u"  " + fails[0].text if fails else u"")
        c["txtChecks"].Foreground = UT.sev_brush(SV.worst(lay.checks), dark)
        UC.fill(self.w, c["pnlChecks"], lay.checks, on_pick=lambda ch: self.select((ch.keys or (None,))[0]))
        c["lbWhy"].Items.Clear()
        for s in self._m_about(lay):
            c["lbWhy"].Items.Add(self._line(u"• " + s, None))
        c["lbWhy"].Items.Add(self._line(u"• Click a stall, urinal, lavatory or the entry door to move it.", "grey"))
        self.show_size(lay.W, lay.D)
        looking = self._m_look()
        self._m_fixes()
        self._m_selected()
        self._draw()
        c["btnPlace"].IsEnabled = not self._busy
        c["btnMUndo"].IsEnabled = bool(self.mundo)
        c["btnMMakeRoom"].IsEnabled = not lay.passed
        if status:
            self.app.say(status + (u"" if lay.passed or sev is not None else
                                   u" {0} to fix - see How to pass.".format(len(fails))),
                         sev if lay.passed or sev is not None else SV.FAIL)
        elif lay.passed:
            self.app.say(u"Ready. Click an item in the plan to move it; Place when you are done.")
        else:
            self.app.say(u"{0} to fix - see How to pass.".format(len(fails)), SV.FAIL)
        if looking:
            self.app.working(u"Looking for what would make it pass…", keep=True)

    def _m_about(self, lay):
        """What the room goes by: the room that is there, its size, the pair."""
        out, st = [], self.mstate
        if self.space is not None:
            out.append(u"Within the walls of {0}; {1}.".format(
                self.space.get("name") or u"the room", u"its door stays" if self.space["door"] is not None else
                u"it has no door yet: one is added"))
        elif self.edit is None and not self.chk("chkFitSpace"):
            out.append(u"The smallest room these fixtures pass in. Pick a room to lay them out within its walls.")
        if self.space is not None or self.chk("chkFitSpace"):
            W, D = M.needed_size(self.m_counts(), lav=lay.lav_spec)
            if not lay.passed and (W > st["W"] + 0.5 or D > st["D"] + 0.5):
                out.append(u"These fixtures take about {0} x {1}.".format(C.fmt_ft_in(W), C.fmt_ft_in(D)))
        pair = self.m_pair()
        if pair and self.mother is not None:
            o = M.realize(self.mother)
            _g, space, why = self.m_gap(lay, o, pair)
            out.append(u"{0}: {1}. {2}".format(MP.NAMES[pair], o.describe(), u"It passes." if o.passed else
                                               u"{0} to fix: click it in the plan to arrange it.".format(len(o.failures))))
            out.append(u"Wet wall: {0:g}\" of pipe space between the two back walls ({1}); the plumbing design confirms "
                       u"it.".format(space, why) if pair == "back" else
                       u"Wet walls: both back walls in one line, all the WCs and urinals on them.")
        return out

    def _m_beside(self, lay):
        """The other room of the pair for planview: [(outline, fixture outlines, label)] in this room's (u, v)."""
        pair = self.m_pair()
        if pair is None or self.mother is None:
            return ()
        o = M.realize(self.mother)
        to = MP.to_first(pair, self.m_gap(lay, o, pair)[0], lay.W, o.W)

        def rect(r):
            return [to(r[0], r[1]), to(r[2], r[1]), to(r[2], r[3]), to(r[0], r[3])]
        items = [rect(i.body) for i in MV.insts(o) if i.body is not None]
        d = MV.entry_door(o)
        if d is not None:
            a, b = [L.wall_point(d["wall"], d[k], 0.0, o.W, o.D) for k in ("hinge_a", "latch_a")]
            nu, nv = L.wall_normal(d["wall"])
            k = d["leaf"] * (1.0 if d["swing"] == "in" else -1.0)
            items.append([to(*a), to(a[0] + nu * k, a[1] + nv * k), to(*b)])
        return [(rect((0.0, 0.0, o.W, o.D)), items, u"{0}'S ROOM{1}".format(
            o.sex.upper(), u"" if o.passed else u" ({0} TO FIX)".format(len(o.failures))))]

    def _m_moved_walls(self, lay):
        """As createtab._moved_walls: where the walls the plan has moved out stand now."""
        if self.space is None:
            return []
        return [(L.wall_point(w, 0.0, i, lay.W, lay.D), L.wall_point(w, M.wall_len(w, lay.W, lay.D), i, lay.W, lay.D),
                 u"stands here: out " + C.fmt_ft_in(i)) for w, i in self.wall_moves.items() if i]

    def m_plan_data(self):
        lay = self.layout
        if lay is None or not getattr(lay, "multi", False):
            return None
        sc = MV.Scene(lay)
        ft = self.sel("cbWallFinish").thickness if self.sel("cbWallFinish") is not None else 0.0
        g = self.world_map(lay)
        f = MV.view_f(lay) if g is None else PV.as_in_view(g)
        drain, how = self.drain_plan(lay, sc, g, f, ft + B.DEFAULT_PARTITION_IN / 2.0)
        self.compass.note(how)
        return PV.PlanData(sc, f, wall_t=ft + B.DEFAULT_PARTITION_IN, checks=lay.checks,
                           corridor={"depth": None, "rays": (), "label": u"CORRIDOR"}, walls=False,
                           unknown=[((r.u0, r.v0, r.u1, r.v1), None) for _k, r in M.obstacle_rects(lay)],
                           beside=self._m_beside(lay), moved=self._m_moved_walls(lay), drain=drain, view_note=u"As in the Revit view" if g is not None else
                           u"Seen from the corridor (the entry wall at the bottom)")

    def m_mates(self, key):
        """Selection ids drawn as selected for `key`: a stall with all its parts."""
        lay = self.layout
        o = M.owner(key) if key else None
        if o is None or lay is None:
            return []
        if o == "door":
            return ["door"]
        return [it.key for it in lay.items if M.owner(it.key) == o] or [o]

    def _m_selected(self):
        """The Arrange panel for what is selected."""
        c = self.c
        key = M.owner(self.sel_key) if self.sel_key else None
        kind = ME.kind_of(key) if key else None
        st = self.mstate
        if kind is None:
            c["txtSelName"].Text = u"Nothing selected"
            c["txtSelKind"].Text = u"Click a stall, urinal, lavatory or the entry door in the plan."
            c["txtBarSel"].Text = u"Click an item to move it"
        else:
            c["txtSelName"].Text = u"Entry door" if kind == "door" else M.nice(key).capitalize()
            wall = ME.wall_of(st, key)
            pos = ME.position(st, key)
            extra = u""
            if kind == "stall":
                x = [s for s in st["stalls"] if s["key"] == key][0]
                extra = u", {0} stall, WC on its {1}".format(x["kind"], M.stall_hand(x, st["W"]))
            elif kind == "door":
                d = st["door"]
                extra = u", swings {0}".format(d["swing"])
            c["txtSelKind"].Text = u"On the {0} wall at {1}{2}".format(wall, C.fmt_ft_in(pos), extra)
            c["txtBarSel"].Text = u"{0}, {1} along the {2} wall".format(c["txtSelName"].Text, C.fmt_ft_in(pos), wall)
        held = kind == "door" and ME.door_held(st)
        if held:
            c["txtSelKind"].Text += u". It stands in the room: it stays."
        for n in ("btnMLeft", "btnMRight"):
            c[n].IsEnabled = kind is not None and not held
        c["btnMFlip"].IsEnabled = kind in ("stall", "door") and not held
        c["btnMSwing"].IsEnabled = kind == "door" and not held
        c["btnMRemove"].IsEnabled = bool(key) and ME.can_remove(st, key)
        self._filling = True
        try:
            c["cbMWall"].IsEnabled = kind in ("lav", "baby") or (kind == "door" and not held and not st.get("in_room"))
            c["tbMOff"].IsEnabled = kind is not None and not held
            c["tbMOff"].Text = self.format_length(pos) if kind is not None else u""
            combo = TYPE_COMBO.get(self._m_type_kind(key))
            c["cbMType"].IsEnabled = combo is not None
            c["cbMType"].ItemsSource = list(self.c[combo].ItemsSource) if combo else []
            c["cbMType"].SelectedIndex = self.c[combo].SelectedIndex if combo else -1
            w = ME.wall_of(st, key) if kind else None
            c["cbMWall"].SelectedIndex = [o.Key for o in WALL_OPTS].index(w) if w in ("back", "front", "left", "right") \
                else -1
        finally:
            self._filling = False
        c["txtMHint"].Text = (u"◀ ▶ or the arrow keys: 6\" a step, Shift 1\". Delete takes it out, Esc clears the "
                              u"selection, Ctrl+Z undoes.")
        lay = self.layout
        mine = [x for x in lay.checks if any(M.owner(k) == key for k in (x.keys or ()))] if (lay and key) else []
        UC.fill(self.w, c["pnlMChecks"], mine if key else (lay.checks if lay else []))

    def _m_fixes(self):
        """How to pass: the moves that clear what fails, as buttons."""
        c, lay = self.c, self.layout
        sp = c["spFixes"]
        sp.Children.Clear()
        if lay is None or lay.passed:
            c["pnlFix"].Visibility = Visibility.Collapsed
            return
        c["pnlFix"].Visibility = Visibility.Visible
        n = len(lay.failures)
        c["txtFixHead"].Text = u"How to pass  ({0} check{1} fail{2})".format(n, u"" if n == 1 else u"s",
                                                                          u"s" if n == 1 else u"")
        for x in lay.failures[:3]:
            sp.Children.Add(self._line(SV.mark(SV.FAIL) + u" " + x.text, SV.FAIL))
        try:
            fixes = ME.fixes(self.mstate, self.mmoved)
        except Exception:
            fixes = []
        there, offers = self.space is not None and self.edit is None, self._m_offers
        if fixes:
            sp.Children.Add(self._line(u"Moves that clear it (click to apply):", None, True))
        elif not there:
            sp.Children.Add(self._line(u"No single move clears it: make the room bigger (Size), take something out, or "
                                       u"Arrange for me.", "grey"))
        for f in fixes:
            left = len(M.realize(f.state).failures)
            sp.Children.Add(self._fix_button(f.label, u"then it passes" if left == 0 else u"then {0} still fail{1}".format(
                left, u"s" if left == 1 else u""), left, f, self._m_fix_clicked))
        if not there or offers is None:
            return
        if not isinstance(offers, list):
            sp.Children.Add(self._line(u"Looking for the least change that makes it pass…", "grey"))
            return
        self._held_walls(sp, offers)
        if not offers:
            sp.Children.Add(self._line(u"Nothing tried makes these stalls fit here: not walls moved up to {0} each, not one or "
                                       u"two fixtures less.".format(C.fmt_ft_in(L.MOVE_MAX)), "grey"))
            return
        sp.Children.Add(self._line(u"To fit this room (tested; click to apply):", None, True))
        for f in offers:
            if f["action"] == "walls":          # named as the model has them
                f["label"] = u"Move {0} out".format(self.moves_text(f["payload"][0]))
            sp.Children.Add(self._fix_button(f["label"], f["detail"], f["left"], f, self._m_offer_clicked))

    def _m_wall_limits(self):
        """createtab.wall_limits, the corridor wall only as far as the corridor stays wide enough for the entry door."""
        out, cfg, sp = self.wall_limits(), self.config(), self.space
        if out.get("front") != 0.0 and "front" in out and cfg.corridor_w:
            swing, n = (sp["door"] or {}).get("swing", "in"), 0
            while n < L.MOVE_MAX and not L.corridor_blocks(L._relaxed(cfg, corridor_w=cfg.corridor_w - n - 1), swing):
                n += 1
            out["front"] = float(n) if out["front"] is None else min(out["front"], float(n))
        return out

    def _m_look(self):
        """In the background: the least change that makes the stalls fit the room that is there (multifix). True when
        it was started."""
        self._m_offers, st = None, self.mstate
        if self.space is None or self.edit is not None or not [x for x in self.layout.failures if x.ref != M.COUNT_REF]:
            return False
        asked, typed = self.m_asked()
        counts = self.m_counts() if typed else self.m_counts(base=M.Counts(*M.SMALLER[self.m_sex()][-1]))
        sp, specs, sex, limits, hand = self._m_space(), self._m_specs(), self.m_sex(), self._m_wall_limits(), not self.mfresh
        self._m_offers = u"…"
        self._m_tok = tok = getattr(self, "_m_tok", 0) + 1

        def work():
            try:
                got = MX.room_fixes(counts, sp, specs, sex, limits, hand, asked if typed else None)
            except Exception:
                got = []

            def show():
                if tok == self._m_tok and not self._computing:
                    self.app.worked()
                if self.mstate is st:
                    self._m_offers = got
                    self._m_fixes()
            self.w.Dispatcher.BeginInvoke(Action(show))
        th = Thread(ThreadStart(work))
        th.IsBackground = True
        th.Start()
        return True

    def _m_offer_clicked(self, sender, args):
        """Take an offer: the walls move in the plan (Place moves them in Revit), or the stall setup holds one less."""
        f, was = sender.Tag, self.mstate
        if f["action"] == "walls":
            for k, i in f["payload"][0].items():
                self.wall_moves[k] = self.wall_moves.get(k, 0) + i
        elif f["action"] == "m_less":
            setup = self.m_setup()
            for k, n in f["payload"].items():
                setup[[name for name, _o in SETUP].index({"urinals": "cbMUr", "lav": "cbMLav", "wc": "cbMWc"}[k])] = str(n)
            self._m_set_setup(setup)
        self.sel_key = None

        def then(st):
            self.m_apply(st, u"Applied: {0}.".format(f["label"]), None, moved=False)
            self.mfresh = self.mstate is not was
        self._m_start(then)

    def _m_fix_clicked(self, sender, args):
        f = sender.Tag
        self.m_apply(f.state, f.label + u".", f.key, moved=False)

    # -- changes -----------------------------------------------------------------------------------------------------
    def m_apply(self, state, status, key=None, moved=True):
        """Take a new arrangement (undo keeps the one before)."""
        if state is None or state == self.mstate:
            return
        if key == "door" and ME.door_held(self.mstate):
            return self.app.say(u"The entry door stands in the room: it stays. Move it in Revit.", SV.WARN)
        self.mundo.append(self.mstate)
        del self.mundo[:-UNDO_MAX]
        self.mfresh = False
        self.mstate = state
        if moved and key:
            self.mmoved = M.owner(key)
        if key:
            self.sel_key = M.owner(key)
        self._m_other()
        self.m_show(status, None)

    def m_step(self, sign, small=None):
        key = M.owner(self.sel_key) if self.sel_key else None
        if not key or ME.kind_of(key) is None or self.mstate is None or not self.c["btnMLeft"].IsEnabled:
            return
        if small is None:
            small = shift_down()
        d = sign * self._on_screen(ME.wall_of(self.mstate, key)) * (1.0 if small else ME.STEP)
        before = M.realize(self.mstate)
        st = ME.move(self.mstate, key, d)
        if ME.position(st, key) == ME.position(self.mstate, key):
            self.app.say(u"Not moved: {0} is at the end of its wall.".format(M.nice(key)), SV.WARN)
            return
        self._m_take_move(st, key, before, u"Moved {0} {1:g}\".".format(M.nice(key), abs(d)))

    def _m_take_move(self, st, key, before, done):
        """A move is kept when it breaks nothing; else what is in the way gives way (not `key`); else it is refused,
        with the moves that would clear it as buttons."""
        n0 = len(before.failures)
        after = M.realize(st)
        if len(after.failures) <= n0:
            return self.m_apply(st, done, key)
        made, labels = ME.make_room(st, key, keep=key)
        if len(M.realize(made).failures) <= n0:
            return self.m_apply(made, done + u" Made room: " + u"; ".join(labels) + u".", key)
        new = [x for x in after.failures if x.text not in set(y.text for y in before.failures)]
        why = new[0].text if new else after.failures[0].text
        self.app.say(u"Not moved: {0}.".format(why), SV.FAIL)
        self._m_offer(st, key)

    def _m_offer(self, st, key):
        """Show what would make room for a move that was refused (How to pass), applying both."""
        c = self.c
        try:
            fixes = ME.fixes(st, key)
        except Exception:
            fixes = []
        if not fixes:
            return
        sp = c["spFixes"]
        c["pnlFix"].Visibility = Visibility.Visible
        c["txtFixHead"].Text = u"To make that move"
        sp.Children.Clear()
        for f in fixes:
            b = Button()
            b.Margin = Thickness(0, 2, 0, 0)
            b.Padding = Thickness(6, 3, 6, 3)
            b.SetResourceReference(Button.BackgroundProperty, "KitPanel")
            b.Content = u"Move {0} and {1}".format(M.nice(key), f.label[0].lower() + f.label[1:])
            b.Tag = (f, key)
            b.Click += lambda s, e: self.m_apply(s.Tag[0].state, s.Tag[0].label + u".", s.Tag[1])
            sp.Children.Add(b)

    def m_swing(self):
        self.m_apply(ME.swing_door(self.mstate), u"Entry door swing changed.", "door")

    def m_flip(self):
        key = M.owner(self.sel_key) if self.sel_key else None
        k = ME.kind_of(key) if key else None
        if k == "door":
            self.m_apply(ME.flip_door(self.mstate), u"Entry door hinge moved to the other end.", "door")
        elif k == "stall":
            x = [s for s in self.mstate["stalls"] if s["key"] == key][0]
            if M.stall_hand(x, self.mstate["W"]) != x.get("hand", "left") or x["u0"] < 0.01 or \
                    x["u0"] + x["w"] > self.mstate["W"] - 0.01:
                self.app.say(u"Its WC stays on the room wall's side (the grab bar is on that wall).", SV.WARN)
                return
            self.m_apply(ME.flip_stall(self.mstate, key), u"{0}: WC to the other side.".format(M.nice(key)), key)

    def m_remove(self):
        key = M.owner(self.sel_key) if self.sel_key else None
        if not key or not ME.can_remove(self.mstate, key):
            return
        self.sel_key = None
        self.m_apply(ME.remove(self.mstate, key), u"Took out {0}.".format(M.nice(key)), None)

    def m_add(self, kind):
        st, key, why = ME.place_new(self.mstate, kind)
        if key is None:
            return self.m_show(why + u". Make room first (move or take something out), then add it.", SV.WARN)
        self.m_apply(st, u"Added {0}.".format(M.nice(key)), key)

    def _m_type_kind(self, key):
        """'wc' | 'lav' | 'urinal' | None: the fixture type the selection takes (a stall: its WC's)."""
        k = ME.kind_of(key) if key else None
        return {"stall": "wc", "lav": "lav", "urinal": "urinal"}.get(k)

    def _m_off_typed(self, sender, args):
        """The offset typed for what is selected, Enter: it moves there (as a step would)."""
        if self._filling or args.Key != Key.Enter or not self.is_multi():
            return
        key = M.owner(self.sel_key) if self.sel_key else None
        at = self.parse_length(self.c["tbMOff"].Text)
        if not key or at is None or ME.position(self.mstate, key) is None:
            return self._m_selected()
        args.Handled = True
        before = M.realize(self.mstate)
        st = ME.move_to(self.mstate, key, at)
        self._m_take_move(st, key, before, u"{0} at {1} along the {2} wall.".format(
            u"Entry door" if key == "door" else M.nice(key).capitalize(), C.fmt_ft_in(ME.position(st, key)),
            ME.wall_of(st, key)))

    def _m_type_picked(self, sender, args):
        """A type picked for what is selected: the room's setting for its kind (every one of them takes it)."""
        if self._filling or not self.is_multi():
            return
        key = M.owner(self.sel_key) if self.sel_key else None
        combo = TYPE_COMBO.get(self._m_type_kind(key))
        i = self.c["cbMType"].SelectedIndex
        if combo and i >= 0 and self.c[combo].SelectedIndex != i:
            self.c[combo].SelectedIndex = i                 # the setting: the room follows (m_recompute)

    def _m_wall_picked(self, sender, args):
        if self._filling or not self.is_multi():
            return
        key = M.owner(self.sel_key) if self.sel_key else None
        o = self.c["cbMWall"].SelectedItem
        if not key or o is None or ME.kind_of(key) not in ("lav", "door", "baby") or ME.wall_of(self.mstate, key) == o.Key:
            return
        before = M.realize(self.mstate)
        st = ME.to_wall(self.mstate, key, o.Key)
        self._m_take_move(st, key, before, u"{0} on the {1} wall.".format(
            u"Entry door" if key == "door" else M.nice(key).capitalize(), o.Key))

    def m_undo(self):
        if not self.mundo:
            return
        self.mstate, self.mfresh = self.mundo.pop(), False
        self._m_set_setup(self.mstate.get("setup"))             # the stall setup it was made with
        if self.space is not None:
            self.wall_moves = dict(self.mstate.get("walls") or {})
        self._m_other()
        self.m_show(u"Undone.")

    def m_make_room(self):
        st, labels = ME.make_room(self.mstate, self.mmoved)
        if not labels:
            return self.app.say(u"No move clears it: make the room bigger, take something out, or Arrange for me.",
                                SV.WARN)
        self.m_apply(st, u"Made room: " + u"; ".join(labels) + u".", None, moved=False)

    def m_arrange(self):
        self.sel_key = None
        hand = not self.mfresh or bool(self.wall_moves)
        self.wall_moves = {}                    # within the walls that stand

        def then(st):
            self.m_apply(st, u"A new arrangement{0}.".format(u" (Undo brings yours back)" if hand else u""), None,
                         moved=False)
            self.mfresh = True
        self._m_start(then)

    def _m_key(self, sender, e):
        """Arrow keys step, Delete takes out, Esc clears, Ctrl+Z undoes: on the Create tab, not while typing."""
        try:
            if self.layout is None or not self.app.tabCreate.IsSelected:
                return
            fe = Keyboard.FocusedElement
            if fe is not None and fe.GetType().Name in ("TextBox", "ComboBox", "ComboBoxItem", "ListBox",
                                                               "ListBoxItem", "TabItem"):
                return
            k = e.Key
            if k == Key.Z and Keyboard.Modifiers & ModifierKeys.Control:
                self.undo()
            elif self.sel_key is None:
                return
            elif k in (Key.Left, Key.Down):
                self.step_item(-1)
            elif k in (Key.Right, Key.Up):
                self.step_item(1)
            elif k == Key.Delete:
                self.take_out()
            elif k == Key.Escape:
                self.select(None)
            else:
                return
            e.Handled = True
        except Exception:
            pass

    # -- placing -----------------------------------------------------------------------------------------------------
    def m_place(self):
        """Place the room along a line on the corridor wall's room-side face (Revit API context)."""
        try:
            doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
            if getattr(doc.ActiveView, "GenLevel", None) is None:
                return self._done(u"Not placed: open a floor plan to place the restroom.", SV.FAIL)
            lay = self.layout
            if lay is None:
                return self._done(u"Not placed: there is no arrangement yet.")
            pair = self.m_pair()
            other = M.realize(self.mother) if pair and self.mother is not None else None
            sp = self.space
            if sp is not None:
                room, wall = doc.GetElement(sp["room"]), doc.GetElement(sp["wall"])
                was, self._space_why = self._m_room(), None
                if room is None or wall is None or not self._read_space(room, wall):
                    return self._done(u"Not placed: " + (self._space_why or u"pick the room again."), SV.FAIL)
                sp = self.space
                if self._m_room() != was:
                    self._dispatch(self.recompute)
                    return self._done(u"The room changed in Revit: look at the new arrangement, then Place.", SV.WARN)
                from adarestroom import roommodel as RM
                there = RM.existing_item_conflicts(sp["found"], ("wc", "lav", "urinal", "grab_back"))
                if there:
                    return self._done(u"Not placed: the room has fixtures already ({0}). Take them out, or pick another "
                                      u"room.".format(u", ".join(f.name for f in there[:5])), SV.FAIL)
            self._save_last()
            bad = lay.failures + (other.failures if other is not None else [])
            if bad and not forms.alert(u"{0} check(s) fail:\n\n{1}\n\nPlace it anyway, for study?".format(
                    len(bad), u"\n".join(u"- " + x.text for x in bad[:8])), yes=True, no=True):
                return self._done(u"Not placed.")
            if sp is not None and self.wall_moves and not forms.alert(u"Place the stalls in {0}?\n\n".format(sp["name"]) +
                                                                      self._walls_question(), yes=True, no=True):
                return self._done(u"Not placed.")
            from adarestroom.createtab import get_level, move_walls, _options, _apply_layout_and_networks, _plumbing_failed
            level = get_level(doc)
            if level is None:
                return self._done(u"Not placed: there is no Level in the project.", SV.FAIL)
            opts = _options(self, 1)
            t_in = opts.wall_finish.thickness
            frame = None
            if sp is None:
                try:
                    b = self.line_base or placing.pick_base(uidoc, u"restroom", u"corridor wall")
                    self.line_base = None
                    frame = MV.frame_from(b.origin, b.origin + b.along, b.origin + b.into, lay, t_in, XYZ, B.IN)
                except OperationCanceledException:
                    return self._done(u"Placing cancelled.")
                if frame is None:
                    return self._done(u"Not placed.")
            names = list(MB.needed_families(lay))
            names += [n for n in (MB.needed_families(other) if other is not None else ()) if n not in names]
            with forms.ProgressBar(title="Loading ODI restroom families ({value} of {max_value})") as pb:
                def prog(i, n, name):
                    pb.update_progress(i, n)
                fams, how = F.ensure_families(doc, HOST_APP.app, self.resources_dir, names, prog)
            store = dict(self.save_store(), multi_other=None, m_pair="none")

            def build():
                if sp is not None:              # the walls first: one undo, and nothing stays when one fails
                    at = move_walls(doc, room, wall, sp, self.wall_moves) if self.wall_moves else sp
                    return MB.build_in_room(doc, lay, at, opts, fams, store)
                if other is None:
                    return MB.build(doc, lay, frame[0], frame[1], frame[2], level, opts, fams, settings=store)
                st2 = dict(store, room_type=other.sex, multi_state=copy.deepcopy(self.mother))
                st2.update(zip([SETUP_KEYS[n] for n, _o in SETUP], self.mother.get("setup") or ()))
                return MB.build_pair(doc, lay, other, pair, self.m_gap(lay, other, pair)[0], frame, level, opts, fams,
                                     store, st2)
            try:
                res, pipe_lines = _apply_layout_and_networks(doc, self, build)
            except ValueError as ex:            # a wall did not move: said in its own words, nothing changed
                if not self.wall_moves:
                    return self._failed(u"Not placed: the restroom layout failed.")
                return self._done(u"Not placed: {0}".format(ex), SV.FAIL)
            except Exception:
                return self._failed(u"Not placed: the restroom layout failed.")
            self.wall_moves = {}
            lines = [u"Placed a multi-user restroom: ODI Restroom ID {0}".format(res["rid"]), lay.describe()]
            if other is not None:
                lines += [u"{0}: ODI Restroom ID {1}".format(MP.NAMES[pair], res["rid2"]), other.describe()]
            if sp is not None:
                self.space = None
                self._dispatch(self._sync_enabled)
            lines += [u"  " + n for n in res["notes"]]
            lines += pipe_lines
            self._dispatch(lambda: self._show_placed(lines))
            if _plumbing_failed(pipe_lines):
                self._done(u"Placed. Pipes, ducts or circuits leave something to fix: see Systems.", SV.WARN)
            else:
                self._done(u"Placed {0}.".format(res["rid"]), SV.OK if lay.passed else SV.WARN)
            self._read_back(res, u"Placed", sp is not None)
        except Exception:
            self._failed(u"Not placed: something went wrong.")

    # -- edit a placed multi-user room ----------------------------------------------------------------------------
    def m_start_edit(self, doc, info):
        """Edit mode for a placed multi-user restroom (Revit API context): its arrangement as it stands now -
        stalls, urinals, lavatories and the entry door where you moved them in Revit."""
        got = MR.read_state(doc, info)
        if got is None:
            return False
        state, changes = got
        st = dict(info.settings or {})
        st["users"] = "multi"
        st["multi_state"] = state
        st["multi_other"], st["m_pair"] = None, "none"
        if state.get("in_room"):                # its door is the room's own
            state["door_fixed"] = state.get("door") is not None
        st["tbCount"] = "1"
        self.edit, self.space, self.line_base = info, None, None
        self.edit_alike, self.edit_in_row = 1, False
        self.reading, self.review, self.pick, self.sel_key = None, None, None, None
        self.edit_problems = [u"As it stands in the model: " + u"; ".join(changes)] if changes else []
        self.user_pins = {}
        self.load_store(st)
        self.audit_decisions = None
        self._dispatch(self._clear_audit)
        self._dispatch(self._setup_edit)
        return True

    def m_update(self):
        """Update the edited multi-user restroom in place (Revit API context): its base walls and Room stay; the
        fixtures, partitions, grab bars and entry door are placed again as arranged; drains and water after."""
        try:
            doc = HOST_APP.doc
            lay, info = self.layout, self.edit
            if lay is None or info is None:
                return self._done(u"Not updated.")
            if lay.failures and not forms.alert(u"{0} check(s) fail:\n\n{1}\n\nUpdate it anyway?".format(
                    len(lay.failures), u"\n".join(u"- " + x.text for x in lay.failures[:8])), yes=True, no=True):
                return self._done(u"Not updated.")
            from adarestroom.createtab import _options, _apply_layout_and_networks, _plumbing_failed
            from adarestroom import dwv as DWV
            opts = _options(self, 1)
            names = MB.needed_families(lay)
            fams, _how = F.ensure_families(doc, HOST_APP.app, self.resources_dir, names, None)
            old_rids = DWV.row_rids(doc, info, self.level)
            try:
                res, pipe_lines = _apply_layout_and_networks(
                    doc, self, lambda: MB.update(doc, info, lay, opts, fams, settings=self.save_store(),
                                                 door_symbol=opts.door_symbol if self.chk("chkBaseWalls") else None),
                    old_rids)
            except Exception:
                return self._failed(u"Not updated: the restroom layout failed.")
            lines = [u"Updated the multi-user restroom {0}".format(res["rid"]), lay.describe()]
            lines += [u"  " + n for n in res["notes"]]
            lines += pipe_lines
            self._dispatch(lambda: self._show_placed(lines))
            if _plumbing_failed(pipe_lines):
                self._done(u"Updated. Pipes, ducts or circuits leave something to fix: see Systems.", SV.WARN)
            else:
                self._done(u"Updated {0}. It is open in the Check tab when you want to review it.".format(res["rid"]),
                           SV.OK if lay.passed else SV.WARN)
            self._read_back(res, u"Updated", True)        # keep editing what stands there now
        except Exception:
            self._failed(u"Not updated: something went wrong.")


def _m_arrange(job):
    """The new arrangement (any thread): the count asked for; with nothing typed, the most of the smaller counts that the
    room holds."""
    (W, D), (wc, lav, ur), sex, door, obstacles, baby = job["size"], job["specs"], job["sex"], job["door"], \
        job["obstacles"], job["baby"]
    cnt = job["cnt"]
    st = M.arrange(cnt, W, D, wc, lav, ur, sex, door, obstacles, baby=baby)
    if job["less"] and M.realize(st).failures:          # nothing typed: what the room holds
        for less in job["less"]:
            st2 = M.arrange(less, W, D, wc, lav, ur, sex, door, obstacles, baby=baby)
            if not M.realize(st2).failures:
                st, cnt = st2, less
                break
    need = job["asked"] if job["typed"] else cnt
    st["need"] = [need.wc, need.urinals, need.lav, need.ambulatory]
    st.update(job["extra"], assumed=not job["typed"])
    old = job["old"]
    if old is not None:
        st.update((k, old.get(k)) for k in ("room", "door_fixed", "in_room"))
    return st
