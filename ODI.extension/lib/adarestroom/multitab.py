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
from System.Windows import FontWeights, TextWrapping, Thickness, Visibility
from System.Windows.Controls import Button, StackPanel, TextBlock
from System.Windows.Input import Key, Keyboard, ModifierKeys

from Autodesk.Revit.DB import XYZ
from Autodesk.Revit.Exceptions import OperationCanceledException

from pyrevit import HOST_APP, forms

from adarestroom import builder as B
from adarestroom import catalog as C
from adarestroom import families as F
from adarestroom import multibuild as MB
from adarestroom import multiedit as ME
from adarestroom import multiread as MR
from adarestroom import multistall as M
from adarestroom import multiview as MV
from adarestroom import planview as PV
from odishared import placing
from odishared.ui import checks as UC
from odishared.ui import severity as SV
from odishared.ui import theme as UT

MULTI_CONTROLS = ("pnlMulti", "btnMLeft", "btnMRight", "btnMFlip", "btnMSwing", "btnMRemove", "cbMWall",
                  "btnMAddLav", "btnMAddUrinal", "btnMAddStall", "btnMUndo", "btnMMakeRoom", "btnMArrange", "txtMHint",
                  "pnlMChecks")
WALL_OPTS = [C.Option("back", u"Back wall (the stalls)"), C.Option("front", u"Entry wall (corridor)"),
             C.Option("left", u"Left wall"), C.Option("right", u"Right wall")]
UNDO_MAX = 50


def shift_down():
    return bool(Keyboard.Modifiers & ModifierKeys.Shift)


class MultiMixin(object):

    # -- set up ---------------------------------------------------------------------------------------------------
    def multi_init(self):
        self.mstate = None              # the arrangement (multistall state)
        self.mundo = []                 # earlier arrangements, newest last
        self.mmoved = None              # what the user moved last (fixes move the others first)
        self._multi_shown = None
        self.mfresh = False             # the arrangement is the count's own, nothing changed by hand yet
        c = self.c
        for n in MULTI_CONTROLS:
            c[n] = self.w.FindName(n)
        c["cbMWall"].ItemsSource = WALL_OPTS
        c["btnMLeft"].Click += lambda s, e: self.step_item(-1)
        c["btnMRight"].Click += lambda s, e: self.step_item(1)
        c["btnMFlip"].Click += lambda s, e: self.m_flip()
        c["btnMSwing"].Click += lambda s, e: self.m_apply(ME.swing_door(self.mstate), u"Entry door swing changed.",
                                                          "door")
        c["btnMRemove"].Click += lambda s, e: self.take_out()
        c["cbMWall"].SelectionChanged += self._m_wall_picked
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

    def m_counts(self):
        res, sex = self.fixture_count(), self.m_sex()
        if res is None or sex is None:
            return None
        return M.Counts.of(res[sex])

    def _m_specs(self):
        return self.sel("cbWC"), self.sel("cbLav"), self.sel("cbUrinal")

    def _m_size(self):
        if self.chk("chkFitSpace"):
            return self.length_in("tbAlong"), self.length_in("tbDeep")
        return None, None

    # -- the arrangement follows the settings without being re-planned ---------------------------------------------
    def m_recompute(self):
        """Settings changed (debounced): keep the arrangement, take only what the settings say (fixture choices,
        what the count asks for, a held size). A new one only when there is none yet or the room's sex changed."""
        c = self.c
        sex = self.m_sex()
        self._m_panels(True)
        if self.space is not None:          # a multi-user room is placed along a line, not within a room
            self.space = None
            self._clear_audit()
        if self.chk("rbPlaceWall"):
            self._filling = True
            c["rbPlaceRoom"].IsChecked = True
            self._filling = False
        self._sync_enabled()
        if sex is None:
            return self._m_message(u"A multi-user room is a men's or a women's room: pick Men or Women in Room type.")
        cnt = self.m_counts()
        if self.edit is not None and self.mstate is not None and self.mstate.get("sex") != sex:
            return self._m_message(u"This is a {0}'s room: Update keeps it one. Pick {1} again, or place a new "
                                   u"room.".format(self.mstate.get("sex"), self.mstate.get("sex", u"").title()))
        if self.mstate is None or self.mstate.get("sex") != sex:
            if cnt is None:
                return self._m_message(u"Type the occupancy and occupant load under Fixture count: the room holds what "
                                       u"the code asks for (IPC Table 2902.1).")
            self.mstate = self._m_start(cnt)
            self.mundo, self.mfresh = [], True
        elif self.mfresh and self.edit is None and cnt is not None and \
                self.mstate["need"] != [cnt.wc, cnt.urinals, cnt.lav, cnt.ambulatory]:
            self.mstate = self._m_start(cnt)        # still typing the load: nothing of yours in it to keep
        else:
            st = copy.deepcopy(self.mstate)
            wc, lav, ur = self._m_specs()
            st["wc"] = wc.Key if wc is not None else st["wc"]
            st["lav"] = lav.Key if lav is not None else st["lav"]
            if ur is not None and st.get("urinals"):
                st["urinal"] = ur.Key
            if cnt is not None:
                st["need"] = [cnt.wc, cnt.urinals, cnt.lav, cnt.ambulatory]
            W, D = self._m_size()
            if W and D and (abs(W - st["W"]) > 0.01 or abs(D - st["D"]) > 0.01):
                st = ME.resize(st, W, D)
            self.mstate = st
        self.m_show()

    def _m_start(self, cnt):
        wc, lav, ur = self._m_specs()
        W, D = self._m_size()
        if self.edit is not None and self.mstate is not None:      # editing: the walls stand, the size holds
            W, D = self.mstate["W"], self.mstate["D"]
        return M.start_state(cnt, W, D, wc, lav, ur if cnt.urinals else None, self.m_sex())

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
        c["txtSub"].Text = lay.describe() + u".  Arranged by hand: what you move stays where you put it. Settings shown grey are for single-user rooms."
        c["txtRoomName"].Text = u"Restroom: {0}, multi-user".format(lay.sex.capitalize())
        need = lay.counts
        c["txtRoomHead"].Text = u"The count asks for {0} WC, {1} urinal, {2} lavatory{3}".format(
            need.wc, need.urinals, need.lav, u" (one stall ambulatory)" if need.ambulatory else u"")
        fails = lay.failures
        c["txtChecks"].Text = SV.headline(lay.checks) + (u"  " + fails[0].text if fails else u"")
        c["txtChecks"].Foreground = UT.sev_brush(SV.worst(lay.checks), dark)
        UC.fill(self.w, c["pnlChecks"], lay.checks, on_pick=lambda ch: self.select((ch.keys or (None,))[0]))
        c["lbWhy"].Items.Clear()
        c["lbWhy"].Items.Add(self._line(u"• Click a stall, urinal, lavatory or the entry door to move it.", "grey"))
        self.show_size(lay.W, lay.D)
        self._m_fixes()
        self._m_selected()
        self._draw()
        c["btnPlace"].IsEnabled = not self._busy
        c["btnMUndo"].IsEnabled = bool(self.mundo)
        c["btnMMakeRoom"].IsEnabled = not lay.passed
        if status:
            self.app.say(status, sev)
        elif lay.passed:
            self.app.say(u"Ready. Click an item in the plan to move it; Place when you are done.")
        else:
            self.app.say(u"{0} to fix - see How to pass.".format(len(fails)), SV.FAIL)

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
                           drain=drain, view_note=u"As in the Revit view" if g is not None else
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
        for n in ("btnMLeft", "btnMRight"):
            c[n].IsEnabled = kind is not None
        c["btnMFlip"].IsEnabled = kind in ("stall", "door")
        c["btnMSwing"].IsEnabled = kind == "door"
        c["btnMRemove"].IsEnabled = bool(key) and ME.can_remove(st, key)
        self._filling = True
        try:
            c["cbMWall"].IsEnabled = kind in ("lav", "door")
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
        if not fixes:
            sp.Children.Add(self._line(u"No single move clears it: make the room bigger (Size), take something out, or "
                                       u"Arrange for me.", "grey"))
            return
        sp.Children.Add(self._line(u"Moves that clear it (click to apply):", None, True))
        dark = UT.is_dark(self.w)
        for f in fixes:
            b = Button()
            b.HorizontalContentAlignment = System.Windows.HorizontalAlignment.Stretch
            b.Margin = Thickness(0, 2, 0, 0)
            b.Padding = Thickness(6, 3, 6, 3)
            b.SetResourceReference(Button.BackgroundProperty, "KitPanel")
            tb = TextBlock()
            tb.TextWrapping = TextWrapping.Wrap
            tb.Text = f.label
            tb.FontWeight = FontWeights.SemiBold
            left = len(M.realize(f.state).failures)
            sub = TextBlock()
            sub.FontSize = 11
            sub.Text = u"then it passes" if left == 0 else u"then {0} still fail{1}".format(left, u"s" if left == 1 else u"")
            sub.Foreground = UT.sev_brush(SV.OK if left == 0 else SV.WARN, dark)
            box = StackPanel()
            box.Children.Add(tb)
            box.Children.Add(sub)
            b.Content = box
            b.Tag = f
            b.Click += self._m_fix_clicked
            sp.Children.Add(b)

    def _m_fix_clicked(self, sender, args):
        f = sender.Tag
        self.m_apply(f.state, f.label + u".", f.key, moved=False)

    # -- changes -----------------------------------------------------------------------------------------------------
    def m_apply(self, state, status, key=None, moved=True):
        """Take a new arrangement (undo keeps the one before)."""
        if state is None or state == self.mstate:
            return
        self.mundo.append(self.mstate)
        del self.mundo[:-UNDO_MAX]
        self.mfresh = False
        self.mstate = state
        if moved and key:
            self.mmoved = M.owner(key)
        if key:
            self.sel_key = M.owner(key)
        self.m_show(status, None)

    def m_step(self, sign, small=None):
        key = M.owner(self.sel_key) if self.sel_key else None
        if not key or ME.kind_of(key) is None or self.mstate is None:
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

    def _m_wall_picked(self, sender, args):
        if self._filling or not self.is_multi():
            return
        key = M.owner(self.sel_key) if self.sel_key else None
        o = self.c["cbMWall"].SelectedItem
        if not key or o is None or ME.kind_of(key) not in ("lav", "door") or ME.wall_of(self.mstate, key) == o.Key:
            return
        before = M.realize(self.mstate)
        st = ME.to_wall(self.mstate, key, o.Key)
        self._m_take_move(st, key, before, u"{0} on the {1} wall.".format(
            u"Entry door" if key == "door" else M.nice(key).capitalize(), o.Key))

    def m_undo(self):
        if not self.mundo:
            return
        self.mstate, self.mfresh = self.mundo.pop(), False
        self.m_show(u"Undone.")

    def m_make_room(self):
        st, labels = ME.make_room(self.mstate, self.mmoved)
        if not labels:
            return self.app.say(u"No move clears it: make the room bigger, take something out, or Arrange for me.",
                                SV.WARN)
        self.m_apply(st, u"Made room: " + u"; ".join(labels) + u".", None, moved=False)

    def m_arrange(self):
        cnt = self.m_counts()
        if cnt is None:
            return self.app.say(u"Type the occupancy and occupant load under Fixture count first.", SV.WARN)
        self.sel_key = None
        self.m_apply(self._m_start(cnt), u"A new arrangement from the fixture count (Undo brings yours back).", None,
                     moved=False)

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
            self._save_last()
            if lay.failures and not forms.alert(u"{0} check(s) fail:\n\n{1}\n\nPlace it anyway, for study?".format(
                    len(lay.failures), u"\n".join(u"- " + x.text for x in lay.failures[:8])), yes=True, no=True):
                return self._done(u"Not placed.")
            from adarestroom.createtab import get_level, _options, _apply_layout_and_networks, _plumbing_failed
            level = get_level(doc)
            if level is None:
                return self._done(u"Not placed: there is no Level in the project.", SV.FAIL)
            opts = _options(self, 1)
            t_in = opts.wall_finish.thickness
            try:
                b = self.line_base or placing.pick_base(uidoc, u"restroom", u"corridor wall")
                self.line_base = None
                frame = MV.frame_from(b.origin, b.origin + b.along, b.origin + b.into, lay, t_in, XYZ, B.IN)
            except OperationCanceledException:
                return self._done(u"Placing cancelled.")
            if frame is None:
                return self._done(u"Not placed.")
            names = MB.needed_families(lay)
            with forms.ProgressBar(title="Loading ODI restroom families ({value} of {max_value})") as pb:
                def prog(i, n, name):
                    pb.update_progress(i, n)
                fams, how = F.ensure_families(doc, HOST_APP.app, self.resources_dir, names, prog)
            try:
                res, pipe_lines = _apply_layout_and_networks(
                    doc, self, lambda: MB.build(doc, lay, frame[0], frame[1], frame[2], level, opts, fams,
                                                settings=self.save_store()))
            except Exception:
                return self._failed(u"Not placed: the restroom layout failed.")
            lines = [u"Placed a multi-user restroom: ODI Restroom ID {0}".format(res["rid"]), lay.describe()]
            lines += [u"  " + n for n in res["notes"]]
            lines += pipe_lines
            self._dispatch(lambda: self._show_placed(lines))
            if _plumbing_failed(pipe_lines):
                self._done(u"Placed. Pipes, ducts or circuits leave something to fix: see Systems.", SV.WARN)
            else:
                self._done(u"Placed {0}.".format(res["rid"]), SV.OK if lay.passed else SV.WARN)
            self.app.after_build(res)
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
            self.app.after_build(res)
            self.start_edit(res["restrooms"][0])          # keep editing what stands there now
        except Exception:
            self._failed(u"Not updated: something went wrong.")
