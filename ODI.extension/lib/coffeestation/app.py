# -*- coding: utf-8 -*-
"""Coffee Station: one modeless window, in the ODI look (odishared.ui: theme, form, checks, review markers, the
bridge to Revit). Properties on the left (machines, counter, wall, plumbing, power and light,
floor), the elevation and plan in the middle, the checks, schedule, circuits and numbers on the right. Every change
plans the station again; nothing is in the model until Place. Placing asks for the wall line (odishared.placing)
unless one was drawn. (Revit / IronPython.)"""

from odishared import jsontext as json
import os
import traceback

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

import System
from System.Windows import FontWeights, TextWrapping, Thickness, VerticalAlignment, Visibility
from System.Windows.Controls import Button, ComboBox, ComboBoxItem, Dock, DockPanel, ListBoxItem, TextBlock, TextBox
from System.Windows.Input import Key, Keyboard, ModifierKeys

from Autodesk.Revit.DB import BuiltInParameter, FilteredElementCollector, Line, Wall
from Autodesk.Revit.Exceptions import OperationCanceledException

from pyrevit import forms, script, HOST_APP
from pyrevit.revit import events
try:
    from pyrevit import EXEC_PARAMS
except Exception:
    EXEC_PARAMS = None

from coffeestation import arrange as AR
from coffeestation import builder as B
from coffeestation import catalog as C
from coffeestation import layout as L
from coffeestation import own as OWN
from coffeestation import preview as PV
from coffeestation import record as REC
from coffeestation import rules as R
from odishared.ui import checks as UC
from odishared.ui import form as FM
from odishared.ui import review as UR
from odishared.ui import severity as S
from odishared.ui import theme as UT
from odishared.ui import window as UW
from odishared import placing

ENVVAR_KEY = "ODI_COFFEE_STATION_WINDOW"
SETTINGS = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "pyRevit", "ODI_coffee_station.json")
UTILS = os.path.join(os.path.dirname(SETTINGS), "ODI_coffee_station_families.json")    # what prepared families state
KEEP = ("host_h", "max_len", "ret_backing", "ret_host_h", "ret_near")      # of one wall, not of the next station
KCL_URL = "https://app.kclcad.com/"


class ModelOpts(object):
    def __init__(self):
        self.panel, self.pipes, self.circuits, self.clearances = 0, True, True, True
        self.fam_dir = u""                 # where the last downloaded family was picked from


def _grey(tb):
    tb.SetResourceReference(TextBlock.ForegroundProperty, "KitTextLight")


class CoffeeApp(forms.WPFWindow, UW.Bridge):
    def __init__(self, resources_dir):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "app.xaml"), handle_esc=False,
                                 set_owner=True)
        UT.apply(self)
        self.resources_dir = resources_dir
        self._closing = False
        self.bridge(status=self.statusLabel, busy_buttons=[self.btnPlace, self.btnPick, self.btnPlane])
        self.placed, self.last = {}, []    # {rules.tag: [element ids]} and the summary of the station placed last
        self._exec_id = getattr(EXEC_PARAMS, "exec_id", None) if EXEC_PARAMS is not None else None
        self.cfg, self.opts = L.Config(), ModelOpts()
        self.base, self.base_note, self.ends = None, u"", None
        self.st, self.checks = None, []
        self._load()
        self._prepared()
        self.sel, self._undo, self._filling = None, [], False
        self._fix = None                   # (Config changes, the move to make again) behind the button of a refused move
        self.mode = "create"               # or "check": the placed stations of the model, read only
        self.unit = None                   # the placed station open in Create (builder.stations()): Place is Update
        self.found, self.ck = [], None     # Check: the placed stations, and the one picked
        self.old = []                      # Check: stations placed before the record, to read in ({"uid", "name"})
        self._want = None                  # the station to pick once the model is read again
        self._kept, self._stay = None, False       # Create's design while Check shows another
        self.view = PV.Preview(self.cvPlan, self._picked, self)
        self._build_form()
        self.btnLeft.Click += lambda s, e: self._move(-1)
        self.btnRight.Click += lambda s, e: self._move(1)
        self.btnRemove.Click += lambda s, e: self._apply(AR.remove(self.cfg, self.sel))
        self.btnAuto.Click += lambda s, e: self._apply(AR.auto(self.cfg))
        self.btnUndo.Click += self._undo_clicked
        self.btnFix.Click += self._fix_clicked
        self.cbKind.SelectionChanged += self._kind_changed
        self.PreviewKeyDown += self._key
        self.btnKcl.Click += self._kcl
        self.btnOwn.Click += self._own_clicked
        self.btnTurn.Click += self._turn
        self.btnPick.Click += self._pick
        self.btnPlane.Click += self._plane
        self.btnPlace.Click += self._place
        self.btnEdit.Click += self._edit
        self.btnNew.Click += self._new
        self.btnRead.Click += lambda s, e: self._read(True)
        self.lbPlaced.SelectionChanged += self._placed_picked
        self.tabs.SelectionChanged += self._tab_changed
        self.Activated += lambda s, e: self._read(False)
        for c in (self.chkPipes, self.chkZones, self.chkMarks):
            c.Click += lambda s, e: self._draw()
        self.Closed += self._on_closed
        self.form.load()
        self.recompute()
        self._open_selected()

    # -- placed stations: Update and Check ----------------------------------------------------------------------------
    def _open_selected(self):
        """Opened with a part of a placed station selected: straight to it."""
        try:
            ids = list(HOST_APP.uidoc.Selection.GetElementIds())
            s = B.station_of(HOST_APP.doc, ids) if ids else None
        except Exception:
            s = None
        if s is not None:
            self._open(s)

    def _open(self, s):
        """A placed station in Create: its design as recorded; the Primary button updates it."""
        self.unit = s
        self.cfg = REC.config(s["rec"])
        for k, v in (s["rec"].get("opts") or {}).items():
            if hasattr(self.opts, k) and v is not None:
                setattr(self.opts, k, v)
        self.placed = dict((t, [B.eid(i)]) for t, i in REC.tags(s["rec"]).items())
        self.base, self.sel = None, None
        del self._undo[:]
        self._buttons()
        self.form.load()
        self._fill_equip()
        self.recompute()
        self.say(u"{0} is open as it was placed. Change it, then Update: it is built again on the same line, with "
                 u"the same name, as one undo step. What was changed by hand on its parts in Revit is not "
                 u"kept.".format(s["name"]))

    def _buttons(self):
        check, placed = self.mode == "check", self.unit is not None
        show = lambda b, on: setattr(b, "Visibility", Visibility.Visible if on else Visibility.Collapsed)
        show(self.btnEdit, check)
        show(self.btnNew, placed and not check)
        show(self.btnPlace, not check)
        show(self.btnPick, not check and not placed)
        show(self.btnPlane, not check and not placed)
        show(self.svForm, not check)
        show(self.pnlPlaced, check)
        self.txtLeft.Text = u"Placed in the model" if check else u"Properties"
        self.btnPlace.Content = u"Update" if placed else u"Place\u2026"
        self.btnPlace.ToolTip = (u"Builds the placed station again as it is here: on the same line, with the same name. "
                                 u"One undo step. What was changed by hand on its parts in Revit is not kept."
                                 if placed else u"Places the station in the model: wall finish, cabinets, top, "
                                 u"machines, floor sink, pipes, outlets, circuits and lights. One undo step.")
        self.btnEdit.IsEnabled = check and self.ck is not None
        self.btnAuto.IsEnabled = not check

    def _new(self, s, e):
        self.unit, self.base = None, None
        self._buttons()
        if self.st is not None:
            self._render()
        self.say(u"A new station with the same design: Place asks for its line. The placed one stays as it is.")

    def _tab_changed(self, s, e):
        if e.OriginalSource is not self.tabs:
            return
        to = "check" if self.tabs.SelectedItem is self.tabCheck else "create"
        if to == self.mode:
            return
        self.mode = to
        self._offer(None)
        if to == "check":
            self._kept = (self.cfg, self.placed, list(self._undo))
            self.sel, self.ck = None, None
            self._buttons()
            self._show_placed()
            self._read(True)
        else:
            if self._kept is not None and not self._stay:
                self.cfg, self.placed, self._undo = self._kept
            self._kept, self._stay, self.ck, self.sel = None, False, None, None
            self._buttons()
            self.form.load()
            self._fill_equip()
            self.recompute()

    def _read(self, say):
        """Check reads the model: when its tab opens, on Read again, and whenever the window comes forward."""
        if self.mode != "check" or self.busy or self._closing:
            return
        self.run_in_revit(lambda: (B.stations(HOST_APP.doc, room=True), B.unrecorded(HOST_APP.doc)),
                          self._read_done, u"Reading the model..." if say else None)

    def _read_done(self, res, err):
        if err:
            self.say(u"The model could not be read: {0}".format(err), S.FAIL)
            return
        if self.mode != "check":
            return
        res, old = res or ([], [])
        key = lambda ss: json.dumps([(s["uid"], s["name"], s["rec"], sorted(s["now"].items()),
                                      sorted((s.get("seen") or {}).items())) for s in ss], sort_keys=True)
        same = key(res) == key(self.found) and old == self.old
        if same and (self.found or self.old):
            return
        keep = self._want or (self.ck["uid"] if self.ck else None)
        self._want = None
        self.found, self.old = res, old
        self._filling = True
        try:
            self.lbPlaced.Items.Clear()
            for s in res:
                it = ListBoxItem()
                it.Content = u"{0}   {1}".format(s["name"], C.fmt_ft_in(float(s["rec"].get("L") or 0.0)))
                it.Tag = s["uid"]
                self.lbPlaced.Items.Add(it)
            for s in old:                  # placed before the record: picking one reads it in
                it = ListBoxItem()
                it.Content = u"{0}   placed before records: pick it to read it in".format(s["name"])
                it.Tag = s["uid"]
                it.ToolTip = (u"Its design is read back from what it placed (the countertop, the machines, the "
                              u"walls) and kept with it, so Check and Update can open it. Nothing it placed changes.")
                self.lbPlaced.Items.Add(it)
        finally:
            self._filling = False
        if not res:
            self.ck = None
            self._show_placed()
            self.say(u"No coffee station placed with this tool is in the model." if not old else
                     u"{0} placed before records were kept: pick one to read it in.".format(
                         u", ".join(s["name"] for s in old)))
            return
        k = ([n for n, s in enumerate(res) if s["uid"] == keep] or [0])[0]
        self._filling = True
        try:
            self.lbPlaced.SelectedIndex = k
        finally:
            self._filling = False
        self._placed_picked(None, None)

    def _placed_picked(self, s, e):
        if self._filling or self.mode != "check":
            return
        k = self.lbPlaced.SelectedIndex
        if k >= len(self.found) and k - len(self.found) < len(self.old):
            self._adopt(self.old[k - len(self.found)])
            return
        self.ck = self.found[k] if 0 <= k < len(self.found) else None
        self.sel = None
        self._show_placed()

    def _adopt(self, s):
        """A station placed before the record: its design read back from the model and kept with it."""
        prepared = [o["name"] for o in (self.cfg.own or {}).values() if o.get("rec")]

        def done(res, err):
            if err:
                self.say(u"{0} could not be read in: {1}".format(s["name"], err), S.FAIL)
                return
            _rec, notes = res
            self._want = s["uid"]
            self.found = []
            self.say(u"{0} is read in (one undo step). {1}. Check shows what stands away from the design; Edit opens "
                     u"it to Update.".format(s["name"], u". ".join(notes)), S.OK)
            self._read(False)
        self.run_in_revit(lambda: B.adopt(HOST_APP.doc, s["uid"], prepared), done,
                          u"Reading {0} from the model...".format(s["name"]))

    def _show_placed(self):
        """Check: the station picked, as it was placed."""
        self._buttons()
        if self.ck is None:
            self.st, self.checks = None, []
            self.txtHeadline.Text = u"No placed coffee station is picked"
            self.txtChecks.Text = u""
            self.pnlChecks.Children.Clear()
            self.lbItems.Items.Clear()
            self.lbCircuits.Items.Clear()
            self.txtCalcs.Text = u""
            self.view.show(None)
            return
        self.cfg = REC.config(self.ck["rec"])
        self.placed = dict((t, [B.eid(i)]) for t, i in REC.tags(self.ck["rec"]).items())
        self.statusLabel.Text = u""
        self.recompute()

    def _edit(self, s, e):
        if self.ck is None:
            return
        st = self.ck
        self._stay = True
        self.tabs.SelectedItem = self.tabCreate            # back to Create, keeping what Check shows
        self._open(st)

    # -- settings -----------------------------------------------------------------------------------------------------
    def _load(self):
        try:
            with open(SETTINGS) as f:
                d = json.load(f)
            for k, v in d.get("cfg", {}).items():
                if hasattr(self.cfg, k) and k not in KEEP:
                    setattr(self.cfg, k, v)
            self.cfg.own = dict((k, o) for k, o in (self.cfg.own or {}).items()
                                if k in C.EQUIP and OWN.of(self.cfg, k) and os.path.isfile(o.get("path", u""))
                                and not o.get("rec"))
            for k, v in d.get("opts", {}).items():
                if hasattr(self.opts, k) and k != "panel":
                    setattr(self.opts, k, v)
        except Exception:
            pass

    def _prepared(self):
        """Families prepared with Prepare Family stand for their items, unless one was picked here."""
        self.prepared_cabs = {}
        if not self.resources_dir:
            return
        try:
            from coffeestation import prepare as PR
            from odishared import prepfamily as PF
            data = PF.load(self.resources_dir)
            own = dict(PR.own_entries(data, PF.folder(self.resources_dir)))
            self._family_utilities(own)
            own.update(self.cfg.own or {})
            self.cfg.own = own
            self.prepared_cabs = PR.cabinets(data)
        except Exception:
            pass

    def _family_utilities(self, own):
        """The power, water and drain each prepared family states, read from its file once and kept (UTILS) until
        the file changes. Runs where the Revit API may be used (the window's start)."""
        from coffeestation import ownrvt
        cache = {}
        try:
            with open(UTILS) as f:
                cache = json.load(f)
        except Exception:
            cache = {}
        if OWN.with_util(own, cache, lambda p: ownrvt.read_utilities(HOST_APP.app, p)):
            try:
                with open(UTILS, "w") as f:
                    json.dump(cache, f, indent=1)
            except Exception:
                pass

    def _save(self):
        try:
            with open(SETTINGS, "w") as f:
                cfg = self._kept[0] if self._kept else self.cfg         # Create's design, not the one Check shows
                json.dump({"cfg": dict((k, v) for k, v in cfg.__dict__.items() if k not in KEEP),
                           "opts": self.opts.__dict__}, f, indent=1)
        except Exception:
            pass

    # -- form ---------------------------------------------------------------------------------------------------------
    def _panels(self):
        try:
            from commkitchen import elecbuild as EB
            return [(0, u"None: assign them in Revit")] + [(i, n) for n, i in EB.panels(HOST_APP.doc)]
        except Exception:
            return [(0, u"None: assign them in Revit")]

    def _build_form(self):
        f = self.form = FM.Form(self, self.pnlForm, self._changed)

        def cfg():
            return self.cfg

        def opt():
            return self.opts
        self.pnlEquip = f.cat("equip", u"On the counter  (+ adds one, - takes one out)")
        self._fill_equip()

        f.cat("counter", u"Counter")
        f.combo(cfg, "flow", u"Customers walk", C.FLOWS, u"Cups first, then coffee, cold drinks, condiments, lids, "
                                                         u"trash, microwave")
        f.num(cfg, "prep_len", u"Condiment space (in)", u"Clear counter to set a cup down, pour and lid it", lo=18.0,
              hi=96.0)
        f.num(cfg, "counter_h", u"Top height (in)", u"34 in is the highest a customer in a wheelchair reaches over "
                                                    u"(ADA 308.3.2)", lo=28.0, hi=42.0)
        f.num(cfg, "counter_d", u"Depth (in)", lo=24.0, hi=42.0)
        f.combo(cfg, "top_mat", u"Top", C.TOPS)
        f.combo(cfg, "cab_mat", u"Cabinets", C.CABINETS)
        f.length(cfg, "max_len", u"Wall length there is", u"Blank: as long as it takes", blank=True)
        f.info("length")

        f.cat("shape", u"L shape")
        f.combo(cfg, "ell", u"Turn", C.ELLS, u"Inside: the return turns toward the customer, along the wall that meets "
                u"this one in an inside corner. Outside: it goes round the end of the wall, away from the customer",
                get=lambda v: v or "none", put=lambda k: None if k == "none" else k)
        f.combo(cfg, "ell_at", u"At", C.ENDS, u"The end of the run the return is at, as the customer faces the counter")
        f.length(cfg, "ell_len", u"Return length", u"From the corner of the walls along the return's own wall. Click a "
                                                   u"machine and use the arrows to take it round the corner",
                 default=72.0)
        f.info("corner")

        f.cat("wall", u"Wall behind")
        f.combo(cfg, "backing", u"Stands against", C.BACKINGS, u"Drawing the line on no wall chooses the half wall")
        f.num(cfg, "half_h", u"Half wall height (in)", lo=42.0, hi=84.0)
        f.combo(cfg, "finish", u"Finish", C.FINISHES, u"Smooth, durable, nonabsorbent, cleanable (FDA 6-101.11)")
        f.num(cfg, "ceiling_h", u"Ceiling height (in)", lo=90.0, hi=240.0)

        f.cat("plumbing", u"Plumbing")
        f.combo(cfg, "floor_sink", u"Floor sink", C.FLOOR_SINKS, u"Automatic: under the counter in an open bay below "
                                                                 u"the wettest machines, the lines shortest")
        f.anchor(cfg, "fs_anchor", u"Floor sink place", along=u"Along the counter", ends=C.ANCHOR_ENDS,
                 tip=u"To the floor sink's centre: along the counter from that end, and out from the face of the wall "
                     u"behind. The indirect waste lines run to it. On an L this is the main run's floor sink")
        f.check(opt, "pipes", u"Draw the indirect waste and cold water pipes")

        f.cat("power", u"Power and light")
        f.combo(cfg, "service", u"Service", C.SERVICES)
        f.combo(opt, "panel", u"Panel", self._panels(), u"The circuits go on this panel")
        f.check(opt, "circuits", u"Make the circuits")
        f.combo(cfg, "lights", u"Lights", C.LIGHTS)
        f.num(cfg, "light_h", u"Pendant height (in)", u"Underside above the floor; they hang in the open, no ceiling "
                                                      u"needed", lo=72.0, hi=144.0)

        f.cat("floor", u"Floor in front")
        f.num(cfg, "aisle", u"Clear in front (in)", u"36 in passes, 48 in lets two pass, 60 in lets a queue form",
              lo=24.0, hi=144.0)
        f.check(opt, "clearances", u"Draw the clearance zones")

    # -- what is on the counter ---------------------------------------------------------------------------------------
    def _fill_equip(self):
        """A row for every kind there is: how many, - and +."""
        p = self.pnlEquip
        p.Children.Clear()
        for title, keys in C.GROUPS:
            h = TextBlock()
            h.Text = title
            h.FontWeight = FontWeights.SemiBold
            _grey(h)
            h.Margin = Thickness(8, 6, 8, 2)
            p.Children.Add(h)
            for k in keys:
                eq, n = C.EQUIP[k], AR.count(self.cfg, k)
                d = DockPanel()
                d.Margin = Thickness(8, 1, 8, 1)
                d.ToolTip = u"{0}\n{1:g} x {2:g} x {3:g} in\n{4}".format(eq.label, eq.w, eq.d, eq.h, eq.ref)
                for text, step in ((u"-", -1), (None, 0), (u"+", 1)):
                    if step:
                        c = Button()
                        c.Content, c.Tag = text, (k, step)
                        c.Width, c.Height, c.MinWidth = 22.0, 20.0, 0.0
                        c.Padding = Thickness(0)
                        c.IsEnabled = n > 0 if step < 0 else n < C.MAX_OF_A_KIND
                        c.Click += self._equip_step
                    else:
                        c = TextBlock()
                        c.Text = u"{0}".format(n) if n else u""
                        c.Width = 20.0
                        c.TextAlignment = System.Windows.TextAlignment.Center
                        c.VerticalAlignment = VerticalAlignment.Center
                        c.FontWeight = FontWeights.SemiBold
                    DockPanel.SetDock(c, Dock.Left)
                    d.Children.Add(c)
                t = TextBlock()
                t.Text = eq.label
                t.Margin = Thickness(6, 0, 0, 0)
                t.VerticalAlignment = VerticalAlignment.Center
                t.TextTrimming = System.Windows.TextTrimming.CharacterEllipsis
                if n:
                    t.FontWeight = FontWeights.SemiBold
                d.Children.Add(t)
                p.Children.Add(d)

    def _equip_step(self, s, e):
        k, step = s.Tag
        self._apply(AR.add(self.cfg, k) if step > 0 else AR.remove(self.cfg, key=k))

    def _offer(self, fix):
        """The button that would let a refused move through: (its text, {Config attribute: value}, the move again)."""
        self._fix = fix
        self.btnFix.Visibility = Visibility.Visible if fix else Visibility.Collapsed
        if fix:
            self.btnFix.Content = fix[0]

    def _fix_clicked(self, s, e):
        if not self._fix:
            return
        _text, change, again = self._fix
        self._offer(None)
        for k, v in change.items():
            setattr(self.cfg, k, v)
        self.form.load()
        self.recompute()
        self._apply(again(), again)

    def _apply(self, r, again=None):
        """Takes the result of an arrange function: the new order, the selection, what to say. again: makes the same
        move once more, for the button that lifts what refused it."""
        self._offer(None)
        if self.mode == "check":
            self.say(u"Check only reads. Edit opens this station in Create, where it can be changed and updated.")
            return
        if r.text:
            self.say(r.text, None if r.ok else S.WARN)
        if not r.ok:
            if r.fix and again is not None:
                self._offer((r.fix[0], r.fix[1], again))
            return
        self._undo.append((self.cfg.order, self.cfg.ret_order, self.cfg.gaps, self.cfg.ret_gaps, self.sel))
        del self._undo[:-40]
        self.cfg, self.sel = r.cfg, r.sel
        self._fill_equip()
        self.recompute()

    def _undo_clicked(self, s, e):
        if not self._undo:
            return
        self.cfg.order, self.cfg.ret_order, self.cfg.gaps, self.cfg.ret_gaps, self.sel = self._undo.pop()
        self._offer(None)
        self.say(u"Undone.")
        self._fill_equip()
        self.recompute()

    def _move(self, d):
        if self.sel is None:
            return
        sel = self.sel
        fn = AR.nudge if (Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift else AR.move   # Shift: 1 in
        again = lambda: fn(self.cfg, sel, d)
        self._apply(again(), again)

    def _picked(self, inst):
        self.sel = inst.sel if inst is not None else None
        self._show_sel()
        self._draw()

    def _sel_inst(self):
        if self.st is None or self.sel is None:
            return None
        got = [i for leg in self.st.legs for i in leg.items if i.sel is not None and i.sel == self.sel]
        return got[0] if got else None

    def _show_sel(self):
        it = self._sel_inst()
        if it is None:
            self.sel = None
        on = it is not None
        edit = self.mode != "check"
        for b in (self.btnLeft, self.btnRight, self.btnRemove, self.cbKind):
            b.IsEnabled = on and edit
        self.btnUndo.IsEnabled = bool(self._undo) and edit
        self.txtSel.Text = it.name if on else u"Click an item to move it"
        self._filling = True
        try:
            FM.fill(self.cbKind, [(k, C.EQUIP[k].label) for k in C.GROUP_OF[it.key]] if on else [], it.key if on else None)
        finally:
            self._filling = False
        can = on and edit and it.eq.mount == C.COUNTER
        o = OWN.of(self.cfg, it.key) if can else None
        self.btnKcl.IsEnabled = self.btnOwn.IsEnabled = can
        self.btnTurn.IsEnabled = o is not None
        self.btnOwn.Content = u"Use the generated one" if o else u"Your family..."
        self.btnTurn.IsEnabled = o is not None and not o.get("rec")
        self.txtOwn.Text = (u"{0}: {1}{2}".format(it.eq.short, o["name"], u" (prepared with Prepare Family)"
                                                  if o.get("rec") else u"" if o.get("conns") else u" (no connectors)")
                            if o else u"" if not can else u"A generated family. Find the real one on KCL, then pick it")
        if on:
            self.say(AR.describe(self.st, it))

    # -- your own families --------------------------------------------------------------------------------------------
    def _kcl(self, s, e):
        it = self._sel_inst()
        if it is None:
            return
        words = it.eq.label.split(u",")[0].split(u"(")[0].strip()
        try:
            System.Windows.Clipboard.SetText(words)
        except Exception:
            pass
        try:
            System.Diagnostics.Process.Start(KCL_URL)
        except Exception:
            self.statusLabel.Text = u"The browser did not open: go to {0}".format(KCL_URL)
            return
        self.statusLabel.Text = (u"KCL is open in your browser and \"{0}\" is on the clipboard: paste it into KCL's "
                                 u"search, pick the model, download its Revit family, then click Your family..."
                                 ).format(words)

    def _own_clicked(self, s, e):
        it = self._sel_inst()
        if it is None:
            return
        if OWN.of(self.cfg, it.key):
            self.cfg.own = dict((k, o) for k, o in self.cfg.own.items() if k != it.key)
            self.statusLabel.Text = u"{0}: the generated family again.".format(it.eq.short)
            self.recompute()
            return
        start = self.opts.fam_dir if os.path.isdir(self.opts.fam_dir or u"") else os.path.join(
            os.path.expanduser(u"~"), u"Downloads")
        path = forms.pick_file(file_ext="rfa", init_dir=start,
                               title=u"The Revit family for: {0}".format(it.eq.label))
        if not path:
            return
        self._own_req = (it.key, path)
        self._start(self._own_in_revit, u"Measuring the family...")

    def _own_in_revit(self):
        from coffeestation import ownrvt
        key, path = self._own_req
        try:
            o = ownrvt.measure(HOST_APP.app, path)
        except ownrvt.NotUsable as ex:
            return u"{0} cannot be used: {1}".format(os.path.basename(path), ex)

        def go():
            own = dict(self.cfg.own or {})
            own[key] = o
            self.cfg.own = own
            self.opts.fam_dir = os.path.dirname(path)
            self.recompute()
        self.dispatch(go)
        w, d, h = OWN.size(o)
        said = OWN.util_text(o, C.fmt_pipe)
        return (u"{0} stands for every {1}: {2:g} x {3:g} x {4:g} in, {5}. Turn it if its front does not face the "
                u"customer. {6}").format(
                    o["name"], C.EQUIP[key].short, round(w, 1), round(d, 1), round(h, 1),
                    u"{0} connectors: pipes are joined to them with a hose".format(o["conns"]) if o["conns"] else
                    u"no connectors: pipes end behind it",
                    (u"From the family itself: {0}; the rest is the catalog's.".format(said)) if said else
                    u"It says nothing of its power, water or drain: the catalog's values stand.")

    def _turn(self, s, e):
        it = self._sel_inst()
        o = OWN.of(self.cfg, it.key) if it is not None else None
        if o:
            own = dict(self.cfg.own)
            own[it.key] = OWN.turn(o)
            self.cfg.own = own
            self.statusLabel.Text = u"{0} turned a quarter turn.".format(o["name"])
            self.recompute()

    def _kind_changed(self, s, e):
        o = self.cbKind.SelectedItem
        if self._filling or o is None or self.sel is None:
            return
        self._apply(AR.swap(self.cfg, self.sel, o.Key))

    def _key(self, s, e):
        if self.sel is None or isinstance(Keyboard.FocusedElement, (TextBox, ComboBox, ComboBoxItem)):
            return
        if self.mode == "check" and e.Key != Key.Escape:
            return
        if e.Key in (Key.Left, Key.Right):
            self._move(-1 if e.Key == Key.Left else 1)
            e.Handled = True
        elif e.Key == Key.Delete:
            self._apply(AR.remove(self.cfg, self.sel))
            e.Handled = True
        elif e.Key == Key.Escape:
            self._picked(None)
            e.Handled = True

    # -- plan and show ------------------------------------------------------------------------------------------------
    def _changed(self):
        self.form.store()
        self.recompute()

    def recompute(self):
        try:
            self.st = L.plan(self.cfg)
            self.checks = R.check(self.st)
            if self.mode == "check" and self.ck is not None:        # and against the model as it is now
                self.checks = (REC.compare(self.ck["rec"], self.st, self.ck["now"]) +
                               REC.room_checks(self.st, self.ck.get("seen")) + self.checks)
        except Exception:
            self.st, self.checks = None, []
            self.txtHeadline.Text = u"This cannot be laid out"
            self.txtChecks.Text = traceback.format_exc().splitlines()[-1]
            self.btnPlace.IsEnabled = False
            self.view.show(None)
            return
        self._render()

    def _draw(self):
        bad = set()
        for c in self.checks:
            if c.severity == "fail":
                bad |= set(id(i) for i in R.items_of(self.st, c))
        self.view.show(self.st, bad, bool(self.chkPipes.IsChecked), self.sel, bool(self.chkZones.IsChecked),
                       self.checks if self.chkMarks.IsChecked else ())

    def _show_check(self, c):
        """A click on a check's line: its first item, on the run the check is about, is selected in the drawing, and
        its items are selected in Revit when they were placed from here."""
        its = R.items_of(self.st, c)
        got = [i for i in its if i.sel is not None]
        if got:
            self._picked(got[0])
        self.say(c.text, S.of(c))
        ids = [e for i in its for e in self.placed.get(R.tag(i), ())]
        ids += [B.eid(v) for v in getattr(c, "elements", ())]         # what stands in the way, in the model
        if ids and not self.busy:
            self.run_in_revit(lambda: UR.show(HOST_APP.uidoc, ids), lambda r, err: None)

    def _add(self, lb, text, grey=False, bold=False, tip=None):
        tb = TextBlock()
        tb.Text = text
        tb.TextWrapping = TextWrapping.Wrap
        if grey:
            _grey(tb)
        if bold:
            tb.FontWeight = FontWeights.SemiBold
        it = ListBoxItem()
        it.Content = tb
        if tip:
            it.ToolTip = tip
        lb.Items.Add(it)

    def _render(self):
        st, cs = self.st, self.checks
        open_ = self.ck if self.mode == "check" else self.unit
        self.txtHeadline.Text = u"{4} {0} long{3}, {1} deep, {2} machines".format(
            C.fmt_ft_in(st.L), C.fmt_ft_in(st.cfg.counter_d), sum(len(g.machines) for g in st.legs),
            u" with a {0} return".format(C.fmt_ft_in(R.return_length(st))) if st.ret is not None else u"",
            (open_["name"] + u" (placed):") if open_ else u"Coffee station")
        self.form.say("corner", u"Straight: no return" if st.ret is None else
                      u"{0} at the {1}: {2} of counter on the return".format(
                          C.ELL_NAMES[st.cfg.ell].capitalize(), st.cfg.ell_at,
                          C.fmt_ft_in(st.ret.L - sum(st.ret.corner))))
        self.txtChecks.Text = UC.fill(self, self.pnlChecks, cs, on_pick=self._show_check)
        self.txtChecks.Foreground = UT.sev_brush(S.worst([c for c in cs if S.of(c) != S.INFO]), UT.is_dark(self))
        self.form.say("length", u"The counter is {0} long".format(C.fmt_ft_in(st.L)) + (
            u"; the wall behind is finished to {0}".format(C.fmt_ft_in(st.cfg.wall_h))))
        self.lbItems.Items.Clear()
        for name, size, util in R.schedule(st):
            self._add(self.lbItems, u"{0}   {1}".format(name, size), bold=bool(util))
            if util:
                self._add(self.lbItems, u"      " + util, True)
        self.lbCircuits.Items.Clear()
        for c in R.circuits(st):
            num, label, volt, va, amps, br, note = c.row()
            self._add(self.lbCircuits, u"{0}   {1}".format(num, label), bold=True)
            self._add(self.lbCircuits, u"      {0}, {1}, {2}, breaker {3}. {4}".format(volt, va, amps, br, note), True)
        prep = [u"{0}: {1}".format(C.CAB_KINDS[k], r["family"]) for k, r in sorted(self.prepared_cabs.items())]
        prep += [u"{0}: {1}{2}".format(C.EQUIP[k].short, o["name"], (
            u" (its own values: {0})".format(OWN.util_text(o, C.fmt_pipe)) if OWN.util_text(o, C.fmt_pipe) else u""))
            for k, o in sorted((st.cfg.own or {}).items()) if any(g.of(k) for g in st.legs)]
        notes = [n for g in st.legs for n in g.notes]
        self.txtCalcs.Text = R.report(st) + (u"\n\n" + u"\n".join(notes) if notes else u"") + (
            u"\n\nYour families in place of the generated ones\n  " + u"\n  ".join(prep) if prep else u"") + (
            u"\n\nPlaced last\n" + u"\n\n".join(self.last) if self.last else u"")
        self.btnPlace.IsEnabled = not self.busy
        self.btnEdit.IsEnabled = self.mode == "check" and self.ck is not None and not self.busy
        said = self.statusLabel.Text
        self._show_sel()
        if said:                                          # what was just said stays; a click describes the item
            self.statusLabel.Text = said
        self._draw()

    # -- Revit --------------------------------------------------------------------------------------------------------
    def _finished(self, res, err):
        """A job in Revit ended: what it returned is said in the status bar; nothing is said in a dialog."""
        self.btnPlace.IsEnabled = self.st is not None
        self._buttons()
        if err:
            self.say(u"It failed, and nothing was changed: {0}".format(err), S.FAIL)
        elif res:
            self.say(res)

    def _start(self, fn, text):
        if self.st is not None:
            self.run_in_revit(fn, self._finished, text)

    def _plane(self, s, e):
        self._start(self._plane_in_revit, u"Opening Revit's Reference Plane tool...")

    def _plane_in_revit(self):
        if placing.start_reference_plane(HOST_APP.uiapp):
            return (u"Draw the reference plane along the wall behind the counter (Revit's snaps and alignment work), "
                    u"press Esc twice, then Pick line... and pick it.")
        return u"Revit cannot open the Reference Plane tool now: open a floor plan and finish the command in progress."

    def _pick(self, s, e):
        self._start(self._pick_in_revit, u"Pick a reference plane, wall or line in Revit...")

    def _pick_in_revit(self):
        uidoc = HOST_APP.uidoc
        level = getattr(uidoc.ActiveView, "GenLevel", None)
        if level is None:
            return u"Open a floor plan first: the station's line is picked in one."
        try:
            b = placing.pick_base(uidoc, u"coffee station", u"wall behind it")
        except OperationCanceledException:
            return u"Nothing drawn."
        self.base = b
        host = wall_at(uidoc.Document, level, b)
        self.ends = line_ends(b, L.plan(self.cfg).L)
        cfg = self.cfg
        if host is None:
            cfg.host_h = None
            if cfg.backing == "wall":
                cfg.backing = "half"
            note = u"No wall on that line: the station gets a {0} half wall. Choose a full wall under Wall behind " \
                   u"if you want one.".format(C.fmt_ft_in(cfg.half_h))
        else:
            cfg.backing = "wall"
            h = host_height(host)
            cfg.host_h = h if h and h < cfg.ceiling_h - 6.0 else None
            note = u"Against the wall there" + (u", {0} high".format(C.fmt_ft_in(h)) if cfg.host_h else u"") + \
                   u": the finish goes on its face."
        if cfg.ell:                                       # and the wall the return stands against
            st = L.plan(cfg)
            origin, U, V = self._frame(st)
            return_wall(uidoc.Document, level, cfg, st, origin, U, V)
            note += (u" The return has a wall behind it too." if cfg.ret_backing == "wall" else
                     u" No wall where the return stands: it gets a new one.")
            note += u" The corner of the L is at the end of the line you picked, and stays there."

        def go():
            self.form.load()
            self.recompute()
        self.dispatch(go)
        return note + u" Check the drawing, then Place."

    def _frame(self, st):
        """(origin, U, V) of the station on the picked line: it starts at the line's first end; an L has its corner
        at the end of the line on the corner's side, whatever length the design has by now."""
        o, U, V = self.base.frame(st.L * B.IN)
        ends = [None if p is None else (p.X, p.Y, p.Z) for p in (self.ends or (None, None))]
        return B.XYZ(*REC.corner_origin((o.X, o.Y, o.Z), (U.X, U.Y, U.Z), st.L, st.cfg, ends)), U, V

    def _place(self, s, e):
        self._start(self._place_in_revit, u"Working in Revit...")

    def _place_in_revit(self):
        doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
        level = getattr(uidoc.ActiveView, "GenLevel", None)
        if level is None:
            return u"Not placed: open a floor plan."
        if self.unit is not None:
            return self._update_in_revit(doc)
        if self.base is None:
            r = self._pick_in_revit()
            if self.base is None:
                return r
            self.st = L.plan(self.cfg)
            self.checks = R.check(self.st)
        st, checks = self.st, self.checks
        self._save()
        bad = [c for c in checks if S.of(c) == S.FAIL]
        if bad and not forms.alert(u"{0} to fix:\n\n{1}\n\nPlace it anyway?".format(
                len(bad), u"\n".join(c.text for c in bad[:6])), yes=True, no=True):
            return u"Not placed."
        origin, U, V = self._frame(st)
        if return_wall(doc, level, self.cfg, st, origin, U, V):       # the design changed since the line was picked
            st = self.st = L.plan(self.cfg)
            self.checks = R.check(st)
            origin, U, V = self._frame(st)
        self.base = self.ends = None                      # used: the next station asks again
        with forms.ProgressBar(title=u"Coffee station families ({value} of {max_value})") as pb:
            fams, failed = B.ensure_families(doc, HOST_APP.app, self.resources_dir, st,
                                             lambda i, n, name: pb.update_progress(i + 1, n))
        o = self.opts
        res = B.build(doc, st, origin, U, V, level,
                      B.Options(pipes=o.pipes, circuits=o.circuits, clearances=o.clearances, panel_id=o.panel or None),
                      fams)
        msg = summary(st, res, failed)
        self._placed_now(doc, res, msg)
        return msg[0] + u" It stays open here: change it and Update, or New station for another. Select Unit and " \
            u"Remove Unit know it by that name. The Numbers tab has what was made" + (
                u", and what was not." if failed or res["missing"] or res["notes"] else u".")

    def _placed_now(self, doc, res, msg):
        """After Place or Update: the station is the one open, with its record as the model has it now."""
        self.placed, self.last = res.get("ids", {}), msg
        got = [s for s in B.stations(doc) if s["uid"] == res["unit"]]
        self.unit = got[0] if got else None

        def go():
            self._buttons()
            self._render()
        self.dispatch(go)

    def _update_in_revit(self, doc):
        old = [s for s in B.stations(doc) if s["uid"] == self.unit["uid"]]
        if not old:
            return (u"Not updated: {0} is no longer in the model. New station places this design as a new "
                    u"one.").format(self.unit["name"])
        old = old[0]
        st, checks = self.st, self.checks
        self._save()
        bad = [c for c in checks if S.of(c) == S.FAIL]
        hand = [c for c in REC.compare(old["rec"], L.plan(REC.config(old["rec"])), old["now"]) if not c.ok]
        ask = []
        if hand:                                          # what Update will not keep, before anything changes
            ask.append(u"Changed by hand in Revit since it was placed. Update builds the station again as it is "
                       u"in the window, so this is not kept:\n\n" + u"\n".join(
                           c.text.split(u". Update")[0] for c in hand))
        if bad:
            ask.append(u"{0} to fix:\n\n{1}".format(len(bad), u"\n".join(c.text for c in bad[:6])))
        if ask and not forms.alert(u"\n\n".join(ask) + u"\n\nUpdate it?", yes=True, no=True):
            return u"Not updated."
        level = doc.GetElement(B.eid(old["rec"]["level"]))
        if level is not None:                             # the return's wall, not counting the station's own
            rec = old["rec"]
            if return_wall(doc, level, self.cfg, st, B.XYZ(*REC.origin_for(rec, st.cfg, st.L)), B.XYZ(*rec["U"]),
                           B.XYZ(*rec["V"]), skip=old["ids"]):
                st = self.st = L.plan(self.cfg)
                self.checks = R.check(st)
        with forms.ProgressBar(title=u"Coffee station families ({value} of {max_value})") as pb:
            fams, failed = B.ensure_families(doc, HOST_APP.app, self.resources_dir, st,
                                             lambda i, n, name: pb.update_progress(i + 1, n))
        o = self.opts
        res = B.update(doc, old, st, B.Options(pipes=o.pipes, circuits=o.circuits, clearances=o.clearances,
                                               panel_id=o.panel or None), fams)
        msg = summary(st, res, failed, u"updated")
        if hand:
            msg.insert(1, u"Changed by hand before, and built again as designed:\n  " + u"\n  ".join(
                c.text for c in hand))
        self._placed_now(doc, res, msg)
        return msg[0] + u" One undo step takes it back. The Numbers tab has what was made" + (
            u", and what was not." if failed or res["missing"] or res["notes"] else u".")

    def _on_closed(self, s, e):
        self._closing = True
        self._save()
        try:
            if self._exec_id is not None and hasattr(events, "delayed_unregister_exec_handlers"):
                events.delayed_unregister_exec_handlers(self._exec_id)
            else:
                events.stop_events()
        except Exception:
            pass
        try:
            script.set_envvar(ENVVAR_KEY, None)
        except Exception:
            pass


def wall_at(doc, level, base):
    """The straight wall whose face the base line is on, or None."""
    return wall_on(doc, level, base.origin, base.along)[0]


def line_ends(base, length):
    """(the end of the picked line at the customer's right, the one at their left), for the corner of an L. The
    first end is the base's origin, the other its end (placing.Base.end: a plane's, wall's or line's far end, or the
    second point picked, at the face of a wall that crosses there). When the line has no far end, or is shorter than
    the station (`length` inches, as designed now), it is where the station ends now."""
    p, a, run = base.origin, base.along, length * B.IN
    t = base.length
    if t is None or t < run - 0.01:
        t = run
    far = p + a * t
    U = base.frame(run)[1]
    return (p, far) if U.X * a.X + U.Y * a.Y > 0.0 else (far, p)


def wall_on(doc, level, o, d, skip=(), near=0.0):
    """(the straight wall whose face the line through o along d is on, or None; the distance in feet to the nearest
    wall along that line within `near` feet that it is not on, or None). skip: element ids not to look at."""
    best, close = None, None
    skip = set(skip)
    for w in FilteredElementCollector(doc).OfClass(Wall).WhereElementIsNotElementType():
        c = getattr(w.Location, "Curve", None)
        if not isinstance(c, Line) or B.eid_val(w.Id) in skip:
            continue
        a, b = c.GetEndPoint(0), c.GetEndPoint(1)
        e = (b - a).Normalize()
        if abs(e.X * d.Y - e.Y * d.X) > 0.02:
            continue
        r = o - a
        off = abs(r.X * e.Y - r.Y * e.X)
        t = r.X * e.X + r.Y * e.Y
        if not -1.0 <= t <= c.Length + 1.0:
            continue
        try:
            base_z = doc.GetElement(w.LevelId).Elevation
        except Exception:
            base_z = level.Elevation
        if abs(base_z - level.Elevation) >= 4.0:
            continue
        if off <= w.Width / 2.0 + 2.0 * B.IN:
            if best is None or off < best[0]:
                best = (off, w)
        else:
            face = off - w.Width / 2.0
            if face <= near and (close is None or face < close):
                close = face
    return (best[1] if best else None), (close if best is None else None)


def return_wall(doc, level, cfg, st, origin, U, V, skip=()):
    """Looks for the wall the return of an L stands against and sets cfg.ret_backing, ret_host_h and ret_near: the
    finish goes on a wall that is there; where none is, a new wall (a half wall, when the main run has one) is
    built. True when that changed the design."""
    was = (cfg.ret_backing, cfg.ret_host_h, cfg.ret_near)
    if st.ret is None:
        cfg.ret_backing = cfg.ret_host_h = cfg.ret_near = None
        return was != (None, None, None)
    p, d = B.return_line(st, origin, U, V, level)
    host, near = wall_on(doc, level, p, d, skip, near=2.0)
    if host is not None:
        h = host_height(host)
        cfg.ret_backing, cfg.ret_near = "wall", None
        cfg.ret_host_h = h if h and h < cfg.ceiling_h - 6.0 else None
    else:
        cfg.ret_backing, cfg.ret_host_h = ("half" if cfg.backing == "half" else "new"), None
        cfg.ret_near = round(near / B.IN, 1) if near is not None else None
    return was != (cfg.ret_backing, cfg.ret_host_h, cfg.ret_near)


def host_height(w):
    p = w.get_Parameter(BuiltInParameter.WALL_USER_HEIGHT_PARAM)
    try:
        return p.AsDouble() / B.IN if p is not None else None
    except Exception:
        return None


def summary(st, res, failed, done=u"placed"):
    msg = [u"Coffee station {0}{3} {4}: {1} items, unit {2}.".format(
        C.fmt_ft_in(st.L), res["placed"], res["unit"], u" with a {0} return".format(
            C.fmt_ft_in(R.return_length(st))) if st.ret is not None else u"", done)]
    p = res.get("pipes")
    if p:
        msg.append(u"Pipes: {0} pieces, {1} fittings, {2} joined to machines{3}.".format(
            p["pipes"], p["fittings"], p["joined"],
            u", {0} could not be made (see notes)".format(p["failed"]) if p["failed"] else u"") + (
                u" {0} of them by a hose to your own families' connectors.".format(p["hoses"]) if p.get("hoses")
                else u"") + (
                u" {0} end behind your own families, which have no free connector for them: join them by "
                u"hand.".format(p["loose"]) if p.get("loose") else u""))
    if res.get("own"):
        msg.append(u"{0} of your own families placed, with the ODI parameters added.".format(res["own"]))
    c = res.get("circuits")
    if c:
        msg.append(u"Circuits: {0} made, {1} on a panel{2}{3}.".format(
            c["made"], c["on_panel"], u"" if c["on_panel"] else u" (pick a panel, or assign them in Revit)",
            u"; {0} with your own family's power connector on it".format(c["own"]) if c.get("own") else u""))
    if res.get("zones"):
        msg.append(u"{0} clearance zones (in the 'ODI Clearances' schedule).".format(res["zones"]))
    if failed:
        msg.append(u"Families not built:\n  " + u"\n  ".join(failed))
    if res["missing"]:
        msg.append(u"Not placed (family missing): " + u", ".join(sorted(set(res["missing"]))))
    if res["notes"]:
        msg.append(u"Notes:\n  " + u"\n  ".join(res["notes"][:20]))
    return msg


def launch(resources_dir):
    return UW.launch(ENVVAR_KEY, lambda: CoffeeApp(resources_dir))
