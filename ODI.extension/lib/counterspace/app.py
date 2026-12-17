# -*- coding: utf-8 -*-
"""Counter Space: one modeless window, in the ODI look (odishared.ui: theme, form, checks, review markers, the bridge
to Revit). Properties on the left (the store, the counter, the back bar, food and drive-through, the floor, the
model), the elevation and plan in the middle, the checks, schedule, circuits and numbers on the right. Every change plans the
space again; nothing is in the model until Place. A piece of the front counter is clicked and moved with the arrows
(counterspace.arrange). Placing asks for the line of the wall behind (odishared.placing) unless one was picked.
What happened is said in the status bar and the Numbers tab, not in a dialog. (Revit / IronPython.)"""

from odishared import jsontext as json
import os
import traceback

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Windows import FontWeights, TextWrapping, Visibility
from System.Windows.Controls import ComboBox, ComboBoxItem, ListBoxItem, TextBlock, TextBox
from System.Windows.Input import Key, Keyboard

from Autodesk.Revit.DB import FilteredElementCollector, Line, Wall
from Autodesk.Revit.Exceptions import OperationCanceledException

from pyrevit import forms, script, HOST_APP
from pyrevit.revit import events
try:
    from pyrevit import EXEC_PARAMS
except Exception:
    EXEC_PARAMS = None

from counterspace import arrange as AR
from counterspace import builder as B
from counterspace import catalog as C
from counterspace import layout as L
from counterspace import preview as PV
from counterspace import record as REC
from counterspace import rules as R
from odishared.ui import checks as UC
from odishared.ui import form as FM
from odishared.ui import review as UR
from odishared.ui import severity as S
from odishared.ui import theme as UT
from odishared.ui import window as UW
from odishared import placing

ENVVAR_KEY = "ODI_COUNTER_SPACE_WINDOW"
SETTINGS = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "pyRevit", "ODI_counter_space.json")
KEEP = ("length", "order", "removed")     # of one wall and one counter, not of the next
SIZED = ("n_reg", "lottery_bins", "n_tobacco", "queue", "aisle")      # what the store's format sets
NO_SEL = u"Click a piece of the front counter to move it"
PLACE_TIP = (u"Places the counter space in the model: the back bar and its shelving, the front counter with its "
             u"showcases and tops, registers, lottery, displays, outlets, circuits and the clearance zones. One undo "
             u"step.")


class ViewOpts(object):
    def __init__(self):
        self.wing = "main"                 # the wing drawn: main | side


WINGS = (("main", u"The main run"), ("side", u"The second wing"))


class ModelOpts(object):
    def __init__(self):
        self.clearances = True
        self.circuits, self.panel = True, 0        # panel: element id, 0 for none (not kept: of one model)


def _grey(tb):
    tb.SetResourceReference(TextBlock.ForegroundProperty, "KitTextLight")


class CounterApp(forms.WPFWindow, UW.Bridge):
    def __init__(self, resources_dir):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "app.xaml"), handle_esc=False,
                                 set_owner=True)
        UT.apply(self)
        self.resources_dir = resources_dir
        self._closing = False
        self.bridge(status=self.statusLabel, busy_buttons=[self.btnPlace, self.btnPick, self.btnPlane, self.btnOpen])
        self.opened, self.model_checks = None, []   # the placed counter space open (builder.spaces()), what changed
        self.placed, self.last = {}, []    # {key: [element ids]} and the summary of the counter space placed last
        self._exec_id = getattr(EXEC_PARAMS, "exec_id", None) if EXEC_PARAMS is not None else None
        self.cfg, self.opts = L.Config(), ModelOpts()
        self.base = None
        self.sp, self.checks = None, []
        self.wings, self.vw = [], ViewOpts()
        self.sel, self._undo = None, []    # the selected block (layout.Seg.blk); (cfg, sel) before each move
        self._load()
        self.view = PV.Preview(self.cvPlan, self._picked, self)
        self._build_form()
        self.btnLeft.Click += lambda s, e: self._move(-1)
        self.btnRight.Click += lambda s, e: self._move(1)
        self.btnRemove.Click += lambda s, e: self._apply(AR.remove(self.cfg, self.sel))
        self.btnAuto.Click += lambda s, e: self._apply(AR.auto(self.cfg))
        self.btnUndo.Click += self._undo_clicked
        self.PreviewKeyDown += self._key
        self.btnPick.Click += self._pick
        self.btnPlane.Click += self._plane
        self.btnPlace.Click += self._place
        self.btnOpen.Click += self._open
        self.btnNew.Click += self._new
        for c in (self.chkZones, self.chkMarks):
            c.Click += lambda s, e: self._draw()
        self.Closed += self._on_closed
        self._size()
        self.form.load()
        self.recompute()

    # -- settings -----------------------------------------------------------------------------------------------------
    def _load(self):
        try:
            with open(SETTINGS) as f:
                d = json.load(f)
            for k, v in d.get("cfg", {}).items():
                if hasattr(self.cfg, k) and k not in KEEP:
                    setattr(self.cfg, k, v)
            self.cfg.counter_d = C.depth_for(self.cfg.counter_d)
            self.cfg.wing = "main"
            if self.cfg.shape not in dict(C.SHAPES):
                self.cfg.shape = "straight"
            for k in ("under_set", "under_lotto", "under_disp"):
                if getattr(self.cfg, k) not in dict(C.BASES):
                    setattr(self.cfg, k, "showcase")
            for k, v in d.get("opts", {}).items():
                if hasattr(self.opts, k) and k != "panel":
                    setattr(self.opts, k, v)
        except Exception:
            pass

    def _save(self):
        try:
            with open(SETTINGS, "w") as f:
                json.dump({"cfg": dict((k, v) for k, v in self.cfg.__dict__.items() if k not in KEEP),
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
        f.cat("store", u"Store")
        f.num(cfg, "store_sf", u"Sales area (sq ft)", u"The floor customers walk, without the back room and the cooler",
              lo=200.0, hi=20000.0)
        f.check(cfg, "auto", u"Size the counter for this store",
                u"Registers, ticket dispensers, tobacco sections, the aisle and the floor in front follow the store's "
                u"format. Untick to set them yourself")
        f.info("format")

        f.cat("shape", u"Shape")
        f.combo(cfg, "shape", u"Shape", C.SHAPES,
                u"L: the main run along the line you pick, and a second wing turning at its left end along the other "
                u"wall (inverted L: at its right end), seen from the customers' side. The registers, lottery and "
                u"tobacco stay on the main run; the food counter and its hand sink go to the second wing. Island: "
                u"free-standing, a finished back, the route behind kept clear")
        f.num(cfg, "wing2", u"Second wing (in)", u"Along its wall from the inside corner. 0: as long as it needs",
              lo=0.0, hi=600.0)
        f.num(cfg, "offset", u"Opening between the wings (in)",
              u"The gap between the corner top and the second wing's counter. 0: the counters are joined; 36 in or "
              u"more: a second way in for the staff", lo=0.0, hi=120.0)
        f.combo(lambda: self.vw, "wing", u"Draw", WINGS, u"Which wing the drawing shows. Arranging by hand is on the "
                                                         u"main run")

        f.cat("counter", u"Front counter")
        f.num(cfg, "n_reg", u"Registers", u"Each has a set-down counter beside it; the first one's is the accessible "
                                          u"portion (ADA 904.4.1)", lo=1, hi=8, whole=True)
        f.num(cfg, "lottery_bins", u"Scratch ticket dispensers", u"0: no lottery at the counter. They stand 4 high",
              lo=0, hi=96, whole=True)
        f.combo(cfg, "under_set", u"Below the set-down counters", C.BASES,
                u"Open shelves put grab-and-go goods (chips, candy) where the customer waits. Registers and the food "
                u"case always stand on closed cabinets")
        f.combo(cfg, "under_lotto", u"Below the lottery", C.BASES, u"Glass keeps goods on show and out of reach: the "
                                                                   u"cashier opens it from behind")
        f.combo(cfg, "under_disp", u"Below the display spaces", C.BASES, u"Glass for what is handed over; open "
                                                                         u"shelves for what customers pick up")
        f.check(cfg, "ledge", u"A 42 in ledge at the registers", u"On the customers' side: it screens the cash drawer "
                u"and carries the card reader. It stops at the accessible portions (ADA 904.4.1)")
        f.num(cfg, "counter_h", u"Top height (in)", u"ADA 904.4.1: 36 in max at the accessible portions; over that "
                                                    u"they are lowered to 36 in", lo=30.0, hi=44.0)
        f.combo(cfg, "counter_d", u"Depth", C.DEPTH_CHOICES, u"24 in is the smallest a register fits on; 30 in passes "
                                                            u"goods across without a stretch; 36 in is the deepest")
        f.combo(cfg, "top_mat", u"Top", C.TOPS, u"The same top on the front counter and the back bar")
        f.check(cfg, "gate", u"A gate for the staff", u"ADA 404.2.3: 32 in clear; without one the staff walk round "
                                                      u"the open end")
        f.combo(cfg, "gate_end", u"Gate", C.GATE_ENDS, u"The other end is the closed end. An L keeps the gate at the "
                                                         u"end away from the corner")
        f.combo(cfg, "closed_end", u"Closed end", C.ENDS, u"What closes the end away from the gate")
        f.length(cfg, "length", u"Run there is", u"Blank: as long as it takes. Longer than needed: the rest is "
                                                 u"display space", blank=True)
        f.info("length")

        f.cat("back", u"Back bar")
        f.num(cfg, "n_tobacco", u"Tobacco sections, 4 ft", u"Behind the counter, out of the customers' reach "
                                                           u"(21 CFR 1140.16(c))", lo=0, hi=12, whole=True)
        f.combo(cfg, "back_shelf", u"Shelving beside the tobacco", C.BACK_SHELVES,
                u"On the wall above the back bar's cabinets and top. Slatwall shelves lift out and move")
        f.check(cfg, "shelf_light", u"Shelf lights", u"An LED valance over each section, all on one lighting circuit")
        f.num(cfg, "back_h", u"Shelving to (in)", u"72 in is reached without a step", lo=54.0, hi=108.0)
        f.num(cfg, "back_d", u"Base depth (in)", u"The cabinets below the shelving", lo=18.0, hi=30.0)
        f.num(cfg, "upper_d", u"Shelving depth (in)", u"Tobacco and novelty shelving above the back bar's top",
              lo=10.0, hi=24.0)
        f.check(cfg, "safe", u"A drop safe behind the first register", u"In the back bar's base, within the "
                                                                       u"cashier's reach")

        f.cat("food", u"Food and drive-through")
        f.combo(cfg, "food", u"Food", C.FOODS, u"Food service adds a pickup counter and a hand sink "
                                               u"(FDA Food Code 5-204.11)")
        f.combo(cfg, "drive", u"Drive-through", C.DRIVES, u"At the closed end, or in the wall behind in place of 5 ft "
                                                           u"of back bar")
        f.num(cfg, "dt_sill", u"Window sill (in)", u"Above the store's floor; 36 to 42 in above the drive lane",
              lo=30.0, hi=48.0)

        f.cat("floor", u"Room to move")
        f.num(cfg, "aisle", u"Cashiers' aisle (in)", u"36 in for one, 48 in for two to pass", lo=24.0, hi=96.0)
        f.num(cfg, "queue", u"Clear in front (in)", u"ADA 403.5.1: 36 in to pass; 60 in turns a wheelchair "
                                                    u"(304.3.1); each 24 in more holds one more in line",
              lo=24.0, hi=192.0)

        f.cat("overhead", u"Overhead and security")
        f.check(cfg, "ceiling", u"Ceiling", u"Over the counter and the customers' floor, drawn as a Revit ceiling")
        f.num(cfg, "clg_h", u"Ceiling height (in)", u"7 ft 6 in at least (IBC 1208.2); 9 ft is usual. The lights "
                                                    u"hang from it, ceiling or not", lo=84.0, hi=180.0)
        f.combo(cfg, "lighting", u"Lights over the counter", C.LIGHTINGS,
                u"Pendants hang to 7 ft, about one every 4 ft; flat panels sit in the ceiling. The customers' floor "
                u"gets a row of flat panels either way. All on one lighting circuit, switched inside the gate")
        f.check(cfg, "glazing", u"Security glazing", u"Along the front from the top to the ceiling, an opening at "
                                                     u"each register and the accessible portion (ADA 904.6)")
        f.check(cfg, "cameras", u"Cameras", u"A dome over each register and one on the back bar and the safe")

        f.cat("model", u"In the model")
        f.combo(cfg, "backing", u"Wall behind", C.BACKINGS, u"Picking the line on no wall chooses a new wall")
        f.num(cfg, "ceiling_h", u"New wall height (in)", u"Of the wall drawn behind the back bar when there is none",
              lo=90.0, hi=240.0)
        f.check(opt, "clearances", u"Draw the clearance zones", u"As model elements, listed in the 'ODI Clearances' "
                                                                u"schedule")
        f.check(opt, "circuits", u"Make the circuits", u"One dedicated 120 V 20 A circuit for each register and "
                                                       u"machine, from its receptacle (NEC 210.23), and one for each "
                                                       u"group of lights")
        f.combo(opt, "panel", u"Panel", self._panels(), u"The circuits go on this panel. None: they are made and "
                                                        u"left for you to assign")

    def _size(self):
        """With 'size for this store' ticked, the store's format sets the counts and the clearances."""
        if self.cfg.auto:
            s = L.sized(self.cfg)
            for k in SIZED:
                setattr(self.cfg, k, getattr(s, k))
        for k in SIZED:
            b = self.form.ctl.get(k)
            if b is not None:
                b.IsEnabled = not self.cfg.auto

    def _changed(self):
        self.form.store()
        self._size()
        self.form.load()
        self.recompute()

    # -- arranging by hand --------------------------------------------------------------------------------------------
    def _apply(self, r):
        """Takes the result of an arrange function: the new design, the selection, what to say."""
        if r.text:
            self.say(r.text, None if r.ok else S.WARN)
        if not r.ok:
            return
        self._undo.append((self.cfg, self.sel))
        del self._undo[:-40]
        self.cfg, self.sel = r.cfg, r.sel
        self._size()
        self.form.load()
        self.recompute()

    def _undo_clicked(self, s, e):
        if not self._undo:
            return
        self.cfg, self.sel = self._undo.pop()
        self.say(u"Undone.")
        self._size()
        self.form.load()
        self.recompute()

    def _move(self, d):
        if self.sel is not None:
            self._apply(AR.move(self.cfg, self.sel, d))

    def _picked(self, seg):
        if seg is not None and self._shown() is not self.sp:
            self.say(u"Arranging by hand is on the main run: draw it to move its pieces.")
            return
        self.sel = seg.blk if seg is not None else None
        self._show_sel(True)
        self._draw()

    def _show_sel(self, tell=False):
        if self.sp is None or self.sel not in [g.blk for g in self.sp.segs]:
            self.sel = None
        on = self.sel is not None
        for b in (self.btnLeft, self.btnRight, self.btnRemove):
            b.IsEnabled = on
        self.btnUndo.IsEnabled = bool(self._undo)
        self.txtSel.Text = AR.name(self.sel) if on else NO_SEL
        if on and tell:
            self.say(AR.describe(self.sp, self.sel))

    def _key(self, s, e):
        if self.sel is None or isinstance(Keyboard.FocusedElement, (TextBox, ComboBox, ComboBoxItem)):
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
    def _shown(self):
        """The wing drawn: the second wing when it is asked for and there is one."""
        if self.vw.wing == "side" and len(self.wings) > 1:
            return self.wings[1].sp
        return self.sp

    def _plan(self):
        self.wings = L.plan_all(self.cfg)
        self.sp = self.wings[0].sp
        self.checks = R.check_all(self.wings) + list(self.model_checks) + [
            p.check() for p in REC.proposals(self.cfg)]

    def recompute(self):
        try:
            self._plan()
        except Exception:
            self.sp, self.checks, self.wings = None, [], []
            self.txtHeadline.Text = u"This cannot be laid out"
            self.txtChecks.Text = traceback.format_exc().splitlines()[-1]
            self.btnPlace.IsEnabled = False
            self.view.show(None)
            return
        self._render()

    def _draw(self):
        shown = self._shown()
        k = 0 if shown is self.sp else 1
        mine = [c for c in self.checks if getattr(c, "wing", 0) == k or (k == 1 and c.group == u"Shape")]
        bad = set()
        for c in mine:
            if S.of(c) == S.FAIL:
                bad |= set(c.keys)
        self.view.show(shown, bad, bool(self.chkZones.IsChecked), self.sel if k == 0 else None,
                       mine if self.chkMarks.IsChecked else ())

    def _show_check(self, c):
        """A click on a check's line: the piece it is about is selected in the drawing, and in Revit when placed. A
        proposal's line takes the usual option (Undo gives it back)."""
        p = getattr(c, "proposal", None)
        if p is not None:
            self._undo.append((self.cfg, self.sel))
            self.cfg = REC.apply(self.cfg, [p])
            self._size()
            self.form.load()
            self.recompute()
            self.say(u"Taken: the usual option. Undo gives the design back." +
                     (u" Update puts it in the model." if self.opened else u""))
            return
        keys = [k for k in (c.keys or ())]
        sp = self.sp
        segs = [g for g in sp.segs if g.kind in keys and g.blk] if sp is not None else []
        if not segs and sp is not None:
            for p in sp.of(*keys):
                segs += [g for g in sp.segs if g.blk and p.y0 >= sp.cfg.yc - 0.01 and g.x0 <= p.x <= g.x1]
        if segs:
            self._picked(segs[0])
        self.say(c.text, S.of(c))
        ids = [i for k in keys for i in self.placed.get(k, ())]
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
        sp, cs = self.sp, self.checks
        f = sp.fmt
        self.txtHeadline.Text = u"Counter space {0} long{1}, {2} deep, {3} register(s): {4} store".format(
            C.fmt_ft_in(sp.L), u" and a second wing {0}".format(C.fmt_ft_in(self.wings[1].sp.L + sp.cfg.back_d))
            if len(self.wings) > 1 else (u", an island" if sp.cfg.shape == "island" else u""),
            C.fmt_ft_in(sp.cfg.yf), len(sp.of("pos")), f.name.lower())
        self.txtChecks.Text = UC.fill(self, self.pnlChecks, cs, on_pick=self._show_check)
        self.txtChecks.Foreground = UT.sev_brush(S.worst([c for c in cs if S.of(c) != S.INFO]), UT.is_dark(self))
        self.form.say("format", u"{0} format, {1}: {2} register(s), {3} ticket dispensers, {4} tobacco section(s), "
                                u"aisle {5}, {6} clear in front".format(
                                    f.name, f.range_text, f.registers, f.bins, f.tobacco, C.fmt_ft_in(f.aisle),
                                    C.fmt_ft_in(f.queue)))
        self.form.say("length", u"The run is {0}: {1} of counter{2}".format(
            C.fmt_ft_in(sp.L), C.fmt_ft_in(sp.counter_len),
            u" and the gate" if sp.segs_of("gate") else u""))
        self.lbItems.Items.Clear()
        for name, size, note in R.schedule_all(self.wings):
            self._add(self.lbItems, u"{0}   {1}".format(name, size), bold=bool(note))
            if note:
                self._add(self.lbItems, u"      " + note, True)
        self.lbCircuits.Items.Clear()
        for c in R.circuits_all(self.wings):
            num, label, volt, va, amps, br, note = c.row()
            self._add(self.lbCircuits, u"{0}   {1}".format(num, label), bold=True)
            self._add(self.lbCircuits, u"      {0}, {1}, {2}, breaker {3}. {4}".format(volt, va, amps, br, note), True)
        self.txtCalcs.Text = R.report_all(self.wings) + (u"\n\n" + u"\n".join(sp.notes) if sp.notes else u"") + (
            u"\n\nPlaced last\n" + u"\n\n".join(self.last) if self.last else u"")
        self.btnPlace.IsEnabled = not self.busy
        self._mode()
        self._show_sel()
        self._draw()

    def _mode(self):
        """Place or Update: with a placed counter space open, Place becomes Update and New appears."""
        on = self.opened is not None
        self.btnPlace.Content = u"Update\u2026" if on else u"Place\u2026"
        self.btnPlace.ToolTip = (u"Takes the placed counter space {0} out of the model and places this design in its "
                                 u"stead: on the same line and level, with the same unit name. One undo step.".format(
                                     self.opened["name"]) if on else PLACE_TIP)
        self.btnNew.Visibility = Visibility.Visible if on else Visibility.Collapsed
        if on:
            self.txtHeadline.Text = u"{0}: {1}".format(self.opened["name"], self.txtHeadline.Text)

    def _new(self, s, e):
        self.opened, self.model_checks = None, []
        self.say(u"A new counter space from this design: the placed one stays as it is.")
        self.recompute()

    def _open(self, s, e):
        self._start(self._open_in_revit, u"Reading the model...")

    def _open_in_revit(self):
        doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
        every = B.spaces(doc, adopt=True)
        if not every:
            return u"No counter space placed with this tool is in the model."
        ids = set(B.eid_val(i) for i in uidoc.Selection.GetElementIds())
        s = ([x for x in every if ids & set(x["ids"])] or [None])[0] if ids else None
        if s is None and len(every) == 1:
            s = every[0]
        if s is None:
            label = dict((x["name"] + (u" (placed before records were kept: read back from its pieces)"
                                       if x["adopted"] else u""), x) for x in every)
            pick = forms.SelectFromList.show(sorted(label), title=u"Open a placed counter space", multiselect=False)
            s = label.get(pick) if pick else None
        if s is None:
            return u"Nothing opened."
        mc = REC.compare(s["rec"], s["now"])

        def go():
            self.opened, self.model_checks = s, mc
            self.cfg = REC.config(s["rec"])
            for k in ("clearances", "circuits", "panel"):
                v = (s["rec"].get("opts") or {}).get(k)
                if v is not None:
                    setattr(self.opts, k, v)
            self.base, self.sel, self._undo = None, None, []
            self._size()
            self.form.load()
            self.recompute()
        self.dispatch(go)
        bad = [c for c in mc if not c.ok]
        return u"{0} opened. {1}".format(s["name"], u"Changed in the model since it was placed: see Checks."
                                         if bad else u"The model has it as it was placed.")

    # -- Revit --------------------------------------------------------------------------------------------------------
    def _finished(self, res, err):
        """A job in Revit ended: what it returned is said in the status bar; nothing is said in a dialog."""
        self.btnPlace.IsEnabled = self.sp is not None
        if err:
            self.say(u"It failed, and nothing was changed: {0}".format(err), S.FAIL)
        elif res:
            self.say(res)

    def _start(self, fn, text):
        if self.sp is not None:
            self.run_in_revit(fn, self._finished, text)

    def _plane(self, s, e):
        self._start(self._plane_in_revit, u"Opening Revit's Reference Plane tool...")

    def _plane_in_revit(self):
        if placing.start_reference_plane(HOST_APP.uiapp):
            return (u"Draw the reference plane along the wall behind the back bar (Revit's snaps and alignment work), "
                    u"press Esc twice, then Pick line... and pick it.")
        return u"Revit cannot open the Reference Plane tool now: open a floor plan and finish the command in progress."

    def _pick(self, s, e):
        self._start(self._pick_in_revit, u"Pick the line of the wall behind in Revit...")

    def _pick_in_revit(self):
        uidoc = HOST_APP.uidoc
        level = getattr(uidoc.ActiveView, "GenLevel", None)
        if level is None:
            return u"Open a floor plan first: the line of the wall behind is picked in one."
        try:
            b = placing.pick_base(uidoc, u"counter space", u"wall behind the back bar")
        except OperationCanceledException:
            return u"Nothing picked."
        self.base = b
        host = wall_at(uidoc.Document, level, b)
        self.cfg.backing = "wall" if host is not None else "new"
        note = (u"Against the wall there." if host is not None else
                u"No wall on that line: a new one is drawn behind the back bar.")

        def go():
            self.form.load()
            self.recompute()
        self.dispatch(go)
        return note + u" Check the drawing, then Place."

    def _place(self, s, e):
        if self.opened is not None:
            self._start(self._update_in_revit, u"Updating in Revit...")
            return
        self._start(self._place_in_revit, u"Working in Revit...")

    def _update_in_revit(self):
        doc = HOST_APP.doc
        old = self.opened
        now = B.space_of(doc, [B.eid(i) for i in old["ids"]], adopt=old.get("adopted")) if old["ids"] else None
        if now is None or now["uid"] != old["uid"]:
            return u"Not updated: {0} is no longer in the model. New places this design as a new one.".format(
                old["name"])
        sp, checks, wings = self.sp, self.checks, self.wings
        self._save()
        changed = [c for c in REC.compare(now["rec"], now["now"]) if not c.ok]
        if changed and not forms.alert(u"{0} was changed by hand in the model:\n\n{1}\n\nUpdate puts it back as the "
                                       u"design has it. Update?".format(old["name"], u"\n".join(c.text for c in changed)),
                                       yes=True, no=True):
            return u"Not updated."
        bad = [c for c in checks if S.of(c) == S.FAIL]
        if bad and not forms.alert(u"{0} to fix:\n\n{1}\n\nUpdate anyway?".format(
                len(bad), u"\n".join(c.text for c in bad[:6])), yes=True, no=True):
            return u"Not updated."
        with forms.ProgressBar(title=u"Counter space families ({value} of {max_value})") as pb:
            fams, failed = B.ensure_families(doc, HOST_APP.app, self.resources_dir, wings,
                                             lambda i, n, name: pb.update_progress(i + 1, n))
        o = self.opts
        res = B.update(doc, now, wings, B.Options(clearances=o.clearances, circuits=o.circuits,
                                                  panel_id=o.panel or None), fams)
        msg = summary(sp, res, failed)
        msg[0] = msg[0].replace(u" placed:", u" updated:")
        again = [x for x in B.spaces(doc) if x["uid"] == old["uid"]]

        def go():
            self.placed, self.last = res.get("ids", {}), msg
            self.opened = again[0] if again else None
            self.model_checks = REC.compare(again[0]["rec"], again[0]["now"]) if again else []
            self.recompute()
        self.dispatch(go)
        return msg[0] + u" The Numbers tab has what was made."

    def _place_in_revit(self):
        doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
        level = getattr(uidoc.ActiveView, "GenLevel", None)
        if level is None:
            return u"Not placed: open a floor plan."
        if self.base is None:
            r = self._pick_in_revit()
            if self.base is None:
                return r
            self._plan()
        sp, checks, wings = self.sp, self.checks, self.wings
        self._save()
        bad = [c for c in checks if S.of(c) == S.FAIL]
        if bad and not forms.alert(u"{0} to fix:\n\n{1}\n\nPlace it anyway?".format(
                len(bad), u"\n".join(c.text for c in bad[:6])), yes=True, no=True):
            return u"Not placed."
        origin, U, V = frame_for(self.base, sp)
        self.base = None                                  # used: the next counter asks again
        with forms.ProgressBar(title=u"Counter space families ({value} of {max_value})") as pb:
            fams, failed = B.ensure_families(doc, HOST_APP.app, self.resources_dir, wings,
                                             lambda i, n, name: pb.update_progress(i + 1, n))
        o = self.opts
        res = B.build(doc, wings, origin, U, V, level,
                      B.Options(clearances=o.clearances, circuits=o.circuits, panel_id=o.panel or None), fams)
        msg = summary(sp, res, failed)
        self.placed, self.last = res.get("ids", {}), msg
        try:
            again = [x for x in B.spaces(doc) if x["uid"] == res["unit"]]
        except Exception:
            again = []

        def go():
            if again:                                     # open: the next Place is an Update of it
                self.opened, self.model_checks = again[0], []
            self.recompute()
        self.dispatch(go)
        return msg[0] + u" Select Unit and Remove Unit know it by that name. The Numbers tab has what was made" + (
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
    o, d = base.origin, base.along
    best = None
    for w in FilteredElementCollector(doc).OfClass(Wall).WhereElementIsNotElementType():
        c = getattr(w.Location, "Curve", None)
        if not isinstance(c, Line):
            continue
        a, b = c.GetEndPoint(0), c.GetEndPoint(1)
        e = (b - a).Normalize()
        if abs(e.X * d.Y - e.Y * d.X) > 0.02:
            continue
        r = o - a
        off = abs(r.X * e.Y - r.Y * e.X)
        t = r.X * e.X + r.Y * e.Y
        if off <= w.Width / 2.0 + 2.0 * B.IN and -1.0 <= t <= c.Length + 1.0:
            try:
                base_z = doc.GetElement(w.LevelId).Elevation
            except Exception:
                base_z = level.Elevation
            if abs(base_z - level.Elevation) < 4.0 and (best is None or off < best[0]):
                best = (off, w)
    return best[1] if best else None


def frame_for(base, sp):
    """(origin, U, V) of the main wing on the picked line. An L's corner is at the line's left end as the customers
    see it, an inverted L's at its right end: the run is slid to that end when the line is longer than the run.
    (The frame's origin is the customers' right end; U runs to their left.)"""
    cfg = sp.cfg
    if base.length is None or cfg.shape not in C.L_SHAPES:
        return base.frame(sp.L * B.IN)
    origin, U, V = base.frame(base.length)
    if cfg.shape == "L":
        origin = origin + U * max(base.length - sp.L * B.IN, 0.0)
    return origin, U, V


def summary(sp, res, failed):
    msg = [u"Counter space {0} placed: {1} pieces, unit {2}.".format(C.fmt_ft_in(sp.L), res["placed"], res["unit"])]
    c = res.get("circuits")
    if c:
        msg.append(u"Circuits: {0} made, {1} on a panel{2}.".format(
            c["made"], c["on_panel"], u"" if c["on_panel"] else u" (pick a panel, or assign them in Revit)"))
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
    return UW.launch(ENVVAR_KEY, lambda: CounterApp(resources_dir))
