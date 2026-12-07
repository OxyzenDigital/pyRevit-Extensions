# -*- coding: utf-8 -*-
"""Create new tab of the Commercial Kitchen window: the placement steps, the layouts to compare, every setting, and
Place. The engine runs on a background thread: first the plan, then the routing and the checks, then the other
layouts and - when something fails - the changes that fix it. (WPF / IronPython.)"""

import json
import traceback

from System import Action, TimeSpan
from System.Threading import Thread, ThreadStart
from System.Windows import FontWeights, HorizontalAlignment, TextWrapping, Thickness, Visibility
from System.Windows.Controls import Button, ComboBox, StackPanel, TextBlock
from System.Windows.Threading import DispatcherTimer

from Autodesk.Revit.DB import XYZ
from Autodesk.Revit.Exceptions import OperationCanceledException

from pyrevit import HOST_APP, forms, script

from commkitchen import builder as B
from commkitchen import catalog as C
from commkitchen import choices as CH
from commkitchen import famgen as F
from commkitchen import form as FM
from commkitchen import layout as L
from commkitchen import planview as PV
from commkitchen import report as RP
from commkitchen import rules as R

CONFIG_SECTION = "ODICommercialKitchen"
WALLS = [("auto", u"Auto"), ("back", u"Hood wall"), ("left", u"Left wall"), ("right", u"Right wall"),
         ("front", u"Front wall")]
SIDES = [("wall", u"Wall"), ("open", u"Open"), ("counter", u"Counter / food display")]
DOOR_POS = [("right", u"Right"), ("center", u"Center"), ("left", u"Left"), ("auto", u"Auto (smallest)")]
SWINGS = [("out", u"Out of the kitchen"), ("in", u"Into the kitchen")]
HOODS = [(0.0, u"Auto (next stock size)")] + [(x, u"{0:g} ft".format(x / 12.0)) for x in C.HOOD_SIZES]
MUA_MODES = [("hood", u"Hood front plenum"), ("ceiling", u"Ceiling diffusers")]
SEWERS = [("back", u"Hood wall"), ("left", u"Left wall"), ("right", u"Right wall"), ("front", u"Front wall")]
SERVICES = [("208Y/120", u"208Y/120 V, 3-phase"), ("120/240", u"120/240 V, 1-phase")]
GAS_ROUTES = [("ceiling", u"Above the ceiling"), ("floor", u"Under the floor")]
CHIP_ON, CHIP_EDGE = (204, 232, 246), (6, 150, 215)
FIXES_MAX = 4


class ModelOpts(object):
    """What Place makes besides the equipment."""

    def __init__(self):
        self.walls = True
        self.wall_type = None
        self.door_type = None
        self.room = True
        self.clearances = True
        self.duct = True
        self.circuits = True
        self.panel = 0
        self.ceiling = True
        self.group = False


def short(label):
    return label.split(u" (")[0].split(u",")[0]


class CreateTab(object):
    def __init__(self, app, doc, resources_dir):
        self.app, self.w, self.resources_dir = app, app, resources_dir
        self.cfg = L.Config()
        self.opts = ModelOpts()
        self.sc, self.checks, self.ready = None, [], False
        self.selected = None
        self.room_info = None                 # {"name", "frames": [(fr, W, D, sides)], "t_wall", "id"}: a room to lay out in
        self.in_room, self.room_turn = False, 0
        self._gen = 0
        self._worker = False
        self._busy = False
        self._filling = True
        self._alts = []
        self._want = None
        self.fixed = False

        self.plan = PV.PlanCanvas(app.cvPlan, self._plan_clicked)
        app.btnFit.Click += lambda s, e: self.plan.zoom_fit()
        app.btnZoomIn.Click += lambda s, e: self.plan.zoom_by(1.25)
        app.btnZoomOut.Click += lambda s, e: self.plan.zoom_by(0.8)
        app.chkMep.Click += self._mep_shown
        app.chkTop.Click += self._mep_shown
        app.btnPlace.Click += self._place
        app.lbChecks.SelectionChanged += self._check_picked
        app.cbSelWall.SelectionChanged += self._sel_wall
        app.chkSelHard.Click += self._sel_hard
        app.btnSelMore.Click += lambda s, e: self._sel_count(1)
        app.btnSelLess.Click += lambda s, e: self._sel_count(-1)

        self.timer = DispatcherTimer()
        self.timer.Interval = TimeSpan.FromMilliseconds(300)
        self.timer.Tick += self._tick
        self.load_lists(doc)
        self._build_steps()
        self._build_form()
        self._build_presets()
        self._load_settings()
        self._filling = False
        self.show_cfg()

    # -- lists from the model (API context) -----------------------------------------------------------
    def load_lists(self, doc):
        from commkitchen import elecbuild as EB
        self.wall_types = B.wall_types(doc)
        self.door_syms = B.door_symbols(doc)
        try:
            self.panels = EB.panels(doc)
        except Exception:
            self.panels = []
        pick = B.default_wall(self.wall_types)
        self._def_wall = B.eid_val(pick.Id) if pick is not None else None
        self._wall_w = dict((B.eid_val(w.Id), w.Width * 12.0) for w in self.wall_types)
        best, bd = None, None
        for s in self.door_syms:
            w = B.symbol_width_in(s)
            if w:
                d = abs(w - 36.0) + (0 if "single" in s.FamilyName.lower() else 3)
                if bd is None or d < bd:
                    best, bd = s, d
        self._def_door = B.eid_val(best.Id) if best is not None else 0

    def panel_pairs(self):
        return [(0, u"No panel (assign later)")] + [(i, n) for n, i in self.panels]

    # -- building the palette -------------------------------------------------------------------------
    def _build_steps(self):
        self.steps = {}
        for n, st in enumerate(CH.STEPS):
            sp = StackPanel()
            sp.Width = 158
            sp.Margin = Thickness(0, 0, 6, 3)
            t = TextBlock()
            t.Text = u"{0}  {1}".format(n + 1, st.title)
            t.FontWeight = FontWeights.SemiBold
            cb = ComboBox()
            cb.Tag = st.key
            cb.ToolTip = st.tip
            FM.fill(cb, st.pairs())
            cb.SelectionChanged += self._step_changed
            h = TextBlock()
            h.Style = self.w.FindResource("Hint")
            h.TextWrapping = TextWrapping.NoWrap
            h.Text = u" "
            for x in (t, cb, h):
                sp.Children.Add(x)
            self.w.pnlSteps.Children.Add(sp)
            self.steps[st.key] = (st, cb, h)

    def _build_form(self):
        f = self.form = FM.Form(self.w, self.w.pnlForm, self._changed)

        def cfg():
            return self.cfg

        def opt():
            return self.opts

        def line(k, walls=True):
            f.count(k, short(C.EQUIP[k].Label), lambda: (CH.qty(self.cfg, k), CH.wall_of(self.cfg, k)),
                    lambda n, w: CH.set_qty(self.cfg, k, n, w), WALLS, C.EQUIP[k].Label)

        def hot(k):
            f.count(k, short(C.EQUIP[k].Label), lambda: (self.cfg.hot.count(k), None),
                    lambda n, w: self._set_hot(k, n), None, C.EQUIP[k].Label)

        f.cat("room", u"Room and access")
        self._room_row(f)
        f.combo(cfg, "shape", u"Layout", CH.SHAPES, u"The walls the equipment stands on")
        f.check(self_of(self), "fixed", u"Hold the size below (else the smallest room that passes)")
        f.length(cfg, "W", u"Along the hood wall", u"e.g. 22'-0\". Blank: the shortest that works", blank=True)
        f.length(cfg, "D", u"Depth", u"e.g. 12'-0\". Blank: the shallowest that works", blank=True)
        f.num(cfg, "max_ratio", u"Longest : shortest side, max", lo=1.0, hi=6.0)
        f.num(cfg, "aisle", u"Work aisle (in)", u"36 minimum, 42 one cook, 48 opposed lines", lo=36.0, hi=96.0)
        for w, lbl in (("left", u"Left side"), ("right", u"Right side"), ("front", u"Front side")):
            f.combo(self_side(self, w), "kind", lbl, SIDES)
        f.combo(cfg, "door_pos", u"Door", DOOR_POS)
        f.combo(cfg, "door_swing", u"Door swing", SWINGS)
        f.length(cfg, "ceiling_h", u"Ceiling height", default=120.0)
        f.length(cfg, "roof_h", u"Roof deck height", u"Blank: 6 ft above the ceiling", blank=True)
        f.info("room")

        f.cat("cook", u"1  Hood and cook line")
        for k in C.HOT_KEYS:
            hot(k)
        f.combo(cfg, "hood_len", u"Hood length", HOODS, u"Auto: cook line + 6\" each side, next stock size",
                get=lambda v: v or 0.0, put=lambda k: k or None)
        f.combo(cfg, "hood_pos", u"Hood position", CH.HOOD_POS)
        f.check(cfg, "auto_baffle", u"Steel baffle where a fryer is under 16\" from a flame")
        f.check(cfg, "mua", u"Makeup air")
        f.combo(cfg, "mua_mode", u"Makeup air through", MUA_MODES)
        f.num(cfg, "mua_fraction", u"Makeup air, % of exhaust", k=0.01, lo=0.5, hi=1.0)
        f.check(cfg, "roof_units", u"Exhaust fan and units on the roof")
        f.info("cook")

        f.cat("prep", u"2  Prep, holding and display", False)
        for k in ("prep_table48", "worktable48", "ventless", "hot_hold", "food_display48"):
            line(k)
        f.cat("wash", u"3  Cleaning", False)
        for k in ("three_comp", "dump_sink", "prep_sink", "mop_sink"):
            line(k)
        f.cat("hand", u"4  Hand sinks", False)
        line("hand_sink")
        f.num(cfg, "handsink_dist", u"Reach from a station (ft)", u"Local rule; 20 to 25 ft is common", k=12.0, lo=60.0)
        f.num(cfg, "splash_trigger", u"Splash guard within (in)", lo=0.0)
        f.check(cfg, "auto_guard", u"Add splash guards where needed")
        f.cat("cold", u"6  Cold storage and ice", False)
        for k in ("reachin_ref1", "reachin_ref2", "reachin_frz1", "reachin_frz2", "ice", "shelving"):
            line(k)

        f.cat("fire", u"7  Fire protection", False)
        f.check(cfg, "suppression", u"Hood suppression system (wet chemical)")
        f.info("fire")
        f.check(cfg, "pull_station", u"Manual pull station on the way out")
        f.check(cfg, "fuel_shutoff", u"Fuel and power shutoff with reset")
        f.check(cfg, "k_ext", u"Class K extinguisher")
        f.check(cfg, "horn_strobe", u"Horn / strobe")
        f.check(cfg, "heat_det", u"Heat detector")

        f.cat("power", u"8  Power and lights")
        f.combo(opt, "panel", u"Panel", self.panel_pairs(), u"The circuits go on this panel")
        f.combo(cfg, "service", u"Service", SERVICES)
        f.info("power")
        f.check(cfg, "receptacles", u"Outlet or disconnect at every powered item")
        f.check(cfg, "counter_outlets", u"GFCI outlets over tables and counters")
        f.check(cfg, "switches", u"Light switch at the door, hood switch")
        f.check(cfg, "lights", u"Ceiling lights, 50 fc")
        f.info("wired", u"Wired direct instead of plugged (dedicated circuit, disconnect):")
        for k in CH.PLUGGABLE:
            f.check(self_wired(self, k), "on", short(C.EQUIP[k].Label))

        f.cat("gas", u"9  Gas, water and drains", False)
        f.combo(cfg, "gas_route", u"Gas main", GAS_ROUTES)
        f.num(cfg, "gas_meter_ft", u"Gas meter to kitchen (ft)", lo=0.0)
        f.info("gas")
        f.check(cfg, "water_heater", u"Tankless water heater over the mop sink")
        f.num(cfg, "tankless_btu", u"Heater input (Btu/h)", lo=20000.0)
        f.num(cfg, "inlet_f", u"Cold water (F)")
        f.num(cfg, "setpoint_f", u"Hot water setpoint (F)")
        f.info("water")
        f.check(cfg, "floor_sinks", u"Floor sinks under indirect wastes")
        f.check(cfg, "floor_drain", u"Floor drain at the cook line")
        f.check(cfg, "grease_int", u"Grease interceptor outside")
        f.num(cfg, "gi_min_gal", u"Interceptor minimum (gal)", lo=0.0, whole=True)
        f.num(cfg, "gi_gal", u"Interceptor size (gal)", u"Blank: from the fixture units", blank=True, whole=True)
        f.combo(cfg, "sewer_wall", u"Sewer leaves through", SEWERS)

        f.cat("fin", u"10  Finishes and cooling", False)
        f.check(cfg, "ss_finish", u"Stainless wall at the hood, 18\" past each end")
        f.check(cfg, "tile_floor", u"6x6 red quarry tile floor")
        f.check(opt, "ceiling", u"2x4 washable ceiling")
        f.check(cfg, "cooling", u"Rooftop cooling unit and its ducts")

        f.cat("model", u"In the model", False)
        f.check(opt, "walls", u"Walls and room separation lines")
        f.combo(opt, "wall_type", u"Wall type", [(B.eid_val(w.Id), B.elem_name(w)) for w in self.wall_types])
        f.combo(opt, "door_type", u"Door type", [(0, u"(no door)")] + [
            (B.eid_val(s.Id), u"{0} : {1}".format(s.FamilyName, B.elem_name(s))) for s in self.door_syms])
        f.check(opt, "room", u"Room named KITCHEN")
        f.check(opt, "duct", u"Pipes, gas and ducts")
        f.check(opt, "circuits", u"Power circuits")
        f.check(opt, "clearances", u"Clearance zones")
        f.check(opt, "group", u"Group the equipment")

    def _room_row(self, f):
        cb = ComboBox()
        f.row(u"Lay out in", cb, u"A new room (you pick the corner), or the room selected in Revit with this wall for the hood")
        cb.SelectionChanged += self._room_picked
        self.cbRoom = cb
        FM.fill(cb, [(-1, u"A new room")])

    def _set_hot(self, k, n):
        have = self.cfg.hot.count(k)
        if n == have:
            return
        self.cfg.hot = CH.cook_order([x for x in self.cfg.hot if x != k] + [k] * int(n))

    # -- settings -------------------------------------------------------------------------------------
    def _load_settings(self):
        self.opts.wall_type, self.opts.door_type = self._def_wall, self._def_door
        d = {}
        try:
            d = json.loads(script.get_config(CONFIG_SECTION).get_option("settings2", "") or "{}")
        except Exception:
            d = {}
        if d.get("cfg"):
            self.cfg = L.Config.from_dict(d["cfg"])
        for k, v in (d.get("opts") or {}).items():
            if hasattr(self.opts, k) and k not in ("wall_type", "door_type", "panel"):
                setattr(self.opts, k, v)
        self.fixed = bool(d.get("fixed"))
        if self.panels:
            self.opts.panel = self.panels[0][1]

    def save_settings(self):
        try:
            c = self.cfg.to_dict()
            if self.in_room:
                c["W"] = c["D"] = None
            o = dict((k, v) for k, v in self.opts.__dict__.items() if k not in ("wall_type", "door_type", "panel"))
            conf = script.get_config(CONFIG_SECTION)
            conf.settings2 = json.dumps({"cfg": c, "opts": o, "fixed": self.fixed and not self.in_room})
            script.save_config()
        except Exception:
            pass

    # -- the room to lay out in ---------------------------------------------------------------------
    def set_room(self, info, use=False):
        """A room selected in Revit (UI thread). use: lay out in it now."""
        self.room_info = info
        was, self._filling = self._filling, True
        try:
            pairs = [(-1, u"A new room")]
            if info is not None:
                for q, (_fr, W, _D, sd) in enumerate(info["frames"]):
                    if sd.get("back") != "open":
                        pairs.append((q, u"{0}: hood on the {1} wall {2}".format(info["name"], C.fmt_ft_in(W), "ABCD"[q])))
            FM.fill(self.cbRoom, pairs, pairs[1][0] if use and len(pairs) > 1 else -1)
        finally:
            self._filling = was
        if use or self.in_room:
            self._room_picked(None, None)

    def _room_picked(self, s, e):
        if self._filling:
            return
        o = self.cbRoom.SelectedItem
        q = o.Key if o is not None else -1
        self.in_room = q >= 0 and self.room_info is not None
        if self.in_room:
            _fr, W, D, sd = self.room_info["frames"][q]
            self.room_turn = q
            self.cfg.W, self.cfg.D = W, D
            self.cfg.sides = dict((k, v) for k, v in sd.items() if k != "back")
            self.cfg.shape = "rect"
            self.fixed = True
            self.opts.walls = self.opts.room = False
        else:
            self.cfg.W = self.cfg.D = None
            self.fixed = False
            self.opts.walls = self.opts.room = True
        self.show_cfg()
        self.recompute()

    # -- UI <-> Config --------------------------------------------------------------------------------
    def show_cfg(self):
        was, self._filling = self._filling, True
        try:
            self.form.load()
            for _k, (st, cb, _h) in self.steps.items():
                FM.pick(cb, st.current(self.cfg))
            for k in ("W", "D"):
                self.form.ctl[k].IsEnabled = not self.in_room
            self.form.ctl["fixed"].IsEnabled = not self.in_room
        finally:
            self._filling = was

    def _changed(self):
        if self._filling:
            return
        shape, size = self.cfg.shape, (self.cfg.W, self.cfg.D)
        self.form.store()
        if self.cfg.shape != shape and not self.in_room:
            CH.set_shape(self.cfg, self.cfg.shape)
        if (self.cfg.W, self.cfg.D) != size and (self.cfg.W or self.cfg.D):
            self.fixed = True                           # typing a size holds it
        if self.in_room:
            self.cfg.W, self.cfg.D = self.room_info["frames"][self.room_turn][1:3]
        if self.cfg.roof_h is not None and self.cfg.roof_h <= self.cfg.ceiling_h + 12.0:
            self.cfg.roof_h = None
        self.show_cfg()
        self.timer.Stop()
        self.timer.Start()

    def _tick(self, s, e):
        self.timer.Stop()
        self.recompute()

    def _step_changed(self, s, e):
        if self._filling or s.SelectedItem is None:
            return
        st = self.steps[s.Tag][0]
        ex = self.form.cats.get(st.cat)
        if ex is not None:
            ex.IsExpanded = True
            ex.BringIntoView()
        if not st.put(self.cfg, s.SelectedItem.Key):
            return
        self.show_cfg()
        self.recompute()

    def engine_cfg(self):
        c = L.Config.from_dict(json.loads(json.dumps(self.cfg.to_dict())))
        if not self.fixed and not self.in_room:
            c.W = c.D = None
        return c

    def wall_t(self):
        """Thickness (in) of the walls it will stand in: the pipes shown are the ones built."""
        if self.in_room:
            return self.room_info["t_wall"]
        return self._wall_w.get(self.opts.wall_type or self._def_wall) if self.opts.walls else None

    # -- engine, off the UI thread --------------------------------------------------------------------
    def recompute(self):
        self._gen += 1
        self._want = (self._gen, self.engine_cfg(), self.in_room and dict(self.cfg.sides), self.wall_t())
        self.ready = False
        self.w.btnPlace.IsEnabled = False
        self.w.statusLabel.Text = u"Laying out…"
        if self._worker:
            return                                      # the running worker picks it up
        self._worker = True
        th = Thread(ThreadStart(self._work))
        th.IsBackground = True
        th.Start()

    def _post(self, gen, fn, *a):
        def go():
            if gen == self._gen and not self.app._closing:
                try:
                    fn(*a)
                except Exception:
                    self.w.statusLabel.Text = traceback.format_exc()
        self.w.Dispatcher.BeginInvoke(Action(go))

    def _work(self):
        while not self.app._closing:
            gen, cfg, sides, t_wall = self._want
            try:
                self._stages(gen, cfg, sides, t_wall)
            except Exception:
                self._post(gen, self._failed, traceback.format_exc())
            if gen == self._gen:
                self._worker = False
                if gen == self._gen:
                    return
                self._worker = True                      # asked for again just now

    def _stages(self, gen, cfg, sides, t_wall):
        cfg._stop = lambda: gen != self._gen or self.app._closing
        sc, info = L.plan(cfg)
        sc.t_wall = t_wall
        self._post(gen, self._show_plan, sc, info)
        if gen != self._gen:
            return
        from commkitchen import mep as M
        M.get(sc)
        if gen != self._gen:
            return
        checks = R.run(sc)
        text = RP.calc_text(cfg, sc)
        hints = CH.hints(sc, checks)
        self._post(gen, self._show_checks, sc, checks, text, hints)
        alts = []
        for key, c in CH.layouts(cfg, sides if sides is not False else None):
            if gen != self._gen:
                return
            if sides and key[0] != "rect" and any([(sides or {}).get(w, "wall") != "wall"
                                                   for w in L.SHAPE_WALLS[key[0]] if w != "back"]):
                continue
            s2, i2 = L.plan(c)
            alts.append((key, c, s2.W, s2.D, bool(i2.get("ok")) and not s2.failures, [t for _k, t in s2.failures]))
        self._post(gen, self._show_alts, alts)
        bad = [c for c in checks if c.severity == "fail"]
        if not bad:
            return
        got = []
        for label, c in CH.fixes(cfg)[:7]:
            if gen != self._gen:
                return
            c._stop = cfg._stop
            s2, i2 = L.plan(c)
            left = [x for x in R.run(s2) if x.severity == "fail"]
            if len(left) < len(bad):
                got.append((label, c, s2.W, s2.D, left))
                self._post(gen, self._show_fixes, bad, list(got))
                if len(got) >= FIXES_MAX:
                    break
        self._post(gen, self._show_fixes, bad, got, True)

    # -- results ----------------------------------------------------------------------------------------
    def _failed(self, err):
        self.w.txtHeadline.Text = u"Could not lay out the kitchen"
        self.w.txtChecks.Text = err
        self.w.statusLabel.Text = u"Change a setting and it tries again."

    def _size_text(self, sc):
        return u"{0} x {1}  ·  {2:.0f} sf  ·  {3} hood".format(
            C.fmt_ft_in(sc.W), C.fmt_ft_in(sc.D), sc.area_sf(),
            C.fmt_ft_in(sc.hood.w) if sc.hood is not None else u"no")

    def _show_plan(self, sc, info):
        self.sc, self.info, self.checks = sc, info, []
        self.w.txtHeadline.Text = self._size_text(sc)
        self.w.txtChecks.Text = u"Routing pipes and ducts, checking…"
        self.w.txtChecks.Foreground = PV.brush((107, 107, 107))
        self.plan.show_mep = False
        sel = self.selected
        self.selected = self._again(sel)
        self.plan.show(sc, [], self.selected)
        self.w.pnlFix.Visibility = Visibility.Collapsed
        for k, (_st, _cb, h) in self.steps.items():
            h.Text = u" "

    def _again(self, sel):
        """The item of the new plan that was selected in the old one."""
        if sel is None:
            return None
        same = [i for i in self.sc.insts if i.key == sel.key]
        return min(same, key=lambda i: abs(i.along - sel.along) + (0 if i.wall == sel.wall else 1e4)) if same else None

    def _show_checks(self, sc, checks, text, hints):
        w = self.w
        self.checks, self.ready = checks, True
        f, n = R.summary(checks)
        if f:
            t = u"✗ {0} check(s) fail: {1}".format(f, next(c.text for c in checks if c.severity == "fail"))
        else:
            t = u"✓ {0} checks pass{1}".format(len([c for c in checks if c.severity == "ok"]),
                                              u", {0} warning(s)".format(n) if n else u"")
        w.txtChecks.Text = t
        w.txtChecks.Foreground = PV.brush((220, 38, 38) if f else (22, 163, 74))
        why = self.info.get("why", {})
        notes = [u"{0}: 2\" less and {1}".format(lbl, why[k]) for k, lbl in
                 (("W", u"Length"), ("D", u"Depth")) if why.get(k)]
        self.form.say("room", u"\n".join(notes + list(sc.notes)) or u"The smallest room that passes."
                      if not (self.fixed or self.in_room) else u"\n".join(sc.notes) or u"Fits.")
        for k, (_st, _cb, h) in self.steps.items():
            h.Text = hints.get(k, u" ")
            h.ToolTip = h.Text
        for k in ("cook", "fire", "power", "gas"):
            self.form.say(k, hints.get(k, u""))
        wh = R.calcs(sc.cfg, sc)["hw"]
        self.form.say("water", u"{0:.1f} gpm peak: {1} heater(s)".format(wh["peak_gpm"], wh["units"])
                      if wh["peak_gpm"] else u"")
        self.app.fill_checks(w.lbChecks, checks)
        self.app.fill_circuits(w.lbCircuits, sc)
        w.txtCalcs.Text = text
        self.plan.show_mep = bool(w.chkMep.IsChecked)
        self.plan.show(sc, checks, self.selected)
        self.show_selected()
        w.btnPlace.IsEnabled = not self._busy
        w.statusLabel.Text = u"Click an item in the plan for its settings. Wheel zooms, right-drag pans. Comparing layouts…"
        if not f:
            w.pnlFix.Visibility = Visibility.Collapsed
        else:
            self._show_fixes([c for c in checks if c.severity == "fail"], [])

    def _chip(self, panel, text, tip, on, click, tag):
        b = Button()
        b.Content, b.ToolTip, b.Tag = text, tip, tag
        b.Style = self.w.FindResource("Chip")
        if on:
            b.Background, b.BorderBrush = PV.brush(CHIP_ON), PV.brush(CHIP_EDGE)
            b.FontWeight = FontWeights.SemiBold
        b.Click += click
        panel.Children.Add(b)

    def _show_alts(self, alts):
        p = self.w.pnlThemes
        p.Children.Clear()
        ok = [a for a in alts if a[4]]
        least = min([a[2] * a[3] for a in ok]) if ok else None
        held = self.fixed or self.in_room
        for key, c, W, D, fits, why in sorted(alts, key=lambda a: (not a[4], a[2] * a[3])):
            t = u"{0}, hood {1}".format(CH.SHAPE_SHORT[key[0]], key[1])
            if not held and fits:
                t += u"  ·  {0:.0f} sf".format(W * D / 144.0)
                if W * D == least:
                    t += u", smallest"
            if not fits:
                t += u"  ✗"
            tip = u"{0} x {1}\n{2}".format(C.fmt_ft_in(W), C.fmt_ft_in(D), u"Everything fits" if fits else
                                           u"Does not fit: " + u"; ".join(why[:3]))
            self._chip(p, t, tip, key == (self.cfg.shape, self.cfg.hood_pos), self._alt_clicked, (key, c))
        self.w.statusLabel.Text = u"Click an item in the plan for its settings. Wheel zooms, right-drag pans."

    def _take(self, c):
        """Use a Config the engine made (a layout chip, a fix, a preset)."""
        c = L.Config.from_dict(json.loads(json.dumps(c.to_dict())))
        if not self.in_room and not self.fixed:
            c.W, c.D = self.cfg.W, self.cfg.D
        self.cfg = c
        self.show_cfg()
        self.recompute()

    def _alt_clicked(self, s, e):
        self._take(s.Tag[1])

    def _show_fixes(self, bad, fixes, done=False):
        w = self.w
        w.pnlFix.Visibility = Visibility.Visible
        w.txtFixHead.Text = u"How to pass  ({0} check{1})".format(len(bad), u" fails" if len(bad) == 1 else u"s fail")
        sp = w.spFixes
        sp.Children.Clear()
        for c in bad[:3]:
            sp.Children.Add(self.app.line(u"✗ " + c.text, (185, 28, 28)))
        if not fixes:
            sp.Children.Add(self.app.line(u"No single change makes it pass: free the size, pick another layout above, "
                                          u"or leave something out." if done else u"Trying changes…", (107, 114, 128)))
            return
        sp.Children.Add(self.app.line(u"Tested fixes (click to apply):", (55, 65, 81), bold=True))
        for label, c, W, D, left in fixes:
            b = Button()
            b.HorizontalContentAlignment = HorizontalAlignment.Left
            b.Margin = Thickness(0, 2, 0, 0)
            b.Background = PV.brush((255, 255, 255))
            b.Content = self.app.line(u"{0}  ·  {1} x {2}, {3}".format(
                label, C.fmt_ft_in(W), C.fmt_ft_in(D), u"passes" if not left else u"{0} left".format(len(left))),
                (22, 163, 74) if not left else (180, 83, 9))
            b.Tag = c
            b.Click += self._fix_clicked
            sp.Children.Add(b)

    def _fix_clicked(self, s, e):
        c = s.Tag
        if self.in_room and (c.W, c.D) != (self.cfg.W, self.cfg.D):
            self.in_room = False
            self.opts.walls = self.opts.room = True
            was, self._filling = self._filling, True
            FM.pick(self.cbRoom, -1)
            self._filling = was
        self.fixed = bool(c.W or c.D)
        self._take(c)

    def _build_presets(self):
        for name, tip, kw in CH.PRESETS:
            self._chip(self.w.pnlPresets, name, tip, False, self._preset, kw)

    def _preset(self, s, e):
        c = L.Config(**json.loads(json.dumps(s.Tag)))
        c.line = [tuple(x) for x in c.line]
        if self.in_room:
            c.W, c.D, c.sides = self.cfg.W, self.cfg.D, dict(self.cfg.sides)
            c.shape = "rect"
        for k in ("ceiling_h", "roof_h", "service", "sewer_wall", "gas_meter_ft"):
            setattr(c, k, getattr(self.cfg, k))
        if not self.in_room:
            self.fixed = False
        self.cfg = c
        self.show_cfg()
        self.recompute()

    # -- plan and selection ---------------------------------------------------------------------------
    def _mep_shown(self, s, e):
        self.plan.show_mep = bool(self.w.chkMep.IsChecked) and self.ready
        self.plan.show_top = bool(self.w.chkTop.IsChecked)
        self.plan.draw()

    def _plan_clicked(self, inst):
        self.selected = inst
        self.plan.select(inst)
        self.show_selected()
        if inst is not None:
            self.w.tabSel.IsSelected = True

    def _check_picked(self, s, e):
        it = self.w.lbChecks.SelectedItem
        c = it.Tag if it is not None else None
        if c is None or self.sc is None:
            return
        self.selected = next((i for k in c.keys for i in self.sc.insts if i.key == k), None)
        self.plan.select(self.selected)
        self.show_selected()

    def show_selected(self):
        w, it = self.w, self.selected
        self.app.describe(it, self.sc, self.checks, w.txtSelName, w.txtSelKind, w.lbSel)
        was, self._filling = self._filling, True
        try:
            on_line = it is not None and it.key in C.LINE_KEYS
            hot = it is not None and it.key in C.HOT_KEYS
            w.pnlSelWall.Visibility = Visibility.Visible if on_line else Visibility.Collapsed
            w.pnlSelBtn.Visibility = Visibility.Visible if on_line or hot else Visibility.Collapsed
            if on_line:
                FM.fill(w.cbSelWall, WALLS, CH.wall_of(self.cfg, it.key))
            plug = it is not None and it.key in CH.PLUGGABLE
            w.chkSelHard.Visibility = Visibility.Visible if plug else Visibility.Collapsed
            w.chkSelHard.IsChecked = plug and it.key in (self.cfg.hardwired or [])
        finally:
            self._filling = was

    def _sel_wall(self, s, e):
        o = self.w.cbSelWall.SelectedItem
        if self._filling or self.selected is None or o is None:
            return
        CH.set_qty(self.cfg, self.selected.key, CH.qty(self.cfg, self.selected.key), o.Key)
        self.show_cfg()
        self.recompute()

    def _sel_hard(self, s, e):
        if self.selected is None:
            return
        self_wired(self, self.selected.key)().on = bool(self.w.chkSelHard.IsChecked)
        self.show_cfg()
        self.recompute()

    def _sel_count(self, d):
        it = self.selected
        if it is None:
            return
        if it.key in C.HOT_KEYS:
            self._set_hot(it.key, max(self.cfg.hot.count(it.key) + d, 0))
        else:
            CH.set_qty(self.cfg, it.key, max(CH.qty(self.cfg, it.key) + d, 0))
        self.show_cfg()
        self.recompute()

    # -- place (Revit API context) ----------------------------------------------------------------------
    def _place(self, s, e):
        if self.sc is None or not self.ready or self._busy:
            return
        self._busy = True
        self.w.btnPlace.IsEnabled = False
        self.w.statusLabel.Text = u"Working in Revit…"
        if not self.app.run_in_revit(self._place_in_revit, self._done):
            self._done(u"Revit is busy: try again.")

    def _done(self, status=u""):
        def go():
            self._busy = False
            self.w.btnPlace.IsEnabled = self.ready
            if status:
                self.w.statusLabel.Text = status
        self.app.dispatch(go)

    def build_options(self):
        o = self.opts
        return B.Options(walls=o.walls, wall_type_id=B.eid(o.wall_type) if o.wall_type else None,
                         door_symbol_id=B.eid(o.door_type) if o.door_type else None, room=o.room, duct=o.duct,
                         clearances=o.clearances, ceiling=o.ceiling, group=o.group, circuits=o.circuits,
                         panel_id=o.panel or None)

    def _place_in_revit(self):
        doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
        sc, checks = self.sc, self.checks
        self.save_settings()
        bad = [c for c in checks if c.severity == "fail"]
        if bad and not forms.alert(u"{0} check(s) fail:\n\n{1}\n\nPlace it anyway?".format(
                len(bad), u"\n".join(c.text for c in bad[:6])), yes=True, no=True):
            return u"Not placed."
        opts = self.build_options()
        if self.in_room:
            fr = self.room_info["frames"][self.room_turn][0]
            origin, U, V, level = fr.origin, fr.U, fr.V, fr.level
            opts.t_wall = self.room_info["t_wall"]
            opts.in_room = doc.GetElement(B.eid(self.room_info["id"]))
        else:
            level = getattr(uidoc.ActiveView, "GenLevel", None)
            if level is None:
                forms.alert(u"Open a floor plan to place the kitchen.")
                return u"Not placed: open a floor plan."
            try:
                origin, U, V = pick_frame(uidoc)
            except OperationCanceledException:
                return u"Placing cancelled."
        mp = None
        if opts.duct:
            from commkitchen import mep as M
            mp = M.get(sc)
        fams, failed = ensure(doc, self.resources_dir, B.needed_families(sc, mp))
        res = B.build(doc, sc, origin, U, V, level, opts, fams)
        msg = [u"Commercial kitchen {0} placed: {1} items.".format(self._size_text(sc), res["placed"])]
        forms.alert(u"\n\n".join(msg + summary(res, failed)), title=u"Commercial Kitchen")
        room = res.get("room") or opts.in_room
        if room is not None:
            self.app.selected_id = None
            self.app.load(room)
        return u"Placed. Change it in Revit, then use Check room > Update model."


def ensure(doc, resources_dir, names):
    with forms.ProgressBar(title=u"Kitchen families ({value} of {max_value})") as pb:
        def prog(i, n, name):
            pb.update_progress(i + 1, n)
        fams, how = F.ensure_families(doc, HOST_APP.app, resources_dir, names, prog)
    return fams, [u"{0}: {1}".format(k, v) for k, v in how.items() if v.startswith("failed")]


def summary(res, failed):
    msg = []
    m = res.get("mep")
    if m:
        msg.append(u"MEP: {0} pipes and ducts, {1} fittings, {2} caps{3}.".format(
            m["curves"], m["fittings"], m["caps"],
            u", {0} could not be made (see notes)".format(m["failed"]) if m["failed"] else u""))
    if res.get("zones"):
        msg.append(u"{0} clearance zones (tagged, in the 'ODI Clearances' schedule).".format(res["zones"]))
    if failed:
        msg.append(u"Families not built:\n  " + u"\n  ".join(failed))
    if res["missing"]:
        msg.append(u"Not placed (family missing): " + u", ".join(sorted(set(res["missing"]))))
    if res["notes"]:
        msg.append(u"Notes:\n  " + u"\n  ".join(res["notes"][:25]))
    return msg


def pick_frame(uidoc):
    from Autodesk.Revit.UI.Selection import ObjectSnapTypes
    snaps = ObjectSnapTypes.Endpoints | ObjectSnapTypes.Intersections | ObjectSnapTypes.Nearest | \
        ObjectSnapTypes.Perpendicular
    sel = uidoc.Selection
    p0 = sel.PickPoint(snaps, "Kitchen 1/3: inside corner of the hood wall and the left side")
    p1 = sel.PickPoint(snaps, "Kitchen 2/3: a point along the hood wall")
    p2 = sel.PickPoint(snaps, "Kitchen 3/3: a point inside the kitchen")
    U = XYZ(p1.X - p0.X, p1.Y - p0.Y, 0.0)
    if U.GetLength() < 1e-6:
        raise Exception(u"The two wall points are the same.")
    U = U.Normalize()
    side = U.X * (p2.Y - p0.Y) - U.Y * (p2.X - p0.X)
    V = XYZ(-U.Y, U.X, 0.0) if side > 0 else XYZ(U.Y, -U.X, 0.0)
    return XYZ(p0.X, p0.Y, 0.0), U, V


# ---------------------------------------------------------------------------
# Small views on the Config for rows that are not one attribute
# ---------------------------------------------------------------------------
def self_of(tab):
    return lambda: tab


class _Side(object):
    def __init__(self, tab, wall):
        self.__dict__["tab"], self.__dict__["wall"] = tab, wall

    def __getattr__(self, n):
        return self.tab.cfg.side(self.wall)

    def __setattr__(self, n, v):
        s = dict(self.tab.cfg.sides or {})
        s[self.wall] = v
        self.tab.cfg.sides = dict((k, x) for k, x in s.items() if x != "wall")


def self_side(tab, wall):
    o = _Side(tab, wall)
    return lambda: o


class _Wired(object):
    def __init__(self, tab, key):
        self.__dict__["tab"], self.__dict__["key"] = tab, key

    def __getattr__(self, n):
        return self.key in (self.tab.cfg.hardwired or [])

    def __setattr__(self, n, v):
        s = [k for k in (self.tab.cfg.hardwired or []) if k != self.key]
        self.tab.cfg.hardwired = s + [self.key] if v else s


def self_wired(tab, key):
    o = _Wired(tab, key)
    return lambda: o
