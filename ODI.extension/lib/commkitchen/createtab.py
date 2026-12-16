# -*- coding: utf-8 -*-
"""Create tab of the Commercial Kitchen window: the placement steps, the layouts to compare, every setting, and
Place, in the ODI look (odishared.ui). The engine runs on a background thread: first the plan, then the routing and the checks, then the other
layouts and - when something fails - the changes that fix it. (WPF / IronPython.)"""

import json
import traceback

from System import Action, TimeSpan
from System.Threading import Thread, ThreadStart
import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.Windows import FontWeights, HorizontalAlignment, TextTrimming, TextWrapping, Thickness, VerticalAlignment, \
    Visibility
from System.Windows.Controls import Button, CheckBox, ComboBox, Dock, DockPanel, StackPanel, TextBlock
from System.Windows.Threading import DispatcherTimer

from Autodesk.Revit.Exceptions import OperationCanceledException

from pyrevit import HOST_APP, forms, script

from commkitchen import arrange as AR
from commkitchen import builder as B
from commkitchen import catalog as C
from commkitchen import choices as CH
from commkitchen import famgen as F
from commkitchen import layout as L
from commkitchen import planview as PV
from commkitchen import report as RP
from commkitchen import rules as R
from commkitchen import sprites as S
from odishared import placing
from odishared.ui import checks as UC
from odishared.ui import form as FM
from odishared.ui import severity as SV
from odishared.ui import theme as UT

CONFIG_SECTION = "ODICommercialKitchen"
WALLS = [("auto", u"Auto"), ("back", u"Hood wall"), ("left", u"Left wall"), ("right", u"Right wall"),
         ("front", u"Front wall"), ("end", u"L: hood wing end"), ("end2", u"L: side wing end")]
SIDES = [("wall", u"Wall"), ("part", u"Wall behind equipment only"), ("open", u"Open"), ("counter", u"Counter / food display")]
DOOR_POS = [("auto", u"Auto (smallest)"), ("center", u"Center, in line with the aisle"), ("left", u"Left, or hood end"),
            ("right", u"Right, or far end")]
SWINGS = [("both", u"Both ways"), ("out", u"Out of the kitchen"), ("in", u"Into the kitchen")]
LEAVES = [(1, u"One leaf"), (2, u"Pair")]
SPLASH = [("gap", u"Keep the distance below"), ("guard", u"Splash guards, no distance")]
HOODS = [(0.0, u"Auto (next stock size)")] + [(x, u"{0:g} ft".format(x / 12.0)) for x in C.HOOD_SIZES]
MUA_MODES = [("hood", u"Hood front plenum"), ("ceiling", u"Ceiling diffusers")]
AUTO_TURN = 9                 # "Lay out in": the hood on whichever wall of the room suits
SEWERS = [("auto", u"Auto (by the sinks)"), ("back", u"Hood wall"), ("left", u"Left wall"), ("right", u"Right wall"), ("front", u"Front wall")]
SERVICES = [("208Y/120", u"208Y/120 V, 3-phase"), ("120/240", u"120/240 V, 1-phase")]
GRIDS = [("long", u"2x4, 4 ft side along the room's length"), ("across", u"2x4, 4 ft side across the room"),
         ("none", u"None (hard ceiling)")]
GAS_ROUTES = [("ceiling", u"Above the ceiling"), ("floor", u"Under the floor")]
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
        self.room_info = None                 # {"name", "frames": [(fr, W, D, sides)], "ell", "doors", "t_wall", "id"}: a room
        self.in_room, self.room_turn, self.turn_auto = False, 0, True
        self._gen = 0
        self._worker = False
        self._filling = True
        self.last = []                        # what Place made last, for the Numbers
        self._alts = []
        self._want = None
        self.fixed = False
        self._at = None                       # (key, wall, along) of the selected item, right after a move too
        self._plan_gen = -1                   # the settings the plan on screen belongs to
        self._undo = []
        self._off = []                        # equipment unticked in the list: [(key)]
        self._grow = None

        self.plan = PV.PlanCanvas(app.cvPlan, self._plan_clicked, self._move, lambda i: AR.movable(i.key), win=app,
                                  on_mark=self._mark_clicked, on_delete=self._delete_key)
        app.btnMoveLo.Click += lambda s, e: self._move(-1, False)
        app.btnMoveHi.Click += lambda s, e: self._move(1, False)
        app.btnInchLo.Click += lambda s, e: self._move(-1, True)
        app.btnInchHi.Click += lambda s, e: self._move(1, True)
        app.btnTieLo.Click += lambda s, e: self._arrange(AR.tie, -1)
        app.btnTieHi.Click += lambda s, e: self._arrange(AR.tie, 1)
        app.btnUntie.Click += lambda s, e: self._arrange(AR.untie)
        app.btnGrow.Click += self._grow_clicked
        app.btnUndo.Click += self._undo_clicked
        app.btnAuto.Click += self._auto_clicked
        app.btnFit.Click += lambda s, e: self.plan.zoom_fit()
        app.btnFitAll.Click += lambda s, e: self.plan.zoom_fit(True)
        app.btnZoomIn.Click += lambda s, e: self.plan.zoom_by(1.25)
        app.btnZoomOut.Click += lambda s, e: self.plan.zoom_by(0.8)
        app.chkMep.Click += self._mep_shown
        app.chkTop.Click += self._mep_shown
        app.chkMarks.Click += self._mep_shown
        app.btnPlace.Click += self._place
        app.btnPick.Click += self._pick_line
        app.btnPlane.Click += self._plane
        app.cbSelWall.SelectionChanged += self._sel_wall
        app.cbSelKind.SelectionChanged += self._sel_kind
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
            h.TextWrapping, h.TextTrimming = TextWrapping.NoWrap, TextTrimming.CharacterEllipsis
            h.Margin = Thickness(8, 0, 0, 0)
            h.VerticalAlignment = VerticalAlignment.Center
            h.Text = u" "
            head = DockPanel()                          # the step, and beside it what the layout made of it
            head.Children.Add(t)
            head.Children.Add(h)
            for x in (head, cb):
                sp.Children.Add(x)
            self.w.pnlSteps.Children.Add(sp)
            self.steps[st.key] = (st, cb, h)

    def _build_form(self):
        f = self.form = FM.Form(self.w, self.w.pnlForm, self._changed)
        self.side_rows = {}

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

        self.pnlEquip = f.cat("equip", u"Equipment  (untick to leave out, pick another kind to swap)")

        f.cat("room", u"Where and how large")
        self._room_row(f)
        f.check(self_of(self), "fixed", u"Hold the size below (else the smallest room that passes)")
        f.length(cfg, "W", u"Along the hood wall", u"e.g. 22'-0\". Blank: the shortest that works", blank=True)
        f.length(cfg, "D", u"Depth", u"e.g. 12'-0\". Blank: the shallowest that works", blank=True)
        f.info("room")

        f.cat("cook", u"1  Hood and cook line", False)
        f.check(cfg, "hood_on", u"Type I hood, with the appliances that need one")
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
        f.combo(cfg, "splash_mode", u"Cooking, prep, cold storage", SPLASH,
                u"Between the cleaning sinks and these. A room that is too tight for the distance gets splash guards.")
        f.num(cfg, "splash_gap", u"Distance to them (in)", lo=0.0, hi=48.0)
        f.check(cfg, "dry_shelf", u"Drying shelf above the 3-compartment sink")
        f.cat("hand", u"4  Hand sinks", False)
        line("hand_sink")
        f.num(cfg, "handsink_dist", u"Reach from a station (ft)", u"Local rule; 20 to 25 ft is common", k=12.0, lo=60.0)
        f.num(cfg, "splash_trigger", u"Splash guard within (in)", lo=0.0)
        f.check(cfg, "auto_guard", u"Add splash guards where needed")
        f.cat("cold", u"5  Cold storage and ice", False)
        for k in ("reachin_ref1", "reachin_ref2", "reachin_frz1", "reachin_frz2", "ice", "shelving"):
            line(k)

        f.cat("aisle", u"6  Access clearance", False)
        f.num(cfg, "aisle", u"Work aisle (in)", u"36 minimum, 42 one cook, 48 opposed lines", lo=36.0, hi=96.0)
        f.num(cfg, "max_ratio", u"Longest : shortest side, max", lo=1.0, hi=6.0)
        f.length(cfg, "ceiling_h", u"Ceiling height", default=120.0)
        f.length(cfg, "roof_h", u"Roof deck height", u"Blank: 6 ft above the ceiling", blank=True)
        f.cat("door", u"7  The way in", False)
        f.combo(cfg, "door_wall", u"Side", WALLS)
        f.combo(cfg, "door_pos", u"Position", DOOR_POS)
        f.combo(cfg, "door_leaves", u"Leaves", LEAVES)
        f.length(cfg, "door_leaf", u"Leaf width", default=36.0)
        f.combo(cfg, "door_swing", u"Swing", SWINGS)
        f.cat("walls", u"8  Walls  (the hood wall stays)", False)
        for w, lbl in (("left", u"Left side"), ("right", u"Right side"), ("front", u"Front"), ("end", u"L: hood wing end"),
                       ("end2", u"L: side wing end")):
            self.side_rows[w] = f.combo(self_side(self, w), "kind", lbl, SIDES)
        f.cat("bend", u"9  Bend", False)
        f.combo(cfg, "shape", u"Shape", CH.SHAPES)
        f.length(cfg, "wing_back", u"L: hood wing depth", u"Wall to wall. Blank: equipment, aisle, equipment", blank=True)
        f.length(cfg, "wing_side", u"L: side wing width", u"Wall to wall. Blank: equipment, aisle, equipment", blank=True)

        f.cat("fire", u"10  Fire protection", False)
        f.check(cfg, "suppression", u"Hood suppression system (wet chemical)")
        f.info("fire")
        f.check(cfg, "pull_station", u"Manual pull station on the way out")
        f.check(cfg, "fuel_shutoff", u"Fuel and power shutoff with reset")
        f.check(cfg, "k_ext", u"Class K extinguisher")
        f.check(cfg, "horn_strobe", u"Horn / strobe")
        f.check(cfg, "heat_det", u"Heat detector")

        f.cat("power", u"11  Power and lights", False)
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

        f.cat("gas", u"12  Gas, water and drains", False)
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
        f.check(cfg, "insp_chamber", u"Inspection / sampling chamber after it")
        f.num(cfg, "gi_min_gal", u"Interceptor minimum (gal)", lo=0.0, whole=True)
        f.num(cfg, "gi_gal", u"Interceptor size (gal)", u"Blank: from the fixture units", blank=True, whole=True)
        f.compass(cfg, "flow_world")
        f.combo(cfg, "sewer_wall", u"On Auto, the sewer leaves through", SEWERS)

        f.cat("fin", u"13  Finishes and cooling", False)
        f.check(cfg, "ss_finish", u"Stainless wall at the hood, 18\" past each end")
        f.check(cfg, "tile_floor", u"6x6 red quarry tile floor")
        f.check(opt, "ceiling", u"2x4 washable ceiling")
        f.combo(cfg, "ceiling_grid", u"Ceiling grid (lights and diffusers in its tiles)", GRIDS)
        f.check(cfg, "cooling", u"Rooftop cooling unit and its ducts")

        f.cat("model", u"In the model", False)
        f.check(opt, "walls", u"Walls (one that is there is used), reference planes on open sides")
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
        f.row(u"Lay out in", cb, u"The room selected in Revit, or a new one: Pick room or line... (or Place) asks for the line "
                                 u"of its hood wall and the side")
        cb.SelectionChanged += self._room_picked
        self.cbRoom = cb
        FM.fill(cb, [(-1, u"A new room")])
        self.line_base = None                           # the hood wall's line, drawn before Place (placing.Base)

    # -- the equipment list -----------------------------------------------------------------------------
    def _fill_equip(self):
        """A row for every item: in or out, and which kind it is. What was unticked stays in the list."""
        p = self.pnlEquip
        p.Children.Clear()
        hot = [(k, u"{0}{1}".format(short(C.EQUIP[k].Label), u"" if self.cfg.hood_on or C.EQUIP[k].hood != "required" else
                                    u"  (needs the hood)")) for k in C.HOT_KEYS]
        line = [(k, short(C.EQUIP[k].Label)) for k in C.LINE_KEYS]
        seen = {}
        for k in list(L.hot_keys(self.cfg)) + [k for k, n, _w in self.cfg.line for _i in range(n)]:
            self._equip_row(p, k, True, seen.get(k, 0), hot + line)
            seen[k] = seen.get(k, 0) + 1
        for k in self._off:
            self._equip_row(p, k, False, 0, hot + line)
        cb = ComboBox()
        cb.Margin = Thickness(26, 3, 8, 5)
        FM.fill(cb, [("", u"Add equipment...")] + hot + line, "")
        cb.SelectionChanged += self._equip_add
        p.Children.Add(cb)

    def _equip_row(self, p, key, on, nth, pairs):
        d = DockPanel()
        d.Margin = Thickness(8, 1, 8, 1)
        c = CheckBox()
        c.IsChecked, c.Tag = on, key
        c.Click += self._equip_tick
        DockPanel.SetDock(c, Dock.Left)
        cb = ComboBox()
        cb.Margin = Thickness(4, 0, 0, 0)
        FM.fill(cb, pairs, key)
        cb.IsEnabled, cb.Tag = on, (key, nth)
        cb.SelectionChanged += self._equip_swap
        d.Children.Add(c)
        d.Children.Add(cb)
        p.Children.Add(d)

    def _equip_done(self):
        self.show_cfg()
        self.recompute()
        if not AR.active(self.cfg) or self.sc is None:
            return
        r = AR.fits(self.engine_cfg(), self.sc, self._at, not self.in_room)     # the room keeps its size when arranged
        self._say_move(r.text, r.ok, r.grow)

    def _add_one(self, k, d=1):
        if k in C.HOT_KEYS:
            if d > 0 and C.EQUIP[k].hood == "required" and not self.cfg.hood_on:
                self.cfg.hood_on, self.cfg.hot = True, []     # its hood, and not what was under the last one
            self._set_hot(k, max(self.cfg.hot.count(k) + d, 0))
        else:
            CH.set_qty(self.cfg, k, max(CH.qty(self.cfg, k) + d, 0))

    def _equip_tick(self, s, e):
        k = s.Tag
        self._keep()
        if s.IsChecked:
            if k in self._off:
                self._off.remove(k)
            self._add_one(k)
        else:
            self._off.append(k)
            self._add_one(k, -1)
        self._equip_done()

    def _equip_swap(self, s, e):
        o = s.SelectedItem
        if self._filling or o is None or o.Key == s.Tag[0]:
            return
        self._swap(s.Tag[0], o.Key, s.Tag[1], self._at)

    def _swap(self, old, new, nth=0, at=None):
        self._keep()
        if C.EQUIP[new].hood == "required" and new in C.HOT_KEYS and not self.cfg.hood_on:
            self.cfg.hood_on, self.cfg.hot = True, [k for k in self.cfg.hot if C.EQUIP[k].hood != "required"]
        CH.swap(self.cfg, old, new, at, nth)
        self._equip_done()

    def _equip_add(self, s, e):
        o = s.SelectedItem
        if self._filling or o is None or not o.Key:
            return
        self._keep()
        self._add_one(o.Key)
        self._equip_done()

    def _set_hot(self, k, n):
        if n != self.cfg.hot.count(k):
            CH.set_hot(self.cfg, k, n)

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
            if "door_wall" not in d["cfg"]:              # saved before the kitchen was planned by these rules
                self.cfg = L.Config(**dict((k, getattr(self.cfg, k)) for k in ("hot", "aisle") + self.BUILDING))
            CH.tidy(self.cfg)
        for k, v in (d.get("opts") or {}).items():
            if hasattr(self.opts, k) and k not in ("wall_type", "door_type", "panel"):
                setattr(self.opts, k, v)
        self.fixed = bool(d.get("fixed"))
        if self.panels:
            self.opts.panel = self.panels[0][1]

    BUILDING = ("ceiling_h", "roof_h", "service", "sewer_wall", "gas_meter_ft")      # not the kitchen's

    def save_settings(self):
        try:
            c = self.cfg.to_dict()
            if self.in_room:
                c.update(self.NO_ROOM)
                c["arrange"] = None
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
        if use:
            self.plan.frame_room()
        was, self._filling = self._filling, True
        try:
            pairs = [(-1, u"A new room")]
            if info is not None:
                qs = self._turns()
                if len(qs) > 1:
                    pairs.append((AUTO_TURN, u"{0}: hood on the best wall".format(info["name"])))
                for q in qs:
                    pairs.append((q, u"{0}: hood on the {1} wall {2}".format(info["name"], C.fmt_ft_in(info["frames"][q][1]),
                                                                            "ABCD"[q])))
            FM.fill(self.cbRoom, pairs, pairs[1][0] if use and len(pairs) > 1 else -1)
        finally:
            self._filling = was
        if use or self.in_room:
            self._room_picked(None, None)

    def _turns(self):
        """The walls of the room the hood can go on."""
        i = self.room_info
        return [q for q, (_fr, _W, _D, sd) in enumerate(i["frames"]) if sd.get("back", "wall") == "wall" and i["ell"][q] is not False]

    NO_ROOM = {"W": None, "D": None, "wing_back": None, "wing_side": None, "shape": "rect", "sides": {}, "door_wall": "auto",
               "door_pos": "auto", "door_leaf": C.DOOR_LEAF, "door_leaves": 1, "door_swing": "both"}

    def _to_room(self, c, q):
        """Set c to the room, its wall q the hood wall: size, shape, sides, the door that is there."""
        _fr, W, D, sd = self.room_info["frames"][q]
        for k, v in self.NO_ROOM.items():
            setattr(c, k, v)
        c.W, c.D = W, D
        ell = self.room_info["ell"][q]
        if ell:
            c.shape, c.wing_back, c.wing_side = ell
        c.sides = dict((k, v) for k, v in sd.items() if k != "back")
        d = self.room_info["doors"][q]
        if d:
            c.door_wall, c.door_pos, c.door_leaf, c.door_leaves, c.door_swing, c.door_hinge = d
        CH.tidy(c)
        return c

    def _room_picked(self, s, e):
        if self._filling:
            return
        o = self.cbRoom.SelectedItem
        q = o.Key if o is not None else -1
        self.in_room = q >= 0 and self.room_info is not None
        self.cfg.arrange, self._undo = None, []         # another room: arranged anew
        if self.in_room:
            self.turn_auto = q == AUTO_TURN
            self.room_turn = self._turns()[0] if self.turn_auto else q
            self._to_room(self.cfg, self.room_turn)
            self.fixed = True
        else:
            for k, v in self.NO_ROOM.items():
                setattr(self.cfg, k, v)
            self.fixed = False
        self.opts.walls = self.opts.room = not self.in_room
        self.show_cfg()
        self.recompute()

    # -- UI <-> Config --------------------------------------------------------------------------------
    def show_cfg(self):
        was, self._filling = self._filling, True
        try:
            self.form.load()
            for _k, (st, cb, _h) in self.steps.items():
                FM.pick(cb, st.current(self.cfg))
            for k in ("W", "D", "fixed", "shape", "door_wall", "door_pos", "door_leaves", "door_leaf", "door_swing"):
                self.form.ctl[k].IsEnabled = not self.in_room
            ell = L.is_ell(self.cfg)
            for k in ("wing_back", "wing_side"):
                self.form.ctl[k].IsEnabled = ell and not self.in_room
            for w, cb in self.side_rows.items():
                cb.IsEnabled = not self.in_room and (ell or not w.startswith("end"))
            for k in ("door", "walls", "bend"):
                self.steps[k][1].IsEnabled = not self.in_room
            self.form.ctl["sewer_wall"].IsEnabled = self.cfg.flow_world is None
            ex = L.flow_exit(self.engine_cfg()) if self.cfg.flow_world is not None else None
            self.form.ctl["flow_world"].note(
                u"" if self.cfg.flow_world is None else
                u"Draw the hood wall or pick the room to see the wall it leaves through." if ex is None else
                u"Leaves through the {0} wall{1}.{2}".format(
                    {"back": u"hood"}.get(ex.side, ex.side), u", then a {0:g}° bend".format(abs(ex.turn))
                    if ex.turn else u" straight out", (u" " + ex.note()) if ex.note() else u""))
            self._fill_equip()
        finally:
            self._filling = was

    def _changed(self):
        if self._filling:
            return
        shape, size = self.cfg.shape, (self.cfg.W, self.cfg.D)
        self.form.store()
        if self.in_room:
            self._to_room(self.cfg, self.room_turn)
        elif self.cfg.shape != shape:
            new, self.cfg.shape = self.cfg.shape, shape
            CH.set_shape(self.cfg, new)
        elif (self.cfg.W, self.cfg.D) != size and (self.cfg.W or self.cfg.D):
            self.fixed = True                           # typing a size holds it
        CH.tidy(self.cfg)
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
        c.sewer_frame = self._frame_of(self.room_turn)
        return c

    # -- where it stands, the way the waste water goes, the plan as Revit shows it ---------------------------
    def _frame_of(self, q):
        """((Ux, Uy), (Vx, Vy)) of the kitchen in the model when it is known where it goes (a room, a line drawn)."""
        if self.in_room and self.room_info is not None and q is not None and q >= 0:
            fr = self.room_info["frames"][q][0]
            return ((fr.U.X, fr.U.Y), (fr.V.X, fr.V.Y))
        if not self.in_room and self.line_base is not None:
            _o, U, V = self.line_base.frame(1.0)
            return ((U.X, U.Y), (V.X, V.Y))
        return None

    def _pick_line(self, s, e):
        self.app.run_in_revit(self._pick_line_in_revit, self._done, u"Pick the room, or the hood wall's line, in Revit…")

    def _plane(self, s, e):
        self.app.run_in_revit(self._plane_in_revit, self._done, u"Opening Revit's Reference Plane tool…")

    def _plane_in_revit(self):
        if placing.start_reference_plane(HOST_APP.uiapp):
            return (u"Draw the reference plane along the hood wall (Revit's snaps and alignment work), press Esc twice, "
                    u"then Pick room or line... and pick it.")
        return u"Revit cannot open the Reference Plane tool now: open a floor plan and finish the command in progress."

    def _pick_line_in_revit(self):
        """Pick room or line...: a room selected in Revit is laid out in; else the hood wall's line is picked."""
        from commkitchen import reader as RD
        doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
        PV.refresh_view(doc)
        room = RD.selected_room(doc, uidoc)
        if room is not None:
            info = self.app._room_info(doc, room)
            if info is not None:
                self.app.dispatch(lambda: self.set_room(info, True))
                return u"Laid out in {0}: check the plan, then Place.".format(info["name"])
        if getattr(uidoc.ActiveView, "GenLevel", None) is None:
            return u"Open a floor plan first: the hood wall's line is picked in one."
        try:
            b = placing.pick_base(HOST_APP.uidoc, u"kitchen", u"hood wall")
        except OperationCanceledException:
            return u"Nothing drawn."
        self.line_base = b

        def go():
            self.plan.frame_room()
            if self.in_room:
                FM.pick(self.cbRoom, -1)                # a new room, along this line
            self.recompute()
        self.app.dispatch(go)
        return u"Along that line: check the plan, then Place."

    def view_changed(self):
        """Another view, or one turned differently: the compass keeps the model direction, the plan turns."""
        self.show_cfg()
        if self.sc is not None:
            self._turn_plan()
            self.plan.draw()

    def _turn_plan(self):
        fr = self._frame_of(self.room_turn)
        self.plan.turn(PV.turn_of(*fr) if fr else None,
                       u"As in the Revit view" if fr else u"As planned, hood wall at the {0}: pick the room or draw the hood "
                                                          u"wall to see it as in Revit".format(S.screen_side("back")))

    def wall_t(self):
        """Thickness (in) of the walls it will stand in: the pipes shown are the ones built."""
        if self.in_room:
            return self.room_info["t_wall"]
        return self._wall_w.get(self.opts.wall_type or self._def_wall) if self.opts.walls else None

    # -- engine, off the UI thread --------------------------------------------------------------------
    def recompute(self):
        self._gen += 1
        c = self.engine_cfg()
        turns = [(self.room_turn, c)]
        if self.in_room and self.turn_auto and not AR.active(c):
            turns = [(q, self._to_room(L.Config.from_dict(c.to_dict()), q)) for q in self._turns()]
        for q, tc in turns:
            tc.sewer_frame = self._frame_of(q)
        self._want = (self._gen, turns, self.in_room, self.wall_t())
        self.ready = False
        self.w.btnPlace.IsEnabled = False
        self.app.say(u"Laying out…")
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
                    self.app.say(traceback.format_exc(), SV.FAIL)
        self.w.Dispatcher.BeginInvoke(Action(go))

    def _work(self):
        while not self.app._closing:
            gen, turns, in_room, t_wall = self._want
            try:
                self._stages(gen, turns, in_room, t_wall)
            except Exception:
                self._post(gen, self._failed, traceback.format_exc())
            if gen == self._gen:
                self._worker = False
                if gen == self._gen:
                    return
                self._worker = True                      # asked for again just now

    def _stages(self, gen, turns, in_room, t_wall):
        best = None
        for q, cfg in turns:                             # the wall of the room that takes it best
            cfg._stop = lambda: gen != self._gen or self.app._closing
            sc, info = L.plan(cfg)
            rank = (len(sc.failures), L.by_hood(sc.cfg, sc.W, sc.D), -sc.W)
            if best is None or rank < best[0]:
                best = (rank, q, cfg, sc, info)
        _r, q, cfg, sc, info = best
        sc.t_wall = t_wall
        self._post(gen, self._show_plan, sc, info, q)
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
        for key, c in CH.layouts(cfg, in_room):
            if gen != self._gen:
                return
            s2, i2 = L.plan(c)
            alts.append((key, c, s2.W, s2.D, bool(i2.get("ok")) and not s2.failures, [t for _k, t in s2.failures]))
        self._post(gen, self._show_alts, alts)
        if in_room:
            c = L.Config.from_dict(cfg.to_dict())
            for k, v in self.NO_ROOM.items():
                setattr(c, k, v)
            c.arrange = None
            s2, i2 = L.plan(c)
            if i2.get("ok"):
                self._post(gen, self._say_room, sc, s2)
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
        self.w.txtChecks.Text = err.strip().splitlines()[-1]     # the whole of it in the tooltip: the plan keeps its room
        self.w.txtChecks.ToolTip = err
        self.app.say(u"Change a setting and it tries again.", SV.FAIL)

    def _size_text(self, sc):
        return u"{0} x {1}  ·  {2:.0f} sf  ·  {3} hood".format(
            C.fmt_ft_in(sc.W), C.fmt_ft_in(sc.D), sc.area_sf(),
            C.fmt_ft_in(sc.hood.w) if sc.hood is not None else u"no")

    def _say_room(self, sc, least):
        have, need = sc.area_sf(), least.area_sf()
        self.form.say("room", u"This room: {0:.0f} sf. The smallest rectangle for this equipment: {1} x {2}, {3:.0f} sf{4}".format(
            have, C.fmt_ft_in(least.W), C.fmt_ft_in(least.D), need, u"." if have >= need else
            u" - leave something out, or make the room larger."))

    def _show_plan(self, sc, info, turn=0):
        if self.in_room and turn != self.room_turn:      # the hood wall it chose
            self.room_turn = turn
            self._to_room(self.cfg, turn)
            self.show_cfg()
        self.sc, self.info, self.checks = sc, info, []
        self.w.txtHeadline.Text = self._size_text(sc) + (u"  ·  arranged by you" if AR.active(sc.cfg) else u"")
        self.w.txtChecks.Text = u"Routing pipes and ducts, checking…"
        self.w.txtChecks.ToolTip = None
        self.w.txtChecks.SetResourceReference(TextBlock.ForegroundProperty, "KitTextLight")
        self.plan.show_mep = False
        self._plan_gen = self._gen
        self._turn_plan()
        self.selected = self._again()
        self.plan.show(sc, [], self.selected)
        self.w.pnlFix.Visibility = Visibility.Collapsed
        for k, (_st, _cb, h) in self.steps.items():
            h.Text = u" "

    def _again(self):
        """The item of the new plan that was selected in the old one, where it was moved to."""
        if self._at is None:
            return None
        key, wall, along = self._at
        same = [i for i in self.sc.insts if i.key == key]
        return min(same, key=lambda i: abs(i.along - along) + (0 if i.wall == wall else 1e4)) if same else None

    def _select(self, inst):
        self.selected = inst
        self._at = None if inst is None else (inst.key, inst.wall, inst.along)
        self._say_move(u"")

    def _show_checks(self, sc, checks, text, hints):
        w = self.w
        self.checks, self.ready = checks, True
        f = len([c for c in checks if SV.of(c) == SV.FAIL])
        w.txtChecks.Text = UC.fill(self.app, w.pnlChecks, checks, on_pick=self._check_clicked)
        w.txtChecks.Foreground = self.app.headline_brush(checks)
        why = self.info.get("why", {})
        notes = [u"{0}: 2\" less and {1}".format(lbl, why[k]) for k, lbl in
                 (("W", u"Length"), ("D", u"Depth")) if why.get(k)]
        if AR.active(self.cfg):
            self.form.say("room", u"\n".join([u"Arranged by you: the room stays this size. Type another one to change it, or "
                                             u"click Arrange for me above the plan."] + list(sc.notes)))
        else:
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
        self.app.fill_circuits(w.lbCircuits, sc)
        self.calcs = text
        self.show_numbers()
        self.plan.show_mep = bool(w.chkMep.IsChecked)
        self.plan.show(sc, checks, self.selected)
        self.show_selected()
        w.btnPlace.IsEnabled = not self.app.busy
        self.app.say(u"Click an item in the plan for its settings. Wheel zooms, right-drag pans. Comparing layouts…")
        if not f:
            w.pnlFix.Visibility = Visibility.Collapsed
        else:
            self._show_fixes([c for c in checks if c.severity == "fail"], [])

    def _chip(self, panel, text, tip, on, click, tag):
        b = Button()
        b.Content, b.ToolTip, b.Tag = text, tip, tag
        b.Style = self.w.FindResource("Chip")
        if on:                                          # the layout in use
            b.SetResourceReference(Button.BorderBrushProperty, "KitPrimary")
            b.BorderThickness = Thickness(2)
            b.FontWeight = FontWeights.SemiBold
        b.Click += click
        panel.Children.Add(b)

    def _show_alts(self, alts):
        p = self.w.pnlThemes
        p.Children.Clear()
        ok = [a for a in alts if a[4]]
        sf = lambda a: L.area(a[1], a[2], a[3]) / 144.0
        least = min([sf(a) for a in ok]) if ok else None
        held = self.fixed or self.in_room
        for key, c, W, D, fits, why in sorted(alts, key=lambda a: (not a[4], sf(a))):
            t = u"{0}, hood {1}".format(CH.SHAPE_SHORT[key[0]], key[1])
            if not held and fits:
                t += u"  ·  {0:.0f} sf".format(L.area(c, W, D) / 144.0)
                if L.area(c, W, D) / 144.0 == least:
                    t += u", smallest"
            if not fits:
                t += u"  ✗"
            tip = u"{0} x {1}\n{2}".format(C.fmt_ft_in(W), C.fmt_ft_in(D), u"Everything fits" if fits else
                                           u"Does not fit: " + u"; ".join(why[:3]))
            self._chip(p, t, tip, key == (self.cfg.shape, self.cfg.hood_pos) and not AR.active(self.cfg),
                       self._alt_clicked, (key, c))
        self.app.say(u"Click an item, then its arrows (or the arrow keys) to change places; Shift moves 1\". "
                     u"Delete takes it out, Esc lets it go. Wheel zooms, right-drag pans.")

    def _take(self, c):
        """Use a Config the engine made (a layout chip, a fix, a preset)."""
        self._keep()
        c = L.Config.from_dict(json.loads(json.dumps(c.to_dict())))
        if not self.in_room and not self.fixed:
            c.W, c.D = self.cfg.W, self.cfg.D
        self.cfg = c
        self.show_cfg()
        self.recompute()

    def _alt_clicked(self, s, e):
        self.plan.frame_room()
        self._take(s.Tag[1])

    def _show_fixes(self, bad, fixes, done=False):
        w = self.w
        w.pnlFix.Visibility = Visibility.Visible
        w.txtFixHead.Text = u"How to pass  ({0} to fix)".format(len(bad))
        sp = w.spFixes
        sp.Children.Clear()
        for c in bad[:3]:
            sp.Children.Add(self.app.line(SV.mark(SV.FAIL) + u" " + c.text, SV.FAIL))
        if not fixes:
            sp.Children.Add(self.app.line(u"No single change makes it pass: free the size, pick another layout above, "
                                          u"or leave something out." if done else u"Trying changes…", grey=True))
            return
        sp.Children.Add(self.app.line(u"Tested fixes (click to apply):", bold=True))
        for label, c, W, D, left in fixes:
            b = Button()
            b.HorizontalContentAlignment = HorizontalAlignment.Left
            b.Margin = Thickness(0, 2, 0, 0)
            b.Content = self.app.line(u"{0}  ·  {1} x {2}, {3}".format(
                label, C.fmt_ft_in(W), C.fmt_ft_in(D), u"passes" if not left else u"{0} still to fix".format(len(left))),
                SV.OK if not left else SV.WARN)
            b.Tag = c
            b.Click += self._fix_clicked
            sp.Children.Add(b)

    def _fix_clicked(self, s, e):
        c = s.Tag
        if self.in_room and (c.W, c.D) != (self.cfg.W, self.cfg.D):
            self.in_room = False
            for k, v in self.NO_ROOM.items():
                setattr(c, k, v)
            self.opts.walls = self.opts.room = True
            was, self._filling = self._filling, True
            FM.pick(self.cbRoom, -1)
            self._filling = was
        self.fixed = bool(c.W or c.D)
        self.plan.frame_room()
        self._take(c)

    def _build_presets(self):
        for name, tip, kw in CH.PRESETS:
            self._chip(self.w.pnlPresets, name, tip, False, self._preset, kw)

    def _preset(self, s, e):
        c = L.Config(**json.loads(json.dumps(s.Tag)))
        c.line = [tuple(x) for x in c.line]
        if self.in_room:
            self._to_room(c, self.room_turn)
        for k in self.BUILDING:
            setattr(c, k, getattr(self.cfg, k))
        self._keep()
        if not self.in_room:
            self.fixed = False
        self.cfg = c
        self.plan.frame_room()
        self.show_cfg()
        self.recompute()

    # -- plan and selection ---------------------------------------------------------------------------
    def _mep_shown(self, s, e):
        self.plan.show_mep = bool(self.w.chkMep.IsChecked) and self.ready
        self.plan.show_top = bool(self.w.chkTop.IsChecked)
        self.plan.marks = bool(self.w.chkMarks.IsChecked)
        self.plan.draw()

    def _plan_clicked(self, inst):
        self._select(inst)
        self.plan.select(inst)
        self.show_selected()

    def _delete_key(self):
        """Delete on the plan: Take out, where the toolbar offers it."""
        if self.w.btnSelLess.IsEnabled:
            self._sel_count(-1)
        else:
            self.app.say(u"The rules place this item, so it cannot be taken out here.", SV.WARN)

    def _check_clicked(self, c):
        """A check's line in the Checks list: its first item is selected in the plan (nothing is placed yet)."""
        if self.sc is None:
            return
        self._select(next((i for k in c.keys for i in self.sc.insts if i.key == k), None))
        self.plan.select(self.selected)
        self.show_selected()
        self.app.say(c.text, SV.of(c))

    def _mark_clicked(self, inst, c):
        """A marker on the plan: its item is selected, and the status bar says what is wrong."""
        self._plan_clicked(inst)
        self.app.say(c.text, SV.of(c))

    def show_selected(self):
        w, it = self.w, self.selected
        self.app.describe(it, self.sc, self.checks, w.txtSelName, w.txtSelKind, w.pnlSelChecks, self._check_clicked)
        w.txtBarName.Text = (it.label or it.eq.Label) if it is not None else u"Click an item in the plan to move or change it"
        was, self._filling = self._filling, True
        try:
            on_line = it is not None and it.key in C.LINE_KEYS
            hot = it is not None and it.key in C.HOT_KEYS
            w.pnlSelWall.Visibility = Visibility.Visible if on_line else Visibility.Collapsed
            w.btnSelMore.Visibility = Visibility.Visible if on_line or hot else Visibility.Collapsed
            w.btnSelLess.IsEnabled = w.cbSelKind.IsEnabled = on_line or hot
            if not (on_line or hot):
                w.cbSelKind.Items.Clear()
            else:
                FM.fill(w.cbSelKind, [(k, short(C.EQUIP[k].Label)) for k in (C.HOT_KEYS if hot else C.LINE_KEYS)], it.key)
            if on_line:
                kinds = ("counter", "wall", "part") if it.key in L.COUNTER_KEYS else ("wall", "part")
                names = L.wall_names(self.cfg)
                FM.fill(w.cbSelWall, [x for x in WALLS if x[0] == it.wall or (x[0] in names and self.cfg.side(x[0]) in kinds)],
                        it.wall + "")
            self._show_move(it)
            plug = it is not None and it.key in CH.PLUGGABLE
            w.chkSelHard.Visibility = Visibility.Visible if plug else Visibility.Collapsed
            w.chkSelHard.IsChecked = plug and it.key in (self.cfg.hardwired or [])
        finally:
            self._filling = was

    def _sel_kind(self, s, e):
        o, it = self.w.cbSelKind.SelectedItem, self.selected
        if self._filling or it is None or o is None or o.Key == it.key:
            return
        nth = len([i for i in self.sc.insts if i.key == it.key and i.along < it.along - 0.1])
        at, self._at = self._at, (o.Key, it.wall, it.along)
        self._swap(it.key, o.Key, nth, at)

    def _sel_wall(self, s, e):
        o = self.w.cbSelWall.SelectedItem
        if self._filling or self.selected is None or o is None:
            return
        self._arrange(AR.to_wall, o.Key, not self.in_room)

    # -- arranging by hand ------------------------------------------------------------------------------
    def _show_move(self, it):
        w = self.w
        on = it is not None and AR.movable(it.key)
        w.pnlMove.Visibility = Visibility.Visible if on else Visibility.Collapsed
        for b in (w.btnMoveLo, w.btnMoveHi, w.btnInchLo, w.btnInchHi):
            b.IsEnabled = on
        w.btnUndo.IsEnabled = bool(self._undo)
        w.btnAuto.IsEnabled = AR.active(self.cfg)
        if not on:
            self.plan.mates([])
            return
        lo, hi = AR.words(it.wall)
        a, b = (u"\u25C0", u"\u25B6") if lo == u"left" else (u"\u25BC", u"\u25B2")
        w.btnMoveLo.Content, w.btnMoveHi.Content = a, b
        w.btnInchLo.Content, w.btnInchHi.Content = u"{0} 1\"".format(a), u"1\" {0}".format(b)
        if self._plan_gen != self._gen and not AR.active(self.cfg):
            return
        na, nb, tied = AR.neighbours(self.cfg, self.sc, self._at)
        for btn, n, t in ((w.btnTieLo, na, a + u" {0}"), (w.btnTieHi, nb, u"{0} " + b)):
            btn.Visibility = Visibility.Visible if n else Visibility.Collapsed
            btn.Content = t.format(n if n is None or len(n) < 34 else n[:32] + u"\u2026")
        w.btnUntie.Visibility = Visibility.Visible if tied else Visibility.Collapsed
        w.btnUntie.ToolTip = u"Now moving as one: " + u", ".join([i.name for i in tied])
        self.plan.mates([p for i in tied for p, _o in i.parts])

    def _say_move(self, text, ok=True, grow=None):
        w = self.w
        w.txtMove.Text = text
        w.txtMove.ToolTip = text or None
        w.txtMove.Visibility = Visibility.Visible if text else Visibility.Collapsed
        w.txtMove.Foreground = UT.sev_brush(SV.OK if ok else SV.FAIL, UT.is_dark(self.app))
        self._grow = grow
        w.btnGrow.Visibility = Visibility.Visible if grow else Visibility.Collapsed
        w.btnGrow.Content = grow[0] if grow else u""
        if text and not ok:
            self.app.say(text, SV.FAIL)                 # the whole reason: the toolbar has one line

    KEPT = ("arrange", "hot", "line", "W", "D", "shape", "hood_pos", "hood_on", "sides", "door_wall", "door_pos",
            "door_leaves", "wing_back", "wing_side")

    def _keep(self):
        """Remember how it stands, for Undo."""
        d = self.cfg.to_dict()
        self._undo.append((json.dumps(dict((k, d[k]) for k in self.KEPT)), self.fixed, self._at))
        del self._undo[:-60]

    def _move(self, d, inch):
        self._arrange(AR.nudge if inch else AR.move, d, not self.in_room)

    def _arrange(self, fn, *a):
        """One change to the arrangement, checked before it is taken."""
        if self._at is None or self.sc is None or (self._plan_gen != self._gen and not AR.active(self.cfg)):
            return                                      # the plan on screen is of other settings
        r = fn(self.engine_cfg(), self.sc, self._at, *a)
        if r.ok:
            self._moved(r.cfg, r.sel)
        self._say_move(r.text, r.ok, r.grow)
        self.show_selected()

    def _moved(self, cfg, sel):
        self._keep()
        c = L.Config.from_dict(json.loads(json.dumps(cfg.to_dict())))
        if not self.fixed and not self.in_room:
            c.W, c.D = self.cfg.W, self.cfg.D           # what is typed but not held stays typed
        self.cfg, self._at = c, sel
        self.show_cfg()
        self.recompute()

    def _grow_clicked(self, s, e):
        if self._grow is None:
            return
        _t, cfg, sel = self._grow
        self._moved(cfg, sel)
        self._say_move(u"Done, in a larger room.")
        self.show_selected()

    def _undo_clicked(self, s, e):
        if not self._undo:
            return
        d, self.fixed, self._at = self._undo.pop()
        for k, v in json.loads(d).items():
            setattr(self.cfg, k, [tuple(x) for x in v] if k == "line" else v)
        self._say_move(u"")
        self.show_cfg()
        self.recompute()

    def _auto_clicked(self, s, e):
        self._keep()
        self.cfg.arrange = None
        self.cfg.hot = CH.cook_order(self.cfg.hot)
        self._say_move(u"")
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
        self._keep()
        if it.key in C.HOT_KEYS:
            self._set_hot(it.key, max(self.cfg.hot.count(it.key) + d, 0))
        else:
            if d < 0 and AR.active(self.cfg):           # this one, not just one of its kind
                c = AR.drop(self.engine_cfg(), self._at)
                self.cfg.arrange = c.arrange
            CH.set_qty(self.cfg, it.key, max(CH.qty(self.cfg, it.key) + d, 0))
        self.show_cfg()
        self.recompute()

    # -- place (Revit API context) ----------------------------------------------------------------------
    def _place(self, s, e):
        if self.sc is None or not self.ready or self.app.busy:
            return
        self.app.run_in_revit(self._place_in_revit, self._done, u"Working in Revit…")

    def _done(self, status, err=None):
        """A job in Revit ended (window thread, ui.window.Bridge): said in the status bar, not in a dialog."""
        self.app.restore_buttons()
        if err:
            self.app.say(u"It failed, and nothing was changed: {0}".format(err), SV.FAIL)
        elif status:
            self.app.say(status)

    def show_numbers(self):
        """The Numbers tab: the calculations, and what Place made last."""
        self.w.txtCalcs.Text = getattr(self, "calcs", u"") + (
            u"\n\nPlaced last\n" + u"\n\n".join(self.last) if self.last else u"")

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
        bad = [c for c in checks if SV.of(c) == SV.FAIL]
        if bad and not forms.alert(u"{0} to fix:\n\n{1}\n\nPlace it anyway?".format(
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
                return u"Not placed: open a floor plan."
            try:
                b = self.line_base or placing.pick_base(uidoc, u"kitchen", u"hood wall")
            except OperationCanceledException:
                return u"Placing cancelled."
            if self.line_base is None and self.cfg.flow_world is not None:
                # the sewer's wall follows the way the waste water goes, and that is known only now: plan again first
                self.line_base = b
                self.app.dispatch(self.recompute)
                return u"The plan now has the sewer going the way you set: check it, then Place."
            origin, U, V = b.frame(sc.W * B.IN)
            self.line_base = None                       # used: the next one asks again
        mp = None
        if opts.duct:
            from commkitchen import mep as M
            mp = M.get(sc)
        fams, failed = ensure(doc, self.resources_dir, B.needed_families(sc, mp))
        res = B.build(doc, sc, origin, U, V, level, opts, fams)
        head = u"Commercial kitchen {0} placed: {1} items.".format(self._size_text(sc), res["placed"])
        more = summary(res, failed)
        self.last = [head] + more                       # in the Numbers tab, under "Placed last"
        self.app.dispatch(self.show_numbers)
        room = res.get("room") or opts.in_room
        if room is not None:
            self.app.selected_id = None
            self.app.load(room)
        return head + u" Change it in Revit, then Check > Update. The Numbers tab has what was made" + (
            u", and what was not." if failed or res["missing"] or res["notes"] else u".")


def ensure(doc, resources_dir, names):
    with forms.ProgressBar(title=u"Kitchen families ({value} of {max_value})") as pb:
        def prog(i, n, name):
            pb.update_progress(i + 1, n)
        fams, how = F.ensure_families(doc, HOST_APP.app, resources_dir, names, prog)
    from commkitchen import prepare as PF
    notes = []
    PF.resolve(doc, resources_dir, fams, notes)           # your prepared families, where you have them
    return fams, [u"{0}: {1}".format(k, v) for k, v in how.items() if v.startswith("failed")] + notes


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
