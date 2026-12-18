# -*- coding: utf-8 -*-
"""The Create tab of the ADA Restroom window: a staged, rules-based layout for a new single-user
restroom (or a placed one being edited), drawn with the same plan as the Check tab, and placed / updated in
the model from Revit's API context. (Revit / IronPython.)"""

import math
import traceback

import clr
clr.AddReference("System")
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System import Action, TimeSpan
from System.Threading import Thread, ThreadStart
from System.Windows import Thickness
from System.Windows import FontWeights, GridLength, TextWrapping, VerticalAlignment, Visibility
from System.Windows.Controls import Button, CheckBox, ColumnDefinition, ComboBox, Grid, RadioButton, StackPanel, \
    TextBlock, TextBox, ToolTipService, WrapPanel
from System.Windows.Threading import DispatcherTimer

from Autodesk.Revit.DB import (
    BuiltInCategory,
    FamilySymbol,
    FilteredElementCollector,
    Level,
    Wall,
    WallKind,
    WallType,
    XYZ,
)
from Autodesk.Revit.Exceptions import OperationCanceledException
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType

from pyrevit import forms, script, HOST_APP

from adarestroom import catalog as C
from adarestroom import layout as L
from adarestroom import plumbing as P
from adarestroom import builder as B
from adarestroom import families as F
from adarestroom import edit as E
from adarestroom import editmath as EM
from adarestroom import dwv as DWV
from adarestroom import modelscene as MS
from adarestroom import planview as PV
from adarestroom import roomscene as RS
from adarestroom import rules as R
from adarestroom import prepare as PF
from adarestroom import sprites as SP
from adarestroom import arrange as AR
from adarestroom import fixturecount as FC
from adarestroom import roughmath as RMT
from adarestroom import settings as SET
from adarestroom import standards as ST
from adarestroom import multistall as MS_
from adarestroom import multitab as MT
from adarestroom import systems as SYS
from adarestroom import hvac as HVAC
from adarestroom import elec as ELEC
from adarestroom import systemaudit as SA
from odishared import placing
from odishared import roomoutline as RO
from odishared import roomwalls as RW
from odishared import compass as CP
from odishared import flow as FL
from odishared.ui import checks as UC
from odishared.ui import form as UF
from odishared.ui import severity as SV
from odishared.ui import theme as UT

import copy

import System

NL = "\n"
ACC_CHOICES = [
    ("grab_vert", "Vertical grab bar (A117.1)", False),
    ("napkin", "Sanitary napkin disposal", None),
    ("seat_cover", "Seat cover dispenser", False),
    ("mirror", "Mirror", True),
    ("soap", "Soap dispenser", True),
    ("towel", "Paper towel dispenser", True),
    ("dryer", "Hand dryer", False),
    ("hook", "Coat hook", True),
    ("baby", "Baby changing station", False),
    ("switch", "Occupancy sensor wall switch", True),
    ("occ_ceiling", "Ceiling occupancy sensor", False),
    ("gfci", "GFCI receptacle", True),
    ("sign", "ADA room sign (exterior)", True),
    ("strobe", "Fire alarm visual strobe", False),
    ("emergency", "Emergency light (battery unit)", False),
    ("supply", "Supply air grille (ceiling)", False),
]
WC_CL_OPTS = [C.Option("18", u'18" (max transfer space)', value=18.0),
              C.Option("17", u'17"', value=17.0),
              C.Option("16", u'16"', value=16.0)]


def get_level(doc):
    v = doc.ActiveView
    if v is not None and getattr(v, "GenLevel", None) is not None:
        return v.GenLevel
    levels = sorted(FilteredElementCollector(doc).OfClass(Level), key=lambda l: l.Elevation)
    return levels[0] if levels else None


def symbol_options(doc, bic, prefer=()):
    opts = []
    for s in FilteredElementCollector(doc).OfCategory(bic).OfClass(FamilySymbol):
        opts.append(C.Option(str(B.eid_val(s.Id)), u"{0} : {1}".format(s.FamilyName, B.elem_name(s)), symbol=s))
    opts.sort(key=lambda o: o.Label)
    for kw in prefer:
        for i, o in enumerate(opts):
            if kw in o.Label.lower():
                opts.insert(0, opts.pop(i))
                return opts
    return opts


def wall_type_options(doc):
    opts = []
    for wt in FilteredElementCollector(doc).OfClass(WallType):
        if wt.Kind == WallKind.Basic and not B.elem_name(wt).startswith("ODI - RR Finish"):
            opts.append(C.Option(str(B.eid_val(wt.Id)), u"{0} ({1})".format(B.elem_name(wt), C.fmt_ft_in(wt.Width * 12.0)),
                                 wall_type=wt))
    opts.sort(key=lambda o: o.Label)
    for i, o in enumerate(opts):
        if "interior" in o.Label.lower() and ("4 7/8" in o.Label or "partition" in o.Label.lower()):
            opts.insert(0, opts.pop(i))
            break
    return opts


def _f(text, default):
    try:
        return float(str(text).strip())
    except Exception:
        return default


def _default_pipe_index(items, kind):
    """Return default dropdown index (> 0) for 'dwv' or 'water' pipe types when none is saved/loaded."""
    if len(items) <= 1:
        return 0
    if kind == "dwv":
        return 1
    best_idx, best_score = 1, None
    for i in range(1, len(items)):
        o = items[i]
        up = u"{0}".format(o.Label if hasattr(o, "Label") else o).upper()
        score = 0
        if any(k in up for k in ("COPPER", "PEX", "AQUAPEX")):
            score += 20
        if any(k in up for k in ("DOMESTIC", "WATER", "STANDARD")):
            score += 10
        if any(k in up for k in ("DWV", "SANITARY", "VENT", "CAST IRON", "STORM")):
            score -= 30
        if best_score is None or score > best_score:
            best_idx, best_score = i, score
    return best_idx


# ---------------------------------------------------------------------------
# Window
# ---------------------------------------------------------------------------
WALL_ACC = ("napkin", "seat_cover", "mirror", "soap", "towel", "dryer", "hook", "baby", "switch", "gfci", "strobe",
            "emergency")             # wall items that can be set to "drop if no room"
DROP_OPTS = [C.Option("grow", u"Grow room"), C.Option("drop", u"Drop")]
PV_KINDS = {SP.FIXTURE: u"Plumbing fixture", SP.ACCESSORY: u"Accessory", SP.BAR: u"Grab bar",
            SP.EXTERIOR: u"Outside the room", SP.CEILING: u"Ceiling device", SP.FLOOR: u"Floor"}


LENGTH_KEYS = ("tbCorridorW", "tbHingeOff", "tbAlong", "tbDeep", "tbOffAlong", "tbOffDepth")   # feet-inches (Revit's input)
LENGTH_MAX = {"tbAlong": 360.0, "tbDeep": 360.0, "tbHingeOff": C.HINGE_OFF_MAX}   # a held size past 30' is a typo (120 = 120 ft)
LENGTH_MIN = {"tbHingeOff": C.HINGE_OFF_MIN}
BARE_INCHES = ("tbHingeOff",)        # a bare number typed here is inches, not feet
LENGTH_DEFAULTS = {"tbCorridorW": 60.0, "tbHingeOff": C.HINGE_RETURN, "tbAlong": 84.0, "tbDeep": 78.0, "tbOffAlong": 0.0, "tbOffDepth": 0.0}

# Items the user can move to another wall / offset (the engine places them from a pin). The WC, its grab
# bars and the toilet paper are fixed by ADA 604 to the WC corner; the sign sits outside by the latch.
PINNABLE = AR.MOVABLE
CEILING_ACC = ("occ_ceiling", "supply")
VWALL_LABELS = [("back", u"Back wall (facing the door)"), ("left", u"Left wall"), ("right", u"Right wall"),
                ("door", u"Door wall (inside face)")]
VWALL_NAME = dict(VWALL_LABELS)
# Placement steps, in the order things are placed (seen from the corridor). "auto" = the smallest room.
STEP_DOOR = [("auto", u"Auto"), ("left", u"Left end of the wall"), ("right", u"Right end of the wall")]
STEP_WC = [("auto", u"Auto"), ("facing", u"Facing the door"), ("side", u"On a side wall"),
           ("door", u"On the door wall")]
_STEP_WALLS = [("back", u"Facing the door"), ("left", u"Left wall"), ("right", u"Right wall"), ("door", u"Door wall")]
STEP_LAV = [("auto", u"Auto"), ("beside", u"On the WC's wall")] + _STEP_WALLS
STEP_URINAL = [("none", u"None"), ("auto", u"Auto")] + _STEP_WALLS
STEP_COMBOS = (("cbStepDoor", STEP_DOOR, "door"), ("cbStepWc", STEP_WC, "wc"), ("cbStepLav", STEP_LAV, "lav"),
               ("cbStepUrinal", STEP_URINAL, "urinal"))
BASIC_ACC = ("mirror", "soap", "towel", "switch", "sign", "gfci", "hook")


def build_settings(win, panel):
    """The settings column from settings.SPEC with odishared.ui.form: category bars and label | value rows. Returns
    {control name: control}; createtab reads and writes them by these names, as it did the XAML's."""
    form = UF.Form(win, panel, lambda: None)            # the tab wires every control itself (_wire)
    ctl = {}

    def text(t, hint=True):
        tb = TextBlock()
        tb.Text = t
        tb.TextWrapping = TextWrapping.Wrap
        if hint:
            tb.Style = win.FindResource("Hint")
        return tb

    def check(name, label, default, tip):
        cb = CheckBox()
        cb.Content = text(label, False)
        cb.IsChecked = bool(default)
        if tip:
            cb.ToolTip = tip
        ctl[name] = cb
        return cb

    def add(r):
        k = r[0]
        if k == "combo":
            cb = ComboBox()
            cb.DisplayMemberPath = "Label"
            ctl[r[1]] = form.row(r[2], cb, r[3])
        elif k == "text":
            tb = TextBox()
            tb.Text = r[3]
            ctl[r[1]] = form.row(r[2], tb, r[4])
        elif k == "check":
            form._border(check(r[1], r[2], r[3], r[4]))
        elif k == "radio":
            wp = WrapPanel()
            for n, t, d, tip in r[2]:
                rb = RadioButton()
                rb.GroupName = r[2][0][0]
                rb.Content = t
                rb.IsChecked = bool(d)
                if tip:
                    rb.ToolTip = tip
                ctl[n] = rb
                wp.Children.Add(rb)
            if r[3]:
                sp = StackPanel()
                sp.Children.Add(wp)
                note = text(u"")
                ctl[r[3]] = note
                sp.Children.Add(note)
                form.row(r[1], sp)
            else:
                form.row(r[1], wp)
        elif k == "info":
            ctl[r[1]] = form.info(r[1], r[2])
        elif k == "hint":
            form._border(text(r[1]))
        elif k == "panel":
            sp = StackPanel()
            sp.Margin = Thickness(8, 2, 6, 2)
            ctl[r[1]] = sp
            form.body.Children.Add(sp)
        elif k == "group":
            sp = StackPanel()
            ctl[r[1]] = sp
            outer, form.body = form.body, sp
            try:
                for x in r[2]:
                    add(x)
            finally:
                form.body = outer
            outer.Children.Add(sp)

    for key, title, open_, rows in SET.SPEC:
        form.cat(key, title, open_)
        for r in rows:
            add(r)
    return ctl, dict(form.cats)


class CreateTab(MT.MultiMixin):
    """Drives the Create tab of the ADA Restroom window (`app`, a RestroomApp). The controls live in the
    app's XAML; this class fills them, recomputes the layout off the UI thread, draws it and places it."""

    def __init__(self, app, doc, resources_dir):
        self.app = app
        self.w = app
        self.doc = doc
        self.resources_dir = resources_dir
        self.cfg_store = script.get_config("ada_restroom")
        try:
            self.store = dict(getattr(self.cfg_store, "last", {}) or {})
        except Exception:
            self.store = {}
        self.edit = None                    # E.Info when editing a placed restroom
        self._door_at = None                # see _as_built
        self.is_turned = False              # its WC goes to another corner: edit, reading and review in the new frame
        self.edit_in_row = False            # editing: the room has a neighbour sharing a side wall
        self.edit_alike = 1                 # editing: how many restrooms were built alike
        self.edit_problems = []
        self.reading = None                 # modelscene.read(): what stands in the placed room (edit)
        self.review = None                  # modelscene.review() of it
        self.level = get_level(doc)
        self.layout = None
        self.best = None
        self.calc = None
        self.res = None
        self.alts = []
        self._try_off = ()                  # hinge side offsets 'Arrange for me' also tries
        self.pick = None
        self.sel_key = None                 # item key / "door" / "wall:<canonical wall>" selected in the plan
        # key -> {vwall, off, w, d, z0, z1}: items the user placed. soft: gives way to the one placed last. auto: not
        # placed by the user, held where it stood when something else was moved
        self.user_pins = {}
        self.wc_at = None                   # the corner the user moved the WC to (arrange.WC_SPOTS)
        self._walk = None                   # (item, arrow, way round the room) of the last move: on round the corner
        self._move_note = None              # what the last move was, said when its layout is there
        self.sundo, self._now = [], None    # single-user: earlier arrangements, newest last, and the one shown
        self.ghosts = []                    # sprite insts of the items left out (drawn grey)
        self.audit_decisions = None         # {discipline: AuditDecision} when scanning an existing room
        self._gen = 0
        self._computing = False
        self._busy = False
        self._filling = True
        try:
            self.units = doc.GetUnits()
        except Exception:
            self.units = None

        built, self.cats = build_settings(app, app.pnlForm)     # the settings column (settings.py, odishared.ui.form)
        f = lambda n: built[n] if n in built else app.FindName(n)
        self.c = dict((n, f(n)) for n in tuple(built) + (
            "rbUnisex", "rbMen", "rbWomen", "tbCorridorW", "tbHingeOff", "txtHingeNote", "cbDoorLeaf", "tbCount", "chkMirror",
            "rbSwingAuto", "rbSwingIn", "rbSwingOut", "txtSwingNote", "rbWcLeft", "rbWcRight",
            "rbLavBeside", "rbLavAuto", "chkUrinal", "txtUrinalHint", "accPanel",
            "chkTarget", "tbTarget", "chkFitSpace", "tbAlong", "tbDeep",
            "cbWC", "cbWcCl", "cbLav", "cbUrinal", "chkFloorDrain", "chkMirrorPrivacy",
            "cbWallFinish", "cbFloorFinish", "cbCeiling", "cbCeilingH", "cbLight",
            "chkBaseWalls", "cbBaseWall", "cbDoorFamily", "tbPartition", "chkClearances", "chkRefPlanes", "chkRoom",
            "chkShowFams", "txtFamHint", "famPanel",
            "chkPipes", "tbPsi", "tbElev", "tbLoss", "chkDwv", "gridDwv", "pnlFlow", "cbDwvOutlet", "tbInvert", "cbDwvSlope",
            "cbDwvPipeType",
            "chkHvacDuct", "cbDuctType", "chkElecCircuits", "cbElecPanel", "chkConduit", "cbConduitType",
            "pnlSystemAudit", "txtAuditSummary", "txtAuditDwv", "txtAuditWater", "txtAuditHvac", "txtAuditElec",
            "cbAuditDwv", "cbAuditWater", "cbAuditHvac", "cbAuditElec",
            "txtHeadline", "txtSub", "cvPlan", "lbWhy", "pnlTarget", "lbTarget", "txtChecks",
            "pnlChecks", "lbPlumbing", "lbNotes", "statusLabel", "btnCancel", "btnPlace",
            "editPanel", "txtEditInfo", "chkSizeLock", "chkKeepMine", "chkAllCopies", "chkMoveWalls", "btnNewInstead",
            "pnlSel", "txtSelName", "txtSelKind", "txtSelDims", "txtSelZones", "pnlSelFam", "cbSelFam",
            "pnlSelChecks", "pnlThemes", "pnlPresets", "btnRoomSettings", "pnlRoom", "chkSelInclude",
            "pnlSelPlace", "cbSelWall", "txtSelOffFrom", "tbSelOff", "btnSelReset", "pnlSelDrop", "cbSelDrop",
            "txtSelHint", "pnlWall", "txtWallInfo", "pnlFix", "txtFixHead", "spFixes",
            "btnFit", "btnZoomIn", "btnZoomOut", "txtWallDim", "tbWallDim",
            "btnWallFree", "lbWallItems", "rbPlaceWall", "rbPlaceRoom", "pnlPlaceRoom", "btnPickRoom",
            "txtPickRoom", "gridPlaceWall", "tbOffAlong", "tbOffDepth",
            "cbStepDoor", "cbStepWc", "cbStepLav", "cbStepUrinal", "txtStepDoor", "txtStepWc",
            "txtStepLav", "txtStepUrinal", "txtRoomName", "txtRoomHead", "btnSmallest", "btnPlane", "expPlaced", "txtPlaced",
            "pnlRibbon", "pnlMTools", "txtBarSel"))
        c = self.c
        c["cbWC"].ItemsSource = C.WATER_CLOSETS
        c["cbWcCl"].ItemsSource = WC_CL_OPTS
        c["cbLav"].ItemsSource = C.LAVATORIES
        c["cbUrinal"].ItemsSource = C.URINALS
        c["cbDoorLeaf"].ItemsSource = C.DOOR_WIDTHS
        for name, opts, _k in STEP_COMBOS:
            c[name].ItemsSource = [C.Option(k, v) for k, v in opts]
            c[name].SelectedIndex = 0
        c["cbWallFinish"].ItemsSource = C.WALL_FINISHES
        c["cbFloorFinish"].ItemsSource = C.FLOOR_FINISHES
        c["cbCeiling"].ItemsSource = C.CEILINGS
        c["cbCeilingH"].ItemsSource = C.CEILING_HEIGHTS
        c["cbLight"].ItemsSource = [C.Option("odi", u"ODI - LED Troffer 2x2 (generated)", symbol=None)] + symbol_options(
            doc, BuiltInCategory.OST_LightingFixtures, prefer=("troffer", "2x2", "led"))
        c["cbBaseWall"].ItemsSource = wall_type_options(doc)
        doors = symbol_options(doc, BuiltInCategory.OST_Doors, prefer=("single-flush", "single flush", "single"))
        c["cbDoorFamily"].ItemsSource = doors or [C.Option("none", u"No door families loaded", symbol=None)]
        c["cbDwvOutlet"].ItemsSource = C.DWV_OUTLETS
        c["cbDwvSlope"].ItemsSource = C.DWV_SLOPES
        c["cbDuctType"].ItemsSource = [C.Option("", u"Auto (round duct type)")] + [
            C.Option(n, n) for n in HVAC.duct_type_names(doc)
        ]
        c["cbElecPanel"].ItemsSource = [C.Option("", u"Auto (first project panel)")] + [
            C.Option(str(pid), label) for label, pid in ELEC.panel_options(doc)
        ]
        c["cbConduitType"].ItemsSource = [C.Option("", u"Auto (EMT conduit)")] + [
            C.Option(n, n) for n in ELEC.conduit_type_names(doc)
        ]
        audit_opts = [
            C.Option("auto", u"Auto (Keep if sized)"),
            C.Option(SA.ACTION_KEEP_TIEIN, u"Keep & Tie-In"),
            C.Option(SA.ACTION_PROPOSE_REBUILD, u"Rebuild"),
            C.Option(SA.ACTION_SKIP, u"Skip"),
        ]
        for key in ("cbAuditDwv", "cbAuditWater", "cbAuditHvac", "cbAuditElec"):
            c[key].ItemsSource = audit_opts
            c[key].SelectedIndex = 0
        c["cbOccupancy"].ItemsSource = FC.OCCUPANCIES
        ptypes = [C.Option("", u"Select a project pipe type")] + [C.Option(n, n) for n in DWV.pipe_type_names(doc)]
        for key in ("cbCwPipeType", "cbHwPipeType", "cbDwvPipeType"):
            c[key].ItemsSource = ptypes

        self.acc_boxes, self.acc_drop = {}, {}
        for key, label, default in ACC_CHOICES:
            g = Grid()
            c0, c1 = ColumnDefinition(), ColumnDefinition()
            c1.Width = GridLength(96.0)
            g.ColumnDefinitions.Add(c0)
            g.ColumnDefinitions.Add(c1)
            cb = CheckBox()
            cb.Content = label
            g.Children.Add(cb)
            self.acc_boxes[key] = cb
            if key in WALL_ACC:
                dd = ComboBox()
                dd.DisplayMemberPath = "Label"
                dd.ItemsSource = DROP_OPTS
                dd.SelectedIndex = 0
                dd.Margin = Thickness(0, 1, 0, 1)
                Grid.SetColumn(dd, 1)
                g.Children.Add(dd)
                self.acc_drop[key] = dd
            c["accPanel"].Children.Add(g)

        # "Use your own" family choices: ODI family name -> "Family : Type" (kept across projects by name)
        self.specs = F.SPECS
        self._sym_cache = {}
        self.fam_sel = {}
        self.wall_moves = {}          # walls of self.space the layout is planned with moved out: {side: inches}
        self.space = None             # an existing room to place in (roomscene.read_space)
        self._space_why = None        # why the room picked cannot be used
        self.blocked = None           # (headline, why) of the selected room when it cannot be used: no other layout instead
        self.at_room = None           # the Room (id) Create was last opened on, or let go of (follow_room)
        self._fam_rows_key = None
        self.fam_combos = {}

        self.plan = PV.PlanCanvas(c["cvPlan"], self._plan_clicked, win=app, on_mark=lambda sid, ch: self.select(sid))
        app.chkMarks.Click += self._marks_toggled
        app.chkZones.Click += self._marks_toggled
        self.flow_world = None        # the way the waste water goes, in the model (flow.py); None: Auto
        self.flow_lead = []           # the directions clicked before it, latest first: south, then west
        self.line_base = None         # a line picked before Place (placing.Base)
        self._sewer_held = None       # (the way to the sewer the layout was made for,) while items placed by hand hold it
        self.compass = CP.Compass(c["pnlFlow"], self._flow_changed)
        self._wire(None)
        c["cbOccupancy"].SelectionChanged += self._count_changed
        c["tbOccLoad"].TextChanged += self._count_changed
        for k in LENGTH_KEYS:
            c[k].LostFocus += self._length_tidy
        c["btnCancel"].Click += self._cancel
        c["btnPlace"].Click += self._place
        c["btnNewInstead"].Click += lambda s, e: self.start_new()
        c["cbSelFam"].SelectionChanged += self._sel_fam_picked
        # context panel (item / wall / room)
        c["cbSelWall"].ItemsSource = [C.Option(k, v) for k, v in VWALL_LABELS]
        c["cbSelDrop"].ItemsSource = DROP_OPTS
        c["btnRoomSettings"].Click += lambda s, e: self.select(None)
        c["btnFit"].Click += lambda s, e: self.plan.zoom_fit()
        c["btnZoomIn"].Click += lambda s, e: self.plan.zoom_by(1.25)
        c["btnZoomOut"].Click += lambda s, e: self.plan.zoom_by(1.0 / 1.25)
        c["chkSelInclude"].Checked += self._sel_include
        c["chkSelInclude"].Unchecked += self._sel_include
        c["cbSelWall"].SelectionChanged += self._sel_wall_picked
        c["tbSelOff"].KeyUp += self._sel_off_key
        c["tbSelOff"].LostFocus += lambda s, e: self._sel_off_apply()
        c["btnSelReset"].Click += self._sel_reset
        c["cbSelDrop"].SelectionChanged += self._sel_drop_picked
        c["tbWallDim"].KeyUp += self._wall_dim_key
        c["btnWallFree"].Click += self._wall_free
        c["btnSmallest"].Click += self._smallest
        c["lbWallItems"].SelectionChanged += self._wall_item_picked
        for k in ("rbPlaceWall", "rbPlaceRoom"):
            c[k].Checked += self._place_mode
        c["btnPickRoom"].Click += self._pick_room
        c["btnPlane"].Click += self._plane
        for name, _o, _k in STEP_COMBOS:
            c[name].SelectionChanged += self._step_changed
        self._build_presets()
        self.multi_init()                   # multi-user rooms: the Arrange panel (multitab.py)

        self.timer = DispatcherTimer()
        self.timer.Interval = TimeSpan.FromMilliseconds(300)
        self.timer.Tick += self._tick
        self.load_store(self.store)
        self._filling = False

    # -- settings ----------------------------------------------------------------
    def load_store(self, st):
        """Put saved settings (last use, or a placed restroom's) into the controls."""
        self._filling = True
        try:
            c = self.c
            self.store = dict(st)
            for key in COMBO_KEYS:
                items = list(c[key].ItemsSource or [])
                idx = 0
                saved = st.get(STORE_KEYS[key])
                for i, o in enumerate(items):
                    if saved is not None and o.Key == saved:
                        idx = i
                if idx == 0 and key in ("cbCwPipeType", "cbHwPipeType", "cbDwvPipeType") and len(items) > 1:
                    idx = _default_pipe_index(items, "dwv" if key == "cbDwvPipeType" else "water")
                c[key].SelectedIndex = idx if items else -1
            rt = st.get("room_type", "unisex")
            c["rbMen" if rt == "men" else ("rbWomen" if rt == "women" else "rbUnisex")].IsChecked = True
            c["rbMulti" if st.get("users") == "multi" else "rbSingle"].IsChecked = True
            self.mstate = copy.deepcopy(st.get("multi_state")) or None
            self.mother, self.mother_fresh = copy.deepcopy(st.get("multi_other")) or None, bool(st.get("other_fresh", True))
            self.mfresh = bool(st.get("multi_fresh", False))
            self.mundo, self.mmoved = [], None
            self.sundo, self._now = [], None
            self._sewer_held = None
            sw = st.get("swing", "auto")
            c["rbSwingIn" if sw == "in" else ("rbSwingOut" if sw == "out" else "rbSwingAuto")].IsChecked = True
            c["rbWcLeft" if st.get("hand") == "left" else "rbWcRight"].IsChecked = True
            c["rbLavAuto" if st.get("lav_mode") == "auto" else "rbLavBeside"].IsChecked = True
            legacy = {"lav": "beside" if st.get("lav_mode") == "beside" else "auto",
                      "urinal": "auto" if st.get("chkUrinal") else "none"}
            for name, opts, k in STEP_COMBOS:
                want = st.get("step_" + k) or legacy.get(k, "auto")
                keys = [o[0] for o in opts]
                c[name].SelectedIndex = keys.index(want) if want in keys else 0
            old_inches = not st.get("len_ftin")
            for key in TEXT_KEYS:
                v = st.get(key)
                if key in LENGTH_KEYS:
                    inches = None
                    if v:
                        inches = (C.parse_ft_in(v, bare="in") if old_inches else self.field_length(key, v))
                    c[key].Text = self.format_length(inches if inches else LENGTH_DEFAULTS[key])
                elif v:
                    c[key].Text = v
            for key in CHECK_KEYS:
                v = st.get(key)
                if v is not None:
                    c[key].IsChecked = bool(v)
            saved_acc = st.get("acc")
            saved_drop = set(st.get("acc_drop") or ())
            for key, label, default in ACC_CHOICES:
                self.acc_boxes[key].IsChecked = ((key in saved_acc) if saved_acc is not None else
                                                 (True if default is None else default))
                if key in self.acc_drop:
                    self.acc_drop[key].SelectedIndex = 1 if key in saved_drop else 0
            self.fam_sel = dict(st.get("fam_subs") or {})
            self._fam_rows_key = None
            self.user_pins = dict(st.get("user_pins") or {})
            self.wc_at = tuple(st["wc_at"]) if st.get("wc_at") else None
            c["rbPlaceWall" if st.get("place_mode") == "wall" else "rbPlaceRoom"].IsChecked = True
            self.flow_world = st.get("flow_world")
            self.flow_lead = list(st.get("flow_lead") or []) if self.flow_world is not None else []
            self._show_count()
            self.compass.set(None if self.flow_world is None else FL.to_view(self.flow_world, *PV.VIEW))
        finally:
            self._filling = False

    def start_new(self):
        """Create mode: a new restroom with the last-used settings."""
        self.edit, self.reading, self.review, self.edit_in_row = None, None, None, False
        self.is_turned = False
        self.wall_moves = {}
        self.space, self.line_base, self.blocked = None, None, None
        self.at_room = self.app.room_id         # asked for a new one: the room in Check is not taken until selected again
        try:
            last = dict(getattr(self.cfg_store, "last", {}) or {})
        except Exception:
            last = {}
        self.pick = None
        self.sel_key = None
        self.load_store(last)
        c = self.c
        self.select(None)
        self._clear_audit()
        c["editPanel"].Visibility = Visibility.Collapsed
        c["btnPlace"].Content = u"Place…"
        self.app.tabCreate.Header = u"  Create  "
        for k in EDIT_LOCKED:
            c[k].IsEnabled = True
        self._sync_enabled()
        self.recompute()

    def start_edit(self, eid):
        """Edit mode for the placed restroom element `eid` belongs to (call in Revit API context: reads the
        model). It starts from what stands there now: the real walls, door and items, whoever placed them."""
        doc, level = HOST_APP.doc or self.doc, self.level
        infos = E.all_infos(doc, level)
        info = E.find(doc, eid, infos)
        if info is None:
            self._dispatch(lambda: self.app.say(
                u"The position of this restroom can't be read back: its frame markers and its back / side finish walls "
                u"are gone. The Check tab still checks it.", SV.WARN))
            return False
        self.blocked, self.at_room = None, self.app.room_id
        if (info.settings or {}).get("multi"):
            return self.m_start_edit(doc, info)
        shared = E.shared_wall_doors(doc, info, infos)
        try:
            last = dict(getattr(self.cfg_store, "last", {}) or {})
        except Exception:
            last = {}
        st = dict(info.settings) if info.settings else E.legacy_settings(info, last)
        for sk in SYSTEM_DEFAULT_KEYS:
            if not st.get(sk) and last.get(sk):
                st[sk] = last[sk]
        st["tbCount"] = "1"
        st.setdefault("len_ftin", (info.settings or {}).get("len_ftin", False))
        rd = MS.read(doc, info)
        self.edit_problems = []
        self._as_built(st, info, rd)
        self.edit, self.space, self.line_base, self.is_turned = info, None, None, False
        self.edit_alike = len(E.alike(info, infos))
        self.edit_in_row = E.in_row(doc, info, infos)
        self.pick = tuple(st.get("tpl") or ()) or None
        self.sel_key = None
        self.reading = rd
        self.load_store(st)
        self.wc_at = None
        self.user_pins = {}                 # the model's own changes come in as review pins
        try:
            cfg = self.config(pins=False)
            self.review = MS.review(rd, info, cfg, _plan_of(cfg, info, st.get("tpl")).door)
        except Exception:
            self.review = None
            self.edit_problems.append(u"Your changes could not be reviewed:\n" + traceback.format_exc())
        if shared:
            self.edit_problems.append(
                u"Door {0} opens into the next room (side wall shared with the neighbouring restroom): Update "
                u"moves it to the corridor wall and gives each room its own door.".format(
                    u", ".join(str(B.eid_val(d.Id)) for d in shared)))
        self.audit_decisions = None             # what stands is the tool's own: Check > Systems shows it
        self._dispatch(self._clear_audit)
        self._dispatch(self._setup_edit)
        return True

    def _as_built(self, st, info, rd):
        """Bring saved settings up to what stands in the room: the door as it is, accessories you removed left
        out, accessories of your own ticked."""
        say = self.edit_problems.append
        self._door_at = None                # (offset shown, real one): a door further from the corner than one can type
        bw, bd = info.built
        if abs(info.W - bw) > 0.25 or abs(info.D - bd) > 0.25:
            say(u"Walls moved: now {0} x {1}, placed {2} x {3}.".format(
                C.fmt_ft_in(info.W), C.fmt_ft_in(info.D), C.fmt_ft_in(bw), C.fmt_ft_in(bd)))
        if rd.door is not None:
            pos, swing, leaf, off = MS.door_choice(rd.door, info.W, info.D)
            tpl = list(st.get("tpl") or ())
            was = st.get("door") or {}
            if len(tpl) == 4 and not (tpl[1] == pos and tpl[2] == swing and abs(
                    off - (was.get("off") or C.HINGE_RETURN)) < 0.25 and abs(leaf - (was.get("leaf") or leaf)) < 0.25):
                say(u'Door as it stands is used: {0} wall, swings {1}, hinge side {2:g}" from the corner.'.format(
                    rd.door["wall"], swing, round(off, 1)))
            if len(tpl) == 4:
                tpl[1], tpl[2] = pos, swing
                st["tpl"] = tpl
            else:
                st["door_pos"] = pos
            st["swing"] = swing
            held = min(max(off, C.HINGE_OFF_MIN), C.HINGE_OFF_MAX)
            if abs(held - off) > 0.25:
                self._door_at = (held, off)
                say(u'The door stays {0:g}" from the corner, unless you type another hinge side offset ({1:g}" to '
                    u'{2:g}").'.format(round(off, 1), C.HINGE_OFF_MIN, C.HINGE_OFF_MAX))
            st["tbHingeOff"] = self.format_length(held)
            if not st.get("len_ftin"):
                st["tbHingeOff"] = u"{0:g}".format(held)
            keys = [o.Key for o in C.DOOR_WIDTHS if abs(o.leaf - leaf) < 0.5]
            if keys:
                st["door_leaf"] = keys[0]
            else:
                say(u'The door\'s {0:g}" leaf is not one the tool plans with: pick the nearest size.'.format(round(leaf, 1)))
        acc = set(st.get("acc") or ())
        gone = [k for k in rd.missing if k in EM.ROLE_TO_ACC]
        acc -= set(EM.ROLE_TO_ACC[k] for k in gone)
        acc |= set(EM.ROLE_TO_ACC[k] for k in rd.mine if k in EM.ROLE_TO_ACC)
        if st.get("acc") is not None:
            st["acc"] = sorted(acc)
        if gone:
            say(u"You removed (left out; tick to put back): " + u", ".join(_role_label(k) for k in gone))
        back = [k for k in rd.missing if k not in gone and k != "urinal"]
        if "urinal" in rd.missing:
            st["chkUrinal"], st["step_urinal"] = False, "none"
            say(u"You removed the urinal: left out (Placement, step 4, puts it back).")
        if "floor_drain" in back:
            back.remove("floor_drain")
            st["chkFloorDrain"] = False
            say(u"You removed the floor drain: left out (tick to put back).")
        if back:
            say(u"Missing, put back by the update: " + u", ".join(_role_label(k) for k in back))

    def _dispatch(self, fn):
        try:
            if self.app.Dispatcher.CheckAccess():
                fn()
            else:
                self.app.Dispatcher.BeginInvoke(Action(fn))
        except Exception:
            pass

    # -- lengths (feet-inches, as Revit's length inputs) ---------------------------------------
    def parse_length(self, text):
        """Inches from what was typed, read with Revit's own length parser (project units); a bare number
        follows the project's length unit (feet in a feet-inch project)."""
        t = (text or u"").strip()
        if not t:
            return None
        if self.units is not None:
            try:
                from Autodesk.Revit.DB import SpecTypeId, UnitFormatUtils
                import clr as _clr
                out = _clr.Reference[float]()
                if UnitFormatUtils.TryParse(self.units, SpecTypeId.Length, t, out):
                    return float(out.Value) * 12.0
            except Exception:
                pass
        return C.parse_ft_in(t)

    def format_length(self, inches):
        if inches is None:
            return u""
        if self.units is not None:
            try:
                from Autodesk.Revit.DB import SpecTypeId, UnitFormatUtils
                return UnitFormatUtils.Format(self.units, SpecTypeId.Length, inches / 12.0, False)
            except Exception:
                pass
        return C.fmt_ft_in(inches)

    def field_length(self, key, text):
        """Inches typed in field `key`, held to the field's range; None when it is not a length."""
        v = None
        if key in BARE_INCHES:
            try:
                v = float((text or u"").strip())
            except ValueError:
                pass
        if v is None:
            v = self.parse_length(text)
        if v is None or v <= 0:
            return None
        return max(min(v, LENGTH_MAX.get(key, v)), LENGTH_MIN.get(key, v))

    def length_in(self, key):
        v = self.field_length(key, self.c[key].Text)
        return LENGTH_DEFAULTS[key] if v is None else v

    def _length_tidy(self, sender, args):
        """Show what was understood, formatted the way Revit shows lengths (7' 4 -> 7'-4")."""
        v = self.field_length(sender.Name, sender.Text)
        if v is not None:
            txt = self.format_length(v)
            if txt != sender.Text:
                sender.Text = txt

    def _wire(self, root):
        """Every input in the decisions panel recomputes the layout (debounced)."""
        for name, ctl in self.c.items():
            if ctl is None or name in CONTEXT_CONTROLS:
                continue
            tn = ctl.GetType().Name
            if tn == "ComboBox":
                ctl.SelectionChanged += self._changed
            elif tn in ("CheckBox", "RadioButton"):
                ctl.Checked += self._changed
                ctl.Unchecked += self._changed
            elif tn == "TextBox":
                ctl.TextChanged += self._changed
        for cb in self.acc_boxes.values():
            cb.Checked += self._changed
            cb.Unchecked += self._changed
        for dd in self.acc_drop.values():
            dd.SelectionChanged += self._changed

    def _setup_edit(self):
        c, inf = self.c, self.edit
        c["editPanel"].Visibility = Visibility.Visible
        c["btnPlace"].Content = u"Update"
        n = self.edit_alike
        c["chkAllCopies"].Content = u"Update all {0} restrooms built alike".format(n) if n > 1 else \
            u"Update the restrooms built alike (this is the only one)"
        c["chkAllCopies"].IsEnabled = n > 1
        # Row / base walls / Room creation and the hand belong to the first placement.
        for k in EDIT_LOCKED:
            c[k].IsEnabled = False
        c["tbCount"].Text = "1"
        self._filling = True
        c["chkFitSpace"].IsChecked = False      # the built size holds (Keep the built size) until a wall is moved
        self._filling = False
        self.select(None)
        self.set_edit_text()
        self._sync_enabled()
        self.recompute()

    def _clear_audit(self):
        self.audit_decisions = None
        c = self.c
        c["pnlSystemAudit"].Visibility = Visibility.Collapsed
        c["txtAuditSummary"].Text = u""
        for tkey, ckey in (("txtAuditDwv", "cbAuditDwv"), ("txtAuditWater", "cbAuditWater"),
                           ("txtAuditHvac", "cbAuditHvac"), ("txtAuditElec", "cbAuditElec")):
            c[tkey].Text = u""
            c[ckey].SelectedIndex = 0

    def _populate_audit(self, decisions, reset_combos=True):
        c = self.c
        if not decisions:
            self._clear_audit()
            return
        counts = {}
        for d in decisions.values():
            counts[d.action] = counts.get(d.action, 0) + 1
        parts = []
        if counts.get(SA.ACTION_KEEP_TIEIN):
            parts.append(u"{0} keep & tie-in".format(counts[SA.ACTION_KEEP_TIEIN]))
        if counts.get(SA.ACTION_CONNECT_EXACT):
            parts.append(u"{0} exact end match".format(counts[SA.ACTION_CONNECT_EXACT]))
        if counts.get(SA.ACTION_PROPOSE_REBUILD):
            parts.append(u"{0} rebuild proposed".format(counts[SA.ACTION_PROPOSE_REBUILD]))
        if counts.get(SA.ACTION_ADD_NEW):
            parts.append(u"{0} new".format(counts[SA.ACTION_ADD_NEW]))
        c["txtAuditSummary"].Text = (
            u"Keep-existing-if-sized default: " + u", ".join(parts) + u"."
            if parts else u"No existing MEP systems detected."
        )
        rows = (("dwv", "txtAuditDwv", "cbAuditDwv"),
                ("water", "txtAuditWater", "cbAuditWater"),
                ("hvac", "txtAuditHvac", "cbAuditHvac"),
                ("elec", "txtAuditElec", "cbAuditElec"))
        for disc, tkey, ckey in rows:
            dec = decisions.get(disc)
            c[tkey].Text = dec.reason if dec is not None else u"Not scanned"
            if reset_combos:
                c[ckey].SelectedIndex = 0
        c["pnlSystemAudit"].Visibility = Visibility.Visible

    def _audit_room(self, doc, room, reset_combos=True):
        if doc is None or room is None:
            self.audit_decisions = None
            self._dispatch(self._clear_audit)
            return
        ch = self.sel("cbCeilingH")
        opts = {
            "ceiling_h": ch.inches if ch is not None else 96.0,
            "need_supply": bool(self.acc_boxes.get("supply") and self.acc_boxes["supply"].IsChecked),
            "need_conduit": self.chk("chkConduit"),
        }
        decisions = SA.scan_room_systems(doc, room, self.calc, opts)
        self.audit_decisions = decisions
        self._dispatch(lambda: self._populate_audit(decisions, reset_combos=reset_combos))

    def set_edit_text(self):
        inf = self.edit
        lines = [u"{0} - {1} x {2} clear, measured between its walls.".format(
            inf.name, C.fmt_ft_in(inf.W), C.fmt_ft_in(inf.D))]
        rv = self.review
        if rv is not None:
            if rv["keep"]:
                lines.append(u"You changed (kept): " + u", ".join(
                    u"{0} ({1})".format(_role_label(k), rv["changed"][k]) for k in sorted(rv["keep"])))
            if rv["redo"]:
                lines.append(u"Put back by the update: " + u"; ".join(
                    u"{0}: {1}".format(_role_label(k), rv["redo"][k][0]) for k in sorted(rv["redo"])))
        if self.reading is not None and self.reading.extra:
            lines.append(u"Also in the room (stays; the layout works around it): " + u", ".join(
                sorted(f.name for f in self.reading.extra)))
        if self.is_turned:
            lines.append(u"The WC goes to another corner: the room keeps its size and its door, and Update lays the rest out "
                         u"round it again.")
        if inf.away:
            lines.append(u"{0} item(s) you moved out of the room are left alone.".format(len(inf.away)))
        if inf.legacy:
            lines.append(u"Its saved settings are gone: they were read from the model - check fixtures and finishes.")
        lines += getattr(self, "edit_problems", None) or []
        self.c["txtEditInfo"].Text = u"\n".join(lines)

    # -- helpers -----------------------------------------------------------
    def sel(self, name):
        return self.c[name].SelectedItem

    def chk(self, name):
        return bool(self.c[name].IsChecked)

    def _changed(self, sender, args):
        if self._filling:
            return
        self._try_off = ()
        self._sync_enabled()
        self.timer.Stop()
        self.timer.Start()

    def _tick(self, sender, args):
        self.timer.Stop()
        self.recompute()

    def room_type(self):
        key = "men" if self.chk("rbMen") else ("women" if self.chk("rbWomen") else "unisex")
        return C.by_key(C.ROOM_TYPES, key)

    def hand(self):
        return "left" if self.chk("rbWcLeft") else "right"

    def set_hand(self, hand):
        """The WC side the computed layout is shown with (the steps decide it)."""
        if hand in ("left", "right") and hand != self.hand():
            self._filling = True
            try:
                self.c["rbWcLeft" if hand == "left" else "rbWcRight"].IsChecked = True
            finally:
                self._filling = False

    def swing(self):
        return "in" if self.chk("rbSwingIn") else ("out" if self.chk("rbSwingOut") else "auto")

    def _sync_enabled(self):
        c = self.c
        multi = self.is_multi()
        for k in SINGLE_ONLY:                   # the ones with a rule of their own are set again below
            c[k].IsEnabled = not multi and not (self.edit is not None and k in EDIT_LOCKED)
        for k in MULTI_ONLY:
            c[k].IsEnabled = multi
        c["rbUnisex"].IsEnabled = not multi
        c["cbMPair"].IsEnabled = multi and self.space is None and self.edit is None
        c["tbMWet"].IsEnabled = multi and self.m_pair() == "back"
        men = self.room_type().urinal
        c["cbMUr"].IsEnabled = multi and men
        c["cbStepUrinal"].IsEnabled = men
        c["cbStepUrinal"].ToolTip = None if men else u"Men's rooms only (Room type, under Restroom)."
        c["cbUrinal"].IsEnabled = men and (multi or self.step_key("urinal") != "none")
        nap = self.acc_boxes.get("napkin")
        if nap is not None:
            nap.IsEnabled = self.room_type().napkin
        show = Visibility.Visible if self.chk("chkShowFams") else Visibility.Collapsed
        c["famPanel"].Visibility = show
        c["txtFamHint"].Visibility = show
        if self.edit is None:
            for k in EDIT_LOCKED:
                c[k].IsEnabled = not (multi and k in SINGLE_ONLY)
        c["cbBaseWall"].IsEnabled = self.chk("chkBaseWalls") and self.edit is None
        c["btnSmallest"].IsEnabled = self.edit is None
        c["cbDoorFamily"].IsEnabled = self.chk("chkBaseWalls")
        c["gridDwv"].IsEnabled = self.chk("chkDwv")
        c["cbDwvOutlet"].IsEnabled = self.flow_world is None
        c["cbDuctType"].IsEnabled = self.chk("chkHvacDuct") and not multi
        c["cbElecPanel"].IsEnabled = self.chk("chkElecCircuits") and not multi
        c["cbConduitType"].IsEnabled = self.chk("chkConduit") and not multi
        free = not multi and self.space is None and not self.chk("chkFitSpace") and (
            self.edit is None or not self.chk("chkSizeLock"))           # only a size that is free can aim at an area
        c["chkTarget"].IsEnabled = free
        c["tbTarget"].IsEnabled = free and self.chk("chkTarget")
        fit = self.chk("chkFitSpace") and self.space is None
        c["tbAlong"].IsEnabled = fit
        c["tbDeep"].IsEnabled = fit
        by_wall = self.chk("rbPlaceWall") and self.edit is None
        c["gridPlaceWall"].IsEnabled = by_wall
        for k in ("rbPlaceWall", "rbPlaceRoom"):
            c[k].IsEnabled = self.edit is None and not (multi and k == "rbPlaceWall")
        c["pnlPlaceRoom"].Visibility = Visibility.Visible if self.chk("rbPlaceRoom") and self.edit is None else \
            Visibility.Collapsed
        c["gridPlaceWall"].Visibility = Visibility.Visible if by_wall else Visibility.Collapsed
        c["btnPickRoom"].IsEnabled = c["btnPlane"].IsEnabled = self.edit is None and not by_wall
        sp = self.space                             # the room that is there sets the size, its door the door
        c["chkFitSpace"].IsEnabled = sp is None
        c["chkFitSpace"].Content = FIT_TEXT if sp is None else FIT_ROOM      # why it cannot be ticked, on the box itself
        c["chkFitSpace"].ToolTip = None if sp is None else FIT_ROOM_TIP
        ToolTipService.SetShowOnDisabled(c["chkFitSpace"], True)
        c["cbWcCl"].IsEnabled = not multi and not (sp is not None and sp.get("wc"))      # a WC that stands holds its own
        if self.edit is None and not multi:
            c["tbCount"].IsEnabled = sp is None
            for k in ("cbStepDoor", "cbDoorLeaf", "tbHingeOff", "rbSwingAuto", "rbSwingIn", "rbSwingOut"):
                c[k].IsEnabled = sp is None or sp["door"] is None
            if sp is not None:
                c["cbDoorFamily"].IsEnabled = sp["door"] is None
        row = self.in_row() or multi
        c["txtPickRoom"].Text = space_text(sp) if sp is not None else (
            u"Along the line you drew: Place builds there." if self.line_base is not None else
            (u"No room picked: pick one to lay the stalls out within its walls. Else Place asks" if multi else
             u"A row: Place asks") + u" for a line along the corridor wall and the side the rooms are on. Pick it now to see "
            u"the plan as in Revit." if row else
            u"No room picked yet: Place takes the one selected, or asks. Esc there: draw a line along the corridor wall and "
            u"pick the side instead.")
        if self.edit is not None:
            c["chkKeepMine"].IsEnabled = bool(self.review and self.review["keep"])
            c["chkSizeLock"].IsEnabled = not fit and not self.is_turned     # the WC changes corners in the room as it is

    # -- model -------------------------------------------------------------
    def in_row(self):
        """Rooms side by side share their side walls: the door goes in a wall parallel to the row."""
        if self.edit is not None:
            return self.edit_in_row
        return self.space is None and int(_f(self.c["tbCount"].Text, 1)) > 1

    def edit_door_pos(self):
        st = self.store
        if st.get("tpl"):
            return st["tpl"][1]
        return L.LEGACY_DOOR.get(st.get("door_pos"), "front_hi") if st.get("door_pos") not in (None, "auto") \
            else "front_hi"

    def config(self, pins=True, standing=None):
        """standing: for another corner of the placed room (L.standing_space), its walls and door as they are."""
        if ST.sync(self.resources_dir):             # Prepare Family was used while this window is open
            self._new_standards()
        rt = self.room_type()
        acc = set(k for k, cb in self.acc_boxes.items() if cb.IsChecked)
        if not rt.napkin:
            acc.discard("napkin")
        drop = set(k for k, dd in self.acc_drop.items() if k in acc and dd.SelectedIndex == 1)
        urinal = self.sel("cbUrinal") if (rt.urinal and self.step_key("urinal") != "none") else None
        kw = dict(
            room_type=rt.Key, wc=self.sel("cbWC"), wc_cl=self.sel("cbWcCl").value, lav=self.sel("cbLav"),
            urinal=urinal, door_leaf=self.sel("cbDoorLeaf").leaf,
            hinge_off=self.length_in("tbHingeOff"),
            lav_pos="auto",                   # the lavatory step filters the templates (cfg.only)
            swing=self.swing(), hand=self.hand(), acc=acc, acc_drop=drop,
            grab_vert="grab_vert" in acc, floor_drain=self.chk("chkFloorDrain"),
            mirror_privacy=self.chk("chkMirrorPrivacy"), ceiling_h=self.sel("cbCeilingH").inches,
            row=self.in_row() and not self.is_turned and standing is None, corridor_w=self.parse_length(self.c["tbCorridorW"].Text) or None)
        if self.edit is None:                   # a placed room keeps its walls and its WC
            kw["sewer"] = self._sewer_for_layout()
        if self.space is not None and self.space["door"] is not None:
            d = self.clear_space()["door"]
            kw.update(door_leaf=d["leaf"], swing=d["swing"], door_at=d["off"])
        if self.space is not None and kw["corridor_w"] and self.wall_moves.get("front"):
            kw["corridor_w"] -= self.wall_moves["front"]
        if standing is not None:
            d = standing["door"]
            kw.update(door_leaf=d["leaf"], swing=d["swing"], door_at=d["off"])
        elif self.edit is not None:
            dp = self.edit_door_pos()
            kw["door_pos"] = dp
            if self._door_at is not None and abs(kw["hinge_off"] - self._door_at[0]) < 0.01:
                kw["door_at"] = self._door_at[1]
            kw["door_walls"] = (L.parse_door(dp)[0],)
            keep = pins and self.review is not None and self.chk("chkKeepMine")
            if keep:
                kw["pins"] = self.review["pins"]
            if self.reading is not None:
                kw["obstacles"] = self.reading.obstacles(with_mine=pins and not keep)
        return L.Config(**kw)

    # -- an existing room -------------------------------------------------------------------------------
    def clear_space(self):
        """self.space between the finish faces (the finish walls stand inside the room's walls), with the walls where the
        plan has them."""
        sp, t = L.moved_space(self.space, self.wall_moves), self.sel("cbWallFinish").thickness
        along, deep = sp["along"] - 2.0 * t, sp["deep"] - 2.0 * t
        d = sp["door"]
        if d is not None:
            d = dict(d, hinge=d["hinge"] - t)
            d["off"] = d["hinge"] if d["left"] else along - d["hinge"]
        def shift(o):
            n, b, i = o[0], o[1], o[2]
            return (n, (b[0] - t, b[1] - t, b[2] - t, b[3] - t, b[4], b[5]), i) + tuple(o[3:])
        return dict(along=along, deep=deep, door=d, obstacles=tuple(shift(o) for o in sp["obstacles"]),
                    wc=shift(sp["wc"]) if sp.get("wc") else None)

    def wall_limits(self):
        """How much farther each wall of the room can go: {side: inches}, 0 when it cannot (not read: not known)."""
        out = {}
        for side, s in ((self.space or {}).get("sides") or {}).items():
            if s is None or s.fixed is not None:
                out[side] = 0.0
            elif s.limit is not None:
                out[side] = max(0.0, math.floor(s.limit * 12.0 + 1e-6) - self.wall_moves.get(side, 0.0))
            else:
                out[side] = None
        return out

    def unread_walls(self):
        """{side: why} of the room's walls that were not read: they stay, as no move of them can be built."""
        sp = self.space or {}
        sides = sp.get("sides")
        if sides is None:                       # never looked at (as wall_limits: nothing known, nothing held)
            return {}
        return dict((k, (sp.get("unread") or {}).get(k) or u"not read") for k in L.MOVE_SIDES if sides.get(k, 1) is None)

    def wall_name(self, side):
        s = ((self.space or {}).get("sides") or {}).get(side)
        return u"the " + (s.label if s is not None else VWALL_NAME["door" if side == "front" else side].split(u" (")[0]).lower()

    def moves_text(self, moves):
        return u" and ".join(u"{0} {1}".format(self.wall_name(k), C.fmt_ft_in(moves[k])) for k in L.MOVE_SIDES if moves.get(k))

    def _place_mode(self, sender, args):
        if not self._filling and not self.chk("rbPlaceRoom") and (self.space or self.line_base or self.blocked) is not None:
            self.space = self.line_base = self.blocked = None
            self.pick = None
            self.recompute()
        self._sync_enabled()

    def _pick_room(self, sender, args):
        if self._busy:
            return
        self._busy = True
        self.app.say(u"Pick the room in Revit…")
        if not self.app.run_in_revit(self._pick_room_in_revit):
            self._done(u"Revit is busy - try again.")

    def _plane(self, sender, args):
        """Reference plane: Revit's own tool, to draw the corridor wall's line with its snaps; then Pick room or line."""
        if self._busy:
            return
        self._busy = True
        self.app.say(u"Opening Revit's Reference Plane tool…")

        def go():
            if placing.start_reference_plane(HOST_APP.uiapp):
                msg = (u"Draw the reference plane along the corridor wall (Revit's snaps and alignment work), press Esc "
                       u"twice, then Pick room or line... and pick it.")
            else:
                msg = u"Revit cannot open the Reference Plane tool now: open a floor plan and finish the command in progress."
            self._done(msg)
        if not self.app.run_in_revit(go):
            self._done(u"Revit is busy - try again.")

    def fixture_count(self):
        """IPC Table 2902.1 for the occupancy and occupant load typed (fixturecount.count), or None."""
        occ = self.sel("cbOccupancy")
        try:
            load = float(self.c["tbOccLoad"].Text.strip())
        except (ValueError, AttributeError):
            return None
        if occ is None or load <= 0:
            return None
        return FC.count(occ.Key, load)

    def _count_changed(self, sender, args):
        """Occupancy or occupant load: the count under it, and a multi-user room that follows it."""
        self._show_count()
        if not self._filling and self.is_multi():
            self._changed(sender, args)

    def _show_count(self):
        res = self.fixture_count()
        t = self.c["txtCount"]
        if res is None:
            t.Text = u"Type the occupant load to see how many fixtures the code asks for."
            return
        lines = list(res["lines"])
        lines.append(u"Separate rooms with several fixtures (multi-stall) are needed." if FC.needs_multi(res) else
                     u"Single-user rooms do it.")
        t.Text = u"\n".join(lines)

    def _marks_toggled(self, sender, args):
        self.plan.marks = bool(self.app.chkMarks.IsChecked)
        self.plan.zones = bool(self.app.chkZones.IsChecked)
        self.plan.draw()

    def _check_picked(self, check):
        """A line of the Checks list: select its first item in the plan."""
        data = self.plan.data
        have = set(i.key for i in data.scene.insts) | {"door"} if data is not None else set()
        for k in getattr(check, "keys", None) or ():
            if k in have:
                self.select(k)
                return

    def _pick_room_in_revit(self):
        """The room and its corridor wall; Esc at the room, or a row: a line along the corridor wall instead."""
        PV.refresh_view(HOST_APP.doc)
        ok, line = False, False
        self._space_why = None
        try:
            room, wall = (None, None) if (
                self.in_row() or (self.is_multi() and self.m_pair())) else pick_space(HOST_APP.uidoc)
            if room is None:
                self.line_base = placing.pick_base(HOST_APP.uidoc, u"restroom", u"corridor wall")
                ok = line = self.line_base is not None
                if ok:
                    self.blocked = None
                if ok and self.space is not None:
                    self.space = None
                    self.pick, self.user_pins, self.wc_at = None, {}, None
            else:
                ok = self._read_space(room, wall)
                if ok:
                    self.line_base = None
                    self.app.load(room)         # Check shows the same room
        except OperationCanceledException:
            ok = False
        except Exception as ex:
            ok = False
            self._space_why = u"Could not pick the room: {0}. Use a floor plan.".format(ex)
        self._done(u"Along that line: check the layout, then Place." if line else
                   u"Check the layout, then Place." if ok else
                   (self._space_why or u"Nothing picked. Place asks again, or for a line."),
                   None if ok or not self._space_why else SV.FAIL)
        self._space_why = None
        self._dispatch(self._sync_enabled)
        if ok:
            self.recompute()

    # -- the way the waste water goes, and the plan as Revit shows it ------------------------------------
    def _flow_changed(self, bearing):
        """The compass was turned: the drain in the plan follows at once, and the layout with it (the WC's wall toward
        the sewer), unless the room stands or you placed items by hand."""
        was, self.flow_world = self.flow_world, None if bearing is None else FL.to_world(bearing, *PV.VIEW)
        self.flow_lead = RMT.lead_after(was, self.flow_lead, self.flow_world)     # each click goes on from the last
        self._sync_enabled()
        if self.edit is None and not self.is_multi() and not self.user_pins:
            self.pick = None                    # laid out again, as after a placement step
            self._changed(None, None)
        self._draw()

    def view_changed(self):
        """The Revit view turned (or another one is active): the compass keeps the model direction."""
        if self.flow_world is not None:
            self.compass.set(FL.to_view(self.flow_world, *PV.VIEW))
            if self.edit is None and not self.is_multi() and self.room_axes() is None:
                self._changed(None, None)       # no place picked yet: the plan stands for this view
        self._draw()

    def room_axes(self):
        """The room as seen from its corridor, in the model: (to the right, into the room) as plan vectors, when the room
        or the line is picked; else None."""
        if self.space is not None:
            R, Y = self.space["R"], self.space["Y"]
            return (R.X, R.Y), (Y.X, Y.Y)
        if self.line_base is not None:
            a, n = self.line_base.along, self.line_base.into
            y = (n.X - a.X * (a.X * n.X + a.Y * n.Y), n.Y - a.Y * (a.X * n.X + a.Y * n.Y))
            k = math.hypot(y[0], y[1]) or 1.0
            Y = (y[0] / k, y[1] / k)
            return (Y[1], -Y[0]), Y
        return None

    def sewer_view(self):
        """The way to the sewer as the room is seen from its corridor, (x to the right, y into the room), or None on
        Auto. Before a place is picked the plan stands for the Revit view: its up is the view's up."""
        if self.flow_world is None:
            return None
        ax = self.room_axes()
        if ax is None:
            b = math.radians(FL.to_view(self.flow_world, *PV.VIEW))
            return (math.sin(b), math.cos(b))
        d = FL.vec(self.flow_world)
        return tuple(d[0] * v[0] + d[1] * v[1] for v in ax)

    def _lead_view(self, world):
        """An earlier direction as sewer_view() gives the latest one."""
        b = math.radians(FL.to_view(world, *PV.VIEW))
        return (math.sin(b), math.cos(b))

    def _sewer_for_layout(self):
        """sewer_view(), held as it was while items you placed by hand hold the arrangement."""
        if not (self.user_pins and self._sewer_held is not None):
            self._sewer_held = (self.sewer_view(),)
        return self._sewer_held[0]

    def world_map(self, lay):
        """(u, v) -> model plan inches (no origin) when it is known where the restroom stands, else None."""
        if self.edit is not None and self.edit.frame is not None:
            _o, U, V = self.edit.frame
            return lambda u, v: (u * U.X + v * V.X, u * U.Y + v * V.Y)
        ax = self.room_axes()
        if ax is None:
            return None
        R, Y = ax
        if getattr(lay, "multi", False):            # its frame runs with the line, not with the viewer's right
            a = self.line_base.along if self.line_base is not None else self.space["R"]
            return lambda u, v: (u * a.X + (lay.D - v) * Y[0], u * a.Y + (lay.D - v) * Y[1])
        f, _w, _d = L.view(lay, self.hand())

        def g(u, v):
            x, y = f(u, v)
            return (x * R[0] + y * Y[0], x * R[1] + y * Y[1])
        return g

    def drain_plan(self, lay, sc, g, f, behind):
        """(drain for PlanData, a line for the compass) of the waste water as it will be built. g: world_map(); f: the
        plan as drawn."""
        if not self.chk("chkDwv"):
            return None, u"The drain is off: none is drawn."
        def way(h):
            o = h(0.0, 0.0)
            return [(h(*q)[0] - o[0], h(*q)[1] - o[1]) for q in ((1.0, 0.0), (0.0, 1.0))]
        side, turn = self.sel("cbDwvOutlet").Key, 0.0
        if self.flow_world is not None:
            if g is not None:
                d, (U, V) = self.flow_world, way(g)
            else:                                           # no place yet: the plan stands for the Revit view
                d, (U, V) = FL.angle(*self.sewer_view()), way(f)
            lead = self.flow_lead if g is not None else [FL.angle(*self._lead_view(w)) for w in self.flow_lead]
            ex = RMT.row_exit(d, U, V, lead, side)
            side, turn = ex.side, ex.turn
        x, y = way(f)[0]
        k = 1.0 if side == "hi" else -1.0
        end = (u"right" if x * k > 0 else u"left") if abs(x) >= abs(y) else (u"top" if y * k > 0 else u"bottom")
        txt = u"Cut-off at the {0} end of the drain; the building's pipe goes on from there.".format(end)
        if self.flow_world is not None:
            txt += u" " + self._flow_note(lay, g)
        runs, out = FL.row_drain(0.0, sc.W, -behind, side, turn)
        return {"runs": runs, "out": out}, txt

    def _flow_note(self, lay, g):
        """What the layout makes of the direction, or why it stays as it is."""
        if getattr(lay, "multi", False):
            t = u"The stalls stay where they are arranged."
        elif self.edit is not None:
            t = u"The placed room keeps its arrangement: Update moves the cut-off."
        elif getattr(lay.cfg, "held_wc", None) is not None:
            t = u"The WC that stands in the room is kept, so the layout stays."
        elif self.user_pins:
            t = u"Items you placed hold the layout: Arrange for me follows the direction."
        else:
            t = (u"The WC's wall is on the sewer's side.", u"The WC's wall is square to the sewer's side: the best fit here.",
                 u"The WC's wall is across the room from the sewer: the best fit here.")[L.sewer_side(lay.cfg, lay, self.hand())]
            if self.steps():
                t += u" Your placement steps are kept."
        if g is None:
            t += u" Pick the room or line to see it as it will stand."
        return t

    def start_in_room(self, room, fresh=True):
        """Create mode laid out in the selected Room, within its walls (Revit API context): the corridor wall is
        the one its door stands in, else its longest wall. fresh: with the last-used settings, else with those in the
        window. False: the room cannot be used; the window says why and shows no other layout in its place."""
        if fresh or self.edit is not None:
            self.start_new()
        else:
            self.select(None)
        self._filling = True
        try:                                    # opened on a room: for one person at a time, until you set stalls
            if fresh:
                self.c["rbSingle"].IsChecked = True
            self.c["rbPlaceRoom"].IsChecked = True
        finally:
            self._filling = False
        self.space, self.line_base, self.pick, self.user_pins, self.wc_at = None, None, None, {}, None
        self.at_room = B.eid_val(room.Id)
        why = None
        for wall in RS.corridor_walls(HOST_APP.doc, room):
            self._space_why = None
            if self._read_space(room, wall):
                self.recompute()
                self.app.say(u"Laid out in {0}, along the wall {1}: Pick room or line... to take another "
                             u"wall.".format(self.space.get("name") or u"the room",
                                             u"with its door" if self.space.get("door") else u"chosen as the corridor"))
                return True
            why = why or self._space_why
        self._space_why = None
        self.block(why or u"No straight wall to work from.")
        return False

    def block(self, why):
        """The selected room cannot be used: say why, and do not show a layout that has nothing to do with it."""
        self.space = None
        self.blocked = (u"No layout in the selected room", u"{0}  Select another room, or Arrange for me for a new "
                        u"restroom of its own size.".format(why))
        self.recompute()

    def has_work(self):
        """Something arranged here by hand that another room would let go."""
        return bool(self.mundo if self.is_multi() else self.user_pins or self.sundo)

    def follow_room(self, room, mine, ask):
        """Take the room selected in Revit (API context): the restroom the tool placed there to edit, else a layout
        within its walls. ask: the user came to Create for it, so ask before letting hand work go; else only say so."""
        rid = B.eid_val(room.Id)
        if self._busy or self.at_room == rid:
            return
        name = room.Number or u"the selected room"
        if self.has_work():
            if not ask:
                return self.app.say(u"Room {0} is selected. What you arranged here stays: click ADA Restroom in the "
                                    u"ribbon to lay out in that room.".format(name))
            self.at_room = rid
            if not forms.alert(u"Room {0} is selected. Open it here?\n\nWhat you arranged by hand in this tab is let "
                               u"go.".format(name), yes=True, no=True, title="ADA Restroom"):
                return
        self.open_room(room, mine, False)

    def open_room(self, room, mine, fresh=True):
        """The room as the model has it: a placed restroom (mine) to edit, else its walls to lay out in."""
        if mine is None:
            return self.start_in_room(room, fresh)
        if self.start_edit(mine):
            return True
        self.start_new()
        self.at_room = B.eid_val(room.Id)
        self.block(u"The position of the restroom in it can't be read back: its frame markers and finish walls are gone. "
                   u"The Check tab still checks it.")
        return False

    def room_changed(self, room):
        """The room Create works in changed in Revit (API context): its walls, its door or what stands in it. Laid out
        again when that moved anything."""
        if self._busy or self.edit is not None or self.at_room != B.eid_val(room.Id):
            return
        if self.blocked is not None:
            self.start_in_room(room, False)
            return
        was = self.space
        if was is None or B.eid_val(was["room"]) != B.eid_val(room.Id):
            return
        first = HOST_APP.doc.GetElement(was["wall"])
        walls = ([first] if first is not None else []) + list(RS.corridor_walls(HOST_APP.doc, room))
        for wall in walls:
            self._space_why = None
            if self._read_space(room, wall):
                if same_space(was, self.space):
                    self.space = was
                else:
                    self.recompute()
                return
        why, self._space_why = self._space_why, None
        self.block(why or u"No straight wall to work from.")

    def _read_space(self, room, wall):
        """Take the room as it is now (Revit API context). False: it cannot be used (the user has been told)."""
        if room is None or wall is None:
            return False
        try:
            sp = RS.read_space(HOST_APP.doc, room, wall)
        except ValueError as ex:
            self._space_why = u"{0}".format(ex)             # said in the status bar by the caller
            return False
        sp["unread"] = {}                       # side: why its wall was not read (it is not offered)
        try:                                    # which of its walls can go out, and how far
            sides = RW.read(HOST_APP.doc, room)
            sp["sides"] = {}
            for side, v, s in (("right", sp["R"], 1), ("left", sp["R"], -1), ("back", sp["Y"], 1), ("front", sp["Y"], -1)):
                on = RO.facing(sides, v.X * s, v.Y * s)
                sp["sides"][side] = on[0] if len(on) == 1 else None
                if len(on) != 1:
                    sp["unread"][side] = u"not read: {0} on that side".format(
                        u"no wall found" if not on else u"more than one wall")
        except Exception as ex:                 # not read: no wall is offered, the rest works
            sp["sides"] = dict((k, None) for k in L.MOVE_SIDES)
            why = u"{0}".format(ex).rstrip(u".") if isinstance(ex, ValueError) else u""     # a message for you
            sp["unread"] = dict((k, u"not read ({0})".format(why) if why else u"they could not be read")
                                for k in L.MOVE_SIDES)
        same_room = self.space is not None and self.space["room"] == sp["room"]
        if not same_room or not same_space(self.space, sp):     # the walls the plan moved may have been moved in Revit
            self.wall_moves = {}
        if not same_room:
            self.pick, self.user_pins, self.wc_at = None, {}, None
        self.space, self.blocked, self.at_room = sp, None, B.eid_val(room.Id)
        try:
            self._audit_room(HOST_APP.doc, room, reset_combos=not same_room)
        except Exception:
            self.audit_decisions = None
            self._dispatch(self._clear_audit)
        self._sync_enabled()
        return True

    def _plan_now(self):
        """Lay out and show at once (placing directly after the picks)."""
        self._gen += 1
        self._computing = False
        self._take(self.compute(self._inputs()))

    # -- placement steps --------------------------------------------------------------------------------
    def step_key(self, k):
        name = {"door": "cbStepDoor", "wc": "cbStepWc", "lav": "cbStepLav", "urinal": "cbStepUrinal"}[k]
        o = self.c[name].SelectedItem
        return o.Key if o is not None else ("none" if k == "urinal" else "auto")

    def steps(self):
        """The steps that are set (not Auto), as the engine takes them (L.step_templates)."""
        out = {}
        for _n, _o, k in STEP_COMBOS:
            v = self.step_key(k)
            if v not in ("auto", "none") and not (self.edit is not None and k in ("door", "wc")):
                out[k] = v
        if self.wc_at is not None and self.edit is None:
            out["wc_at"] = self.wc_at
        return out

    def set_steps(self, vals):
        """Put step values into the combos without recomputing."""
        self._filling = True
        try:
            for name, opts, k in STEP_COMBOS:
                v = vals.get(k)
                keys = [o[0] for o in opts]
                if v in keys and self.c[name].IsEnabled:
                    self.c[name].SelectedIndex = keys.index(v)
        finally:
            self._filling = False

    def by_hand(self):
        """The items the user placed."""
        return [k for k in sorted(self.user_pins) if not self.user_pins[k].get("auto")]

    def _let_go(self):
        """Another arrangement is asked for: its fixtures go where it has them, and nothing is held because of a move."""
        self.user_pins = dict((k, v) for k, v in self.user_pins.items() if k not in ("lav", "urinal") and not v.get("auto"))

    def _step_changed(self, sender, args):
        if self._filling:
            return
        self.pick = None                    # a step changed: the layouts after it re-arrange
        if sender is self.c["cbStepWc"]:
            self.wc_at = None
        self._let_go()
        self._changed(sender, args)

    def _inputs(self, steps=None, standing=None):
        """steps: other placement steps than the ones set. standing: see config."""
        mode = "optimum"
        if self.space is not None or standing is not None:
            mode = "room"
        elif self.chk("chkFitSpace"):
            mode = "space"
        elif self.edit is not None and (self.is_turned or self.chk("chkSizeLock")):
            mode = "lock"
        rt = self.room_type()
        ghost_acc = [k for k, _l, _d in ACC_CHOICES if k not in CEILING_ACC and (rt.napkin or k != "napkin")]
        cfg = self.config(standing=standing)
        steps = self.steps() if steps is None else dict(steps)
        if standing is not None or (self.space is not None and self.space["door"] is not None):
            steps.pop("door", None)
        hands = (self.hand(),) if self.edit is not None and standing is None else ("right", "left")
        allow = L.step_templates(cfg, steps, hands)
        no_match = bool(steps) and not allow
        if no_match:
            allow = L.step_templates(cfg, {}, hands)
        if (steps or self.edit is not None) and allow:
            cfg.only = frozenset(allow)
        cfg.sewer_hands = allow or None
        return {
            "cfg": cfg, "mode": mode, "pick": self.pick, "allow": allow, "no_match": no_match,
            "limits": self.wall_limits(), "unread": sorted(self.unread_walls()), "try_off": self._try_off or self._baby_off(), "space": standing or (self.clear_space() if self.space is not None else None),
            "W": self.edit.W if self.edit is not None else None, "D": self.edit.D if self.edit is not None else None,
            "along": self.length_in("tbAlong"), "deep": self.length_in("tbDeep"),
            "target": _f(self.c["tbTarget"].Text, 0.0) if self.chk("chkTarget") else None,
            "psi": _f(self.c["tbPsi"].Text, 60.0), "elev": _f(self.c["tbElev"].Text, 4.0),
            "loss": _f(self.c["tbLoss"].Text, 8.0),
            "hand": self.hand(), "user_pins": dict(self.user_pins), "ghost_acc": ghost_acc,
        }

    @staticmethod
    def compute(inp):
        cfg = inp["cfg"]
        per, best, alts, space = [], None, None, None
        new_off = None                      # (hinge side offset, sf saved) when another offset gave a smaller room
        if inp["mode"] == "lock":
            best = L.evaluate(cfg, inp["W"], inp["D"], tuple(inp["pick"])) if inp["pick"] else None
            if best is None or not best.passed:
                alt = L.fit_fixed(cfg, inp["W"], inp["D"])
                if best is None or alt.passed:
                    best = alt
        elif inp["mode"] == "room":
            space = L.room_layouts(cfg, inp["space"], inp["allow"])
            if not space:
                return {"error": u"No arrangement goes with this door and the placement steps you set."}
            best, alts = space[0], distinct(space, 5)
        elif inp["mode"] == "space":
            space = space_layouts(cfg, max(inp["along"], 30.0), max(inp["deep"], 30.0))
            best = space[0] if space else None
            alts = distinct(space, 5)
        else:
            best, per = L.optimize(cfg)
            if best is None and cfg.corridor_w and all(
                    L.corridor_blocks(cfg, s) for s in (("in", "out") if cfg.swing == "auto" else (cfg.swing,))):
                # the corridor alone fails, whatever the room: show the room that passes but for that
                best, per = L.optimize(L._relaxed(cfg, corridor_w=None, swing="in" if cfg.swing == "auto" else cfg.swing))
                per = [L.evaluate(cfg, l.W, l.D, l.tpl) for l in per]
                best = per[0] if per else None
            for off in inp.get("try_off") or ():
                cfg2 = L._relaxed(cfg, hinge_off=off)
                b2, per2 = L.optimize(cfg2)
                least = L.least_area([x for x in (b2, best) if x is not None])
                if b2 is not None and (best is None or L.rank(cfg2, b2, least) < L.rank(cfg, best, least)):
                    new_off = (off, best.area_sf - b2.area_sf if best is not None else None)
                    cfg, best, per = cfg2, b2, per2
            if best is None:
                best = L.fit_fixed(cfg, cfg.max_size, cfg.max_size)
        lay = best
        pick = tuple(inp["pick"]) if inp["pick"] else None
        if pick:
            for l in (per or space or ()):
                if tuple(l.tpl) == pick:
                    lay = l
                    break
            if lay is best and best is not None and tuple(best.tpl) != pick:
                # a layout from a fix (e.g. the other door swing) that the search did not keep
                if inp["mode"] == "optimum":
                    lay = L._template_best(cfg, pick) or L.evaluate(cfg, best.W, best.D, pick)
                else:
                    lay = L.evaluate(cfg, best.W, best.D, pick)
        if inp["mode"] == "room":           # what stands in the room, as this layout's frame has it
            cfg = lay.cfg
        if alts is None:
            alts = [best] + L.alternatives(cfg, best, per, 4) if per else [best]
        if pick and all(tuple(a.tpl) != pick for a in alts if a is not None):
            alts.append(lay)
        if lay is not None:
            hand = cfg.hand if inp["mode"] == "room" else hand_for(inp["allow"], lay.tpl, inp["hand"])
            if inp["mode"] != "room" and not inp["user_pins"]:
                hand = L.sewer_hand(cfg, lay, L.hands_of(cfg, lay.tpl), hand)
            inp = dict(inp, hand=hand)
        if inp["user_pins"] and lay is not None:
            cfg_p = with_user_pins(cfg, lay, inp["hand"], inp["user_pins"])
            here = L.evaluate(cfg_p, lay.W, lay.D, lay.tpl)
            sized = L._template_best(cfg_p, lay.tpl) if inp["mode"] == "optimum" and not here.passed else None
            # your choices set the size: the smallest room where they pass (else this size, failing)
            lay = sized if sized is not None else here
        try:
            later = inp.get("fixes") == "later" and lay is not None and not lay.passed      # shown first, see recompute
            fixes = find_fixes(lay, inp) if (lay is not None and not lay.passed and not later) else []
        except Exception:
            fixes = [dict(label=u"Could not work out fixes", detail=traceback.format_exc(), action=None,
                          payload=None, left=-1)]
        try:
            ghosts = ghost_insts(lay, inp["ghost_acc"])
        except Exception:
            ghosts = []
        why = L.explain(cfg, lay) if (lay.passed and inp["mode"] == "optimum") else []
        target = None
        if inp["target"] and inp["mode"] == "optimum":
            free = L._relaxed(cfg, sewer=None)              # the area counts from the smallest room there is
            target = L.target_report(free, inp["target"], L.optimize(free)[0] or best if cfg.sewer else best)
        calc = P.calculate(L.plumbing_loads(lay), inp["psi"], inp["elev"], inp["loss"])
        return {"cfg": cfg, "lay": lay, "best": best, "alts": alts, "why": why, "target": target, "calc": calc,
                "ghosts": ghosts, "mode": inp["mode"], "fixes": fixes, "fixes_for": inp if later else None, "hand": inp["hand"], "allow": inp["allow"],
                "no_match": inp.get("no_match"), "new_off": new_off}

    def _stale_done(self):
        """A step in the background came back after something newer: the bar stops unless that one is still at work."""
        if not self._computing:
            self.app.worked()

    def recompute(self):
        """Run the layout engine off the UI thread; the newest request wins. A multi-user room is not re-planned:
        its arrangement takes the new settings (multitab.m_recompute)."""
        if self.is_multi():
            return self.m_recompute()
        self._m_panels(False)
        if self.blocked is not None:            # the room selected cannot be used: nothing else in its place
            self._gen += 1
            self._computing = False
            self._no_layout(*self.blocked)
            self._sync_enabled()
            self.c["btnPlace"].IsEnabled = not self._busy
            self.app.worked()
            return self.app.say(self.blocked[1], SV.WARN)
        self._note_change()
        try:
            inp = dict(self._inputs(), fixes="later")
        except Exception:
            return
        self._gen += 1
        gen = self._gen
        self._computing = True
        self.c["btnPlace"].IsEnabled = False
        self.app.working(u"Computing layout…")

        def work():
            try:
                res, err = self.compute(inp), None
            except Exception:
                res, err = None, traceback.format_exc()

            def apply():
                if gen != self._gen:
                    return self._stale_done()
                self._computing = False
                self.app.worked()
                if err is not None:
                    return self._no_layout(u"Layout error", err)
                self._take(res)
                self.c["btnPlace"].IsEnabled = not self._busy and (self.layout is not None or self.chk("rbPlaceRoom"))
                if res.get("fixes_for") is not None:
                    self.app.working(u"Looking for what would make it pass…", keep=True)
            self.w.Dispatcher.BeginInvoke(Action(apply))
            later = res.get("fixes_for") if res is not None else None
            if later is None or gen != self._gen:
                return
            try:                                # the layout is on screen: now what would make it pass
                fixes = find_fixes(res["lay"], later)
            except Exception:
                fixes = [dict(label=u"Could not work out fixes", detail=traceback.format_exc(), action=None,
                              payload=None, left=-1)]

            def show():
                if gen == self._gen and self.res is res:
                    res["fixes"], res["fixes_for"] = fixes, None
                    self.app.worked()
                    self._show_fixes()
                else:
                    self._stale_done()
            self.w.Dispatcher.BeginInvoke(Action(show))
        th = Thread(ThreadStart(work))
        th.IsBackground = True
        th.Start()

    # -- undo (single-user rooms; a multi-user room keeps its own, multitab.m_undo) --------------------------
    def _arrangement(self):
        """What Undo brings back: the steps, the items placed by hand, the layout picked, what is in the room, the
        size held and the door's offset."""
        fit = self.chk("chkFitSpace")
        return {"steps": dict((k, self.step_key(k)) for _n, _o, k in STEP_COMBOS),
                "pins": copy.deepcopy(self.user_pins), "pick": self.pick, "wc_at": self.wc_at,
                "walls": dict(self.wall_moves), "stand": self._standing(),
                "acc": dict((k, bool(cb.IsChecked)) for k, cb in self.acc_boxes.items()),
                "size": (self.c["tbAlong"].Text, self.c["tbDeep"].Text) if fit else None,
                "hinge": self.c["tbHingeOff"].Text, "flow": self.flow_world,
                "flow_lead": list(self.flow_lead)}

    def _standing(self):
        """What the placed restroom is edited as: (info, reading, review, its arrangement, WC in another corner)."""
        if self.edit is None:
            return None
        return self.edit, self.reading, self.review, tuple(self.store.get("tpl") or ()), self.is_turned, self.hand()

    def _stand(self, was):
        if was is not None:
            self.edit, self.reading, self.review, tpl, self.is_turned, hand = was
            self.set_hand(hand)
            self.store["tpl"] = list(tpl) or None
            self.set_edit_text()

    def _turn(self, new, hand):
        """The placed restroom's WC goes to the corner it has in `new`: the same room in that layout's frame. Update
        builds it there (edit.update); what stands in the room and is yours keeps its place."""
        lay = self.layout
        to_old = L.turned(lay, self.hand(), new, hand)
        to_new = L.inverse(to_old)
        t, (o, U, V) = self.edit.t, self.edit.frame
        (ou, ov), (au, av), (bu, bv) = to_old(-t, -t), to_old(1.0 - t, -t), to_old(-t, 1.0 - t)
        info = copy.copy(self.edit)

        def vec(a, b):
            return U * a + V * b
        info.frame = (o + vec((ou + t) / 12.0, (ov + t) / 12.0), vec(au - ou, av - ov), vec(bu - ou, bv - ov))
        info.W, info.D = new.W, new.D
        rd = copy.copy(self.reading)
        if rd is not None:
            def moved(x):
                y = copy.copy(x)
                y.box = L.box_map(to_new, x.box)
                return y
            rd.extra = [moved(x) for x in rd.extra]
            rd.mine = dict((k, moved(x)) for k, x in rd.mine.items())
        rv = self.review
        if rv is not None:              # what the tool placed goes with the new corner; yours stays
            own = set(rd.mine) if rd is not None else set()
            walls0, walls1 = view_walls(lay, self.hand()), view_walls(new, hand)
            pins = {}
            for k, p in rv["pins"].items():
                if k in own:
                    w, start, sign, _n = walls1[walls0["canon"][p["wall"]]]
                    pins[k] = dict(p, wall=w, along=round((view_offset(walls0, p["wall"], p["along"]) - start) * sign, 2))
            rv = dict(rv, pins=pins, keep=dict((k, i) for k, i in rv["keep"].items() if k in own))
        self.edit, self.reading, self.review, self.is_turned = info, rd, rv, True
        self.store["tpl"] = list(new.tpl)
        self.set_hand(hand)
        self.set_edit_text()
        self._sync_enabled()

    def _note_change(self):
        """A new arrangement is about to be laid out: keep the one before. Another room starts afresh."""
        now = self._arrangement()
        where = (None if self.space is None else id(self.space), self.room_type().Key)
        if self._now is not None and self._now[0] == where:
            if now != self._now[1]:
                self.sundo.append(dict(self._now[1], hand=self.hand()))     # the way round it was shown
                del self.sundo[:-MT.UNDO_MAX]
        else:
            self.sundo = []
        self._now = (where, now)

    def undo(self):
        """Back one change."""
        if self.is_multi():
            return self.m_undo()
        if not self.sundo or self._now is None:
            return
        was = self.sundo.pop()
        self.set_steps(was["steps"])
        self.user_pins, self.pick, self.wc_at = copy.deepcopy(was["pins"]), was["pick"], was["wc_at"]
        self._walk, self.wall_moves = None, dict(was["walls"])
        self.set_hand(was["hand"])
        self._stand(was.get("stand"))
        self.flow_world, self._sewer_held = was["flow"], None
        self.flow_lead = list(was.get("flow_lead") or [])
        self.compass.set(None if self.flow_world is None else FL.to_view(self.flow_world, *PV.VIEW))
        self._filling = True
        try:
            for k, on in was["acc"].items():
                self.acc_boxes[k].IsChecked = on
            self.c["chkFitSpace"].IsChecked = was["size"] is not None
            if was["size"] is not None:
                self.c["tbAlong"].Text, self.c["tbDeep"].Text = was["size"]
            self.c["tbHingeOff"].Text = was["hinge"]
        finally:
            self._filling = False
        self._try_off = ()
        self._now = (self._now[0], self._arrangement())
        self._sync_enabled()
        self.recompute()
        self.app.say(u"Undone.")

    def _no_layout(self, head, text):
        """Nothing to show: the plan and the checks of the layout before do not stay up as if they were this one's."""
        c = self.c
        self.layout, self.sel_key = None, None
        c["txtHeadline"].Text, c["txtSub"].Text, c["txtChecks"].Text = head, text, u""
        c["pnlChecks"].Children.Clear()
        c["pnlThemes"].Children.Clear()
        c["pnlFix"].Visibility = Visibility.Collapsed
        self._panel(None)
        self.plan.show(None)

    def show_size(self, along, deep):
        """Not held: the size fields say the size it is, so ticking Hold holds this one."""
        if self.chk("chkFitSpace"):
            return
        filling, self._filling = self._filling, True
        try:
            self.c["tbAlong"].Text = self.format_length(along)
            self.c["tbDeep"].Text = self.format_length(deep)
        finally:
            self._filling = filling

    def _take(self, res):
        """Show a computed layout."""
        if res.get("error"):
            self._no_layout(u"No layout", res["error"])
            return self.app.say(res["error"], SV.WARN)
        self.layout, self.best, self.calc = res["lay"], res["best"], res["calc"]
        self.ghosts = res.get("ghosts") or []
        self.res = res
        self.set_hand(res.get("hand"))
        self.take_offset(res)
        try:
            self._refresh_fam_rows()
        except Exception:
            pass
        try:
            self._show()
            self._say_moved()
        except Exception:
            self.layout = None
            self.c["txtHeadline"].Text = u"Display error"
            self.c["txtSub"].Text = traceback.format_exc()

    def _new_standards(self):
        """Show the new product names in the lists (the options are the same objects)."""
        filling, self._filling = self._filling, True
        try:
            for k in ("cbWC", "cbLav", "cbUrinal"):
                i = self.c[k].SelectedIndex
                self.c[k].Items.Refresh()
                self.c[k].SelectedIndex = -1
                self.c[k].SelectedIndex = i
            self._sym_cache.clear()
            self._fam_rows_key = None
        finally:
            self._filling = filling

    # -- family substitutes -------------------------------------------------
    def _symbols(self, bic):
        if bic not in self._sym_cache:
            self._sym_cache[bic] = list(FilteredElementCollector(self.doc).OfCategory(bic).OfClass(FamilySymbol))
        return self._sym_cache[bic]

    def _candidates(self, odi_name):
        sp = self.specs.get(odi_name)
        cats = [F.BIC[sp.cat]] if sp is not None else []
        for bic in (BuiltInCategory.OST_SpecialityEquipment, BuiltInCategory.OST_GenericModel):
            if bic not in cats:
                cats.append(bic)
        std = ST.current().get(odi_name)
        out, seen = [C.Option("odi", u"Your standard: {0}".format(ST.title(std)) if std else u"ODI generated (default)",
                              symbol=None)], set()
        for bic in cats:
            rows = []
            for s in self._symbols(bic):
                if s.FamilyName in self.specs:
                    continue                      # other generated ODI families
                key = u"{0} : {1}".format(s.FamilyName, B.elem_name(s))
                if key in seen:
                    continue
                seen.add(key)
                cat = s.Category.Name if s.Category is not None else u""
                rows.append(C.Option(key, u"{0}   [{1}]".format(key, cat), symbol=s))
            rows.sort(key=lambda o: o.Label.lower())
            out.extend(rows)
        return out

    def _refresh_fam_rows(self):
        lay = self.layout
        if lay is None:
            return
        names = sorted(set(it.family for it in lay.items if it.family))
        key = tuple(names)
        if key == self._fam_rows_key:
            return
        self._fam_rows_key = key
        panel = self.c["famPanel"]
        panel.Children.Clear()
        self.fam_combos = {}
        for n in names:
            g = Grid()
            g.Margin = Thickness(0, 0, 0, 4)
            c0, c1 = ColumnDefinition(), ColumnDefinition()
            c0.Width = GridLength(150.0)
            g.ColumnDefinitions.Add(c0)
            g.ColumnDefinitions.Add(c1)
            tb = TextBlock()
            tb.Text = n.replace("ODI - ", "")
            tb.TextWrapping = TextWrapping.Wrap
            tb.VerticalAlignment = VerticalAlignment.Center
            cb = ComboBox()
            cb.DisplayMemberPath = "Label"
            opts = self._candidates(n)
            cb.ItemsSource = opts
            idx = 0
            want = self.fam_sel.get(n)
            for i, o in enumerate(opts):
                if o.Key == want:
                    idx = i
            cb.SelectedIndex = idx
            cb.Tag = n
            cb.SelectionChanged += self._fam_picked
            Grid.SetColumn(cb, 1)
            g.Children.Add(tb)
            g.Children.Add(cb)
            panel.Children.Add(g)
            self.fam_combos[n] = cb

    def _fam_picked(self, sender, args):
        o = sender.SelectedItem
        if o is None:
            return
        if o.Key == "odi":
            self.fam_sel.pop(sender.Tag, None)
        else:
            self.fam_sel[sender.Tag] = o.Key

    def substitutes(self):
        """{ODI family name: FamilySymbol} for the items set to a project family (when enabled)."""
        if not self.chk("chkShowFams"):
            return {}
        out = {}
        for n, cb in self.fam_combos.items():
            o = cb.SelectedItem
            if o is not None and getattr(o, "symbol", None) is not None:
                out[n] = o.symbol
        return out

    # -- results -------------------------------------------------------------
    def _line(self, text, color=None, bold=False):
        tb = TextBlock()
        tb.Text = text
        tb.TextWrapping = TextWrapping.Wrap
        tb.MaxWidth = 296
        if color is None:
            tb.SetResourceReference(TextBlock.ForegroundProperty, "KitText")
        elif color == "grey":
            tb.SetResourceReference(TextBlock.ForegroundProperty, "KitTextLight")
        elif isinstance(color, str):                    # a severity
            tb.Foreground = UT.sev_brush(color, UT.is_dark(self.w))
        else:
            tb.Foreground = color
        if bold:
            tb.FontWeight = FontWeights.SemiBold
        return tb

    def _show(self):
        lay, c, res = self.layout, self.c, self.res
        dark = UT.is_dark(self.w)
        green, red, amber = (UT.sev_brush(x, dark) for x in (SV.OK, SV.FAIL, SV.WARN))
        grey = self.w.FindResource("KitTextLight")
        along, deep = L.user_dims(lay)
        c["txtHeadline"].Text = u"{0}{1} along the corridor x {2} deep  ·  {3:.1f} sf".format(
            u"Edit: " if self.edit is not None else (
                u"Room {0}: ".format(self.space["name"]) if self.space is not None and self.space.get("name") else u""),
            C.fmt_ft_in(along), C.fmt_ft_in(deep), lay.area_sf)
        if self.space is not None and self.wall_moves:
            c["txtHeadline"].Text += u"  ·  " + self.moves_text(self.wall_moves) + u" out"
        t = self.sel("cbWallFinish").thickness
        c["txtSub"].Text = u"{0}.  Clear inside the finishes; with {1:g}\" finish walls the base-wall box is {2} x {3}.".format(
            lay.short()[:1].upper() + lay.short()[1:], t, C.fmt_ft_in(along + 2 * t), C.fmt_ft_in(deep + 2 * t))
        if self.by_hand():
            c["txtSub"].Text += u"  Placed by you: " + u", ".join(_role_label(k) for k in self.by_hand()) + u"."

        rt = {"men": u"Men", "women": u"Women"}.get(self.room_type().Key, u"Unisex / family")
        c["txtRoomName"].Text = u"Restroom: {0}, single-user".format(rt)
        c["txtRoomHead"].Text = u"{0} x {1} clear  ·  {2:.1f} sf  ·  {3}{4}".format(
            C.fmt_ft_in(along), C.fmt_ft_in(deep), lay.area_sf,
            {"optimum": u"smallest that passes" if self._is_smallest() else u"the WC's wall toward the sewer", "space": u"size held", "room": u"the room you picked", "lock": u"built size"}.get(res.get("mode"), u""),
            u"  ·  your steps" if self.steps() else u"")
        self._show_steps()

        c["lbWhy"].Items.Clear()
        for s in res["why"] or [u"Size given (built size or the space you entered)." if lay.passed else
                                u"Not compliant at this size - see the checks."]:
            c["lbWhy"].Items.Add(self._line(u"• " + s, grey))

        rep = res["target"]
        c["pnlTarget"].Visibility = Visibility.Visible if rep else Visibility.Collapsed
        c["lbTarget"].Items.Clear()
        if rep:
            for i, s in enumerate(rep["lines"]):
                c["lbTarget"].Items.Add(self._line(s, (green if rep["fits"] else amber) if i == 0 else None, i == 0))

        c["btnMUndo"].IsEnabled = bool(self.sundo)
        self._show_themes()
        self._mark_presets()
        self._show_fixes()
        self.show_size(along, deep)

        fails = lay.failures
        c["txtChecks"].Text = SV.headline(lay.checks) + (u"  " + fails[0].text if fails else u"")
        c["txtChecks"].Foreground = UT.sev_brush(SV.worst(lay.checks), dark)
        UC.fill(self.w, c["pnlChecks"], lay.checks, on_pick=self._check_picked)

        # Door swing note (step 1): why the door swings the way it does
        blocks = L.corridor_blocks(lay.cfg, "out")
        if lay.swing == "in" and self.swing() == "auto":
            note = u"Swings in (complies, ADA 603.2.3)."
            if not blocks:
                outs = [a for a in res["alts"] if a is not None and a.swing == "out" and a.passed]
                if outs:
                    note += u" Out-swing would save {0:.1f} sf.".format(lay.area_sf - min(o.area_sf for o in outs))
            else:
                note += u" Out-swing is not possible here: " + blocks[0].text
        elif lay.swing == "out":
            note = u"Swings out." + (u" Corridor violation: " + blocks[0].text if blocks else u" The corridor checks are met.")
        else:
            note = u"Swings in."
        c["txtSwingNote"].Text = note
        c["txtHingeNote"].Text = hinge_note(lay)
        c["txtSwingNote"].Foreground = red if (lay.swing == "out" and blocks) else grey

        c["lbPlumbing"].Items.Clear()
        for s in P.summary_lines(self.calc):
            c["lbPlumbing"].Items.Add(self._line(s))
        for s in self.calc["notes"]:
            c["lbPlumbing"].Items.Add(self._line(u"• " + s, grey))
        c["lbNotes"].Items.Clear()
        for s in finish_notes(lay, self):
            c["lbNotes"].Items.Add(self._line(s))
        if self.edit is not None and self.edit.W is not None:
            dw, dd = lay.W - self.edit.W, lay.D - self.edit.D
            if abs(dw) > 0.01 or abs(dd) > 0.01:
                c["lbWhy"].Items.Insert(0, self._line(
                    u"Size change from the placed room: {0:+.1f}\" x {1:+.1f}\". {2}".format(
                        dw, dd, u"Walls past the room move to suit." if self.chk("chkMoveWalls") else
                        u"Walls stay where they are - check the room still fits."), amber))
        self.app.say((u"Ready. Set the placement steps above, then click any item or wall to adjust it."
                                 if lay.passed else
                                 u"{0} to fix (red in the plan) - see How to pass, or place it for study.".format(len(fails))),
                     None if lay.passed else SV.FAIL)
        if res.get("new_off"):
            off, saved = res["new_off"]
            self.app.say(u"Hinge side offset set to {0} so the baby station folds behind the door{1}.".format(
                C.fmt_ft_in(off), u": {0:.1f} sf smaller".format(saved) if saved and saved > 0.05 else u""))
        if res.get("no_match"):
            self.app.say((u"No layout keeps all four steps - showing the best without them. Set a step "
                                     u"back to Auto."))
        self._draw()

    def _is_smallest(self):
        """The best layout is also the smallest of those offered (with a direction for the sewer it may not be)."""
        best = self.res["best"]
        return best is None or not best.cfg.sewer or all(
            a is None or not a.passed or a.area_sf > best.area_sf - 0.05 for a in self.res["alts"])

    def _show_steps(self):
        """Under each step: what the layout has there now (what Auto chose, or that your choice holds)."""
        c, lay = self.c, self.layout
        now = layout_steps(lay, self.hand())
        for name, opts, k in STEP_COMBOS:
            label = dict(opts).get(now.get(k), u"")
            tb = c[{"door": "txtStepDoor", "wc": "txtStepWc", "lav": "txtStepLav", "urinal": "txtStepUrinal"}[k]]
            chosen = self.step_key(k)
            if k == "urinal" and chosen == "none":
                tb.Text = u"No urinal" if self.room_type().urinal else u"Men's rooms only"
            elif self.edit is not None and k in ("door", "wc"):
                tb.Text = u"As built: " + label.lower().replace(u"wc", u"WC")
            elif chosen in ("auto",):
                tb.Text = u"Auto: " + label.lower().replace(u"wc", u"WC") if label else u" "
            else:
                tb.Text = u"Set" if now.get(k) == chosen else u"Now: " + label.lower().replace(u"wc", u"WC")

    # -- theme chips (layouts) and presets (whole sets of choices at once) --------------------------
    def _chip(self, panel, text, tip, on, handler, tag=None):
        b = Button()
        b.Content = text
        b.ToolTip = tip
        b.Tag = tag
        b.Style = self.w.FindResource("Chip")
        if on:                                          # the layout in use
            b.SetResourceReference(Button.BorderBrushProperty, "KitPrimary")
            b.BorderThickness = Thickness(2)
            b.FontWeight = FontWeights.SemiBold
        b.Click += handler
        panel.Children.Add(b)
        return b

    def _show_themes(self):
        panel = self.c["pnlThemes"]
        panel.Children.Clear()
        res, lay = self.res, self.layout
        best = res["best"]
        seen = set()
        for a in res["alts"]:
            if a is None or tuple(a.tpl) in seen:
                continue
            seen.add(tuple(a.tpl))
            d = a.area_sf - best.area_sf if best is not None else 0.0
            if a is best:
                txt = chip_label(a) + (u"  ·  best fit" if self.res.get("mode") != "optimum" else
                                       u"  ·  smallest" if self._is_smallest() else u"  ·  toward the sewer")
            else:
                txt = chip_label(a) + (u"  ·  {0:+.1f} sf".format(d) if abs(d) >= 0.05 else u"")
            if not a.passed:
                txt += u"  ✗"
            tip = u"{0}\n{1}".format(a.describe(), u"passes every check" if a.passed else
                                     u"fails: " + u"; ".join(x.text for x in a.failures[:3]))
            self._chip(panel, txt, tip, tuple(a.tpl) == tuple(lay.tpl), self._theme_clicked, tuple(a.tpl))

    # -- how to pass ------------------------------------------------------------------------------------
    def _show_fixes(self):
        c, lay = self.c, self.layout
        sp = c["spFixes"]
        sp.Children.Clear()
        if lay is None or lay.passed:
            c["pnlFix"].Visibility = Visibility.Collapsed
            return
        c["pnlFix"].Visibility = Visibility.Visible
        n = len(lay.failures)
        fixes = self.res.get("fixes") or []
        c["txtFixHead"].Text = u"How to pass  ({0} check{1} fail{2})".format(n, u"" if n == 1 else u"s",
                                                                          u"s" if n == 1 else u"")
        for x in lay.failures[:3]:
            sp.Children.Add(self._line(SV.mark(SV.FAIL) + u" " + x.text, SV.FAIL))
        if self.res.get("fixes_for") is not None:
            sp.Children.Add(self._line(u"Looking for the least change that makes it pass…", "grey"))
            return
        hints = [f for f in fixes if f["action"] == "hint"]
        fixes = [f for f in fixes if f["action"] != "hint"]
        self._held_walls(sp, fixes)
        for f in hints:                         # what would pass with a wall that cannot be moved from here
            sp.Children.Add(self._line(u"It passes with {0} out: move it in Revit, then pick the room again.".format(
                self.moves_text(f["payload"])), "grey"))
        if not fixes:
            sp.Children.Add(self._line(nothing_passes(self.wall_limits(), self.wall_name) if self.space is not None else
                u"No single change makes it pass here: free the size (Size), pick another layout above, or leave "
                u"something out.", "grey"))
            return
        sp.Children.Add(self._line(u"Tested fixes (click to apply):", None, True))
        for f in fixes:
            if f["action"] == "walls":              # named as the model has them
                f["label"] = u"Move {0} out{1}".format(self.moves_text(f["payload"][0]), u"" if not f["payload"][1] else
                                                       u", steps back to Auto")
            sp.Children.Add(self._fix_button(f["label"], f["detail"], f["left"], f, self._fix_clicked))

    def _held_walls(self, sp, fixes):
        """Under How to pass: why a wall of the room is not offered."""
        unread = self.unread_walls() if self.space is not None else {}
        if len(unread) == len(L.MOVE_SIDES) and len(set(unread.values())) == 1:
            sp.Children.Add(self._line(u"The room's walls stay where they are: {0}.".format(list(unread.values())[0]),
                                       "grey"))
            unread = dict((k, None) for k in unread)
        for side in L.MOVE_SIDES if self.space is not None else ():
            s = (self.space.get("sides") or {}).get(side)
            if side in unread:
                if unread[side] is None:
                    continue
                sp.Children.Add(self._line(u"{0}: stays, {1}.".format(self.wall_name(side)[4:].capitalize(), unread[side]),
                                           "grey"))
            elif s is not None and not any(f["action"] == "walls" and side in f["payload"][0] for f in fixes) and (
                    s.fixed or (s.why and s.limit is not None and s.limit * 12.0 < L.MOVE_MAX)):
                sp.Children.Add(self._line(u"{0}: {1}.".format(s.label, s.fixed or s.why), "grey"))

    def _fix_button(self, label, detail, left, tag, click):
        """One offer under How to pass: what it does, and how many checks then still fail (left)."""
        b = Button()
        b.HorizontalContentAlignment = System.Windows.HorizontalAlignment.Stretch
        b.Margin = Thickness(0, 2, 0, 0)
        b.Padding = Thickness(6, 3, 6, 3)
        b.SetResourceReference(Button.BackgroundProperty, "KitPanel")
        tb = TextBlock()
        tb.TextWrapping = TextWrapping.Wrap
        tb.Text = label
        tb.FontWeight = FontWeights.SemiBold
        sub = TextBlock()
        sub.TextWrapping = TextWrapping.Wrap
        sub.Text = detail
        sub.FontSize = 11
        sub.Foreground = UT.sev_brush(SV.OK if left == 0 else SV.WARN, UT.is_dark(self.w))
        box = System.Windows.Controls.StackPanel()
        box.Children.Add(tb)
        box.Children.Add(sub)
        b.Content = box
        b.Tag = tag
        b.Click += click
        return b

    def _fix_clicked(self, sender, args):
        f = sender.Tag
        act, val = f["action"], f["payload"]
        c = self.c
        if act == "size":
            self._filling = True
            try:
                c["tbAlong"].Text = self.format_length(val[0])
                c["tbDeep"].Text = self.format_length(val[1])
                c["chkFitSpace"].IsChecked = True
            finally:
                self._filling = False
            self.pick = tuple(self.layout.tpl)
            self._sync_enabled()
        elif act == "unpin":
            self.user_pins.pop(val, None)
        elif act == "drop":
            box = self.acc_boxes.get(val)
            if val == "urinal":
                self.set_steps({"urinal": "none"})
            elif box is not None:
                self._filling = True
                box.IsChecked = False
                self._filling = False
            if self.space is not None:
                self.pick = None
        elif act == "tpl":
            self.pick = tuple(val)
            self._let_go()
        elif act in ("again", "free", "walls"):     # laid out afresh; what was placed by hand gives way
            self.pick, self.user_pins = None, dict((k, dict(p, soft=True)) for k, p in self.user_pins.items()
                                                   if act == "walls" and k not in ("lav", "urinal") and not p.get("auto"))
            moves = {} if act != "walls" else val[0]
            if act == "free" or (act == "walls" and val[1]):
                self.wc_at = None
                self.set_steps({"door": "auto", "wc": "auto", "lav": "auto",
                                "urinal": "none" if self.step_key("urinal") in (None, "none") else "auto"})
            for k, i in moves.items():
                self.wall_moves[k] = self.wall_moves.get(k, 0) + i
        else:
            return
        self.app.say(u"Applied: " + f["label"])
        self.recompute()

    def _theme_clicked(self, sender, args):
        """A layout chip sets all four steps to that layout (and picks it exactly)."""
        tpl = tuple(sender.Tag)
        hand = hand_for((self.res or {}).get("allow") or {}, tpl, self.hand())
        lay = None
        for a in (self.res or {}).get("alts") or ():
            if a is not None and tuple(a.tpl) == tpl:
                lay = a
        if lay is not None:
            st = layout_steps(lay, hand)
            if self.room_type().urinal and self.step_key("urinal") == "none":
                st.pop("urinal", None)
            self.set_steps(st)
        self.pick = tpl
        self._let_go()
        self.recompute()

    def _build_presets(self):
        panel = self.c["pnlPresets"]
        panel.Children.Clear()
        self.preset_btns = {}
        for key, text, tip in (("unisex", u"Unisex / family", u"Single-user room for anyone"),
                               ("men", u"Men", u"Single-user men's room; a urinal can be added"),
                               ("women", u"Women", u"Single-user women's room, with napkin disposal"),
                               ("basic", u"Basic accessories", u"Mirror, soap, paper towels, hook, switch, GFCI, sign"),
                               ("full", u"Full commercial kit", u"Every accessory: dryer, baby station, seat covers, "
                                                               u"vertical bar, strobe, emergency light…")):
            self.preset_btns[key] = self._chip(panel, text, tip, False, self._preset_clicked, key)

    def _mark_presets(self):
        on = {self.room_type().Key}
        acc = set(k for k, cb in self.acc_boxes.items() if cb.IsChecked)
        if acc and acc <= set(BASIC_ACC) | {"napkin"}:
            on.add("basic")
        if all(cb.IsChecked or not cb.IsEnabled for k, cb in self.acc_boxes.items()):
            on.add("full")
        for k, b in self.preset_btns.items():
            b.SetResourceReference(Button.BorderBrushProperty, "KitPrimary" if k in on else "KitLine")
            b.BorderThickness = Thickness(2 if k in on else 1)
            b.FontWeight = FontWeights.SemiBold if k in on else FontWeights.Normal

    def _preset_clicked(self, sender, args):
        k = sender.Tag
        c = self.c
        self._filling = True
        try:
            if k in ("unisex", "men", "women"):
                c[{"unisex": "rbUnisex", "men": "rbMen", "women": "rbWomen"}[k]].IsChecked = True
            elif k == "basic":
                for key, cb in self.acc_boxes.items():
                    cb.IsChecked = key in BASIC_ACC or key == "napkin"
            elif k == "full":
                for cb in self.acc_boxes.values():
                    cb.IsChecked = True
        finally:
            self._filling = False
        self.pick = None
        self._changed(None, None)

    # -- plan (seen from the corridor: corridor at the bottom), same drawing as the Check tab ---------
    def plan_data(self):
        lay = self.layout
        if lay is None:
            return None
        if getattr(lay, "multi", False):
            return self.m_plan_data()
        f, Wx, Dy = L.view(lay, self.hand())
        g = self.world_map(lay)
        if g is not None:
            f = PV.as_in_view(g)
        sc = L.scene_of(lay)
        sc.turning = lay.turning
        cfg = lay.cfg
        ft = self.sel("cbWallFinish").thickness if self.sel("cbWallFinish") is not None else 0.0
        bw = self.sel("cbBaseWall")
        base_t = (bw.wall_type.Width * 12.0 if (bw is not None and getattr(bw, "wall_type", None) is not None)
                  else _f(self.c["tbPartition"].Text, B.DEFAULT_PARTITION_IN))
        corridor = {"depth": cfg.corridor_w, "rays": (),
                    "label": u"CORRIDOR " + (C.fmt_ft_in(cfg.corridor_w) if cfg.corridor_w else u"(width?)")}
        ceiling = [(it.u, it.v, it.key) for it in lay.items if it.plane == "ceiling"]
        note = u"Side walls shared with the next rooms" if cfg.row else None
        ceiling += [(it.u, it.v, it.key) for it in lay.items if it.plane == "floor"]
        drain, how = self.drain_plan(lay, sc, g, f, ft + base_t / 2.0)
        self.compass.note(how)
        return PV.PlanData(sc, f, wall_t=ft + base_t, corridor=corridor, checks=lay.checks, ceiling=ceiling,
                           note=note, ghosts=self.ghosts, walls=True, moved=self._moved_walls(lay),
                           unknown=[(i.body, None) for i in sc.insts if i.other], drain=drain,
                           view_note=u"As in the Revit view" if g is not None else
                           u"Seen from the corridor: pick the room or the line to see it as in Revit")

    def _moved_walls(self, lay):
        """[(one end, other end, text)] of the walls the plan has moved out: where they stand now, (u, v)."""
        out = []
        if self.space is None or not self.wall_moves:
            return out
        vm = view_walls(lay, self.hand())
        for side, i in self.wall_moves.items():
            w, _s, _g, Lw = vm["door" if side == "front" else side]
            out.append((L.wall_point(w, 0.0, i, lay.W, lay.D), L.wall_point(w, Lw, i, lay.W, lay.D),
                        u"stands here: out " + C.fmt_ft_in(i)))
        return out

    def _draw(self):
        data = self.plan_data()
        if data is None:
            return
        if getattr(self.layout, "multi", False):
            self.plan.show(data, self.m_mates(self.sel_key))
            return
        keys = set(i.key for i in data.scene.insts) | set(g.key for g in data.ghosts)
        k = self.sel_key
        if k is not None and k not in keys and k != "door" and not k.startswith("wall:"):
            self.sel_key = None
        self.plan.show(data, [self.sel_key] if self.sel_key else [])
        self.show_selected(data)

    def select(self, key):
        """Select an item key / "door" / "wall:<w>" (None: the room) and show its context panel."""
        if getattr(self.layout, "multi", False):
            self.sel_key = MS_.owner(key) if key else None
            self.plan.select(self.m_mates(self.sel_key))
            self._m_selected()
            return
        if key != self.sel_key:
            self._walk = None
        self.sel_key = key
        self.plan.select([key] if key else [])
        self.show_selected(self.plan.data)

    def _plan_clicked(self, sel_id):
        if sel_id == PV.BESIDE:                  # the other room of a mirrored pair: arrange that one
            self.c["rbWomen" if self.m_sex() == "men" else "rbMen"].IsChecked = True
            return
        if getattr(self.layout, "multi", False):
            o = MS_.owner(sel_id) if sel_id else None
            self.select(None if o == self.sel_key else o)
        else:
            self.select(None if sel_id == self.sel_key else sel_id)
        self._sel_tab()

    def _sel_tab(self):
        """What is clicked in the plan, its properties come forward (the Selection tab: its offset, type, wall); with
        nothing selected, the tab you were on comes back."""
        try:
            tabs, sel = self.app.FindName("tabsCreate"), self.app.FindName("tabCrSel")
            if tabs is None or sel is None:
                return
            if self.sel_key is not None:
                if not sel.IsSelected:
                    self._tab_was = tabs.SelectedItem
                    sel.IsSelected = True
            elif getattr(self, "_tab_was", None) is not None and sel.IsSelected:
                self._tab_was.IsSelected = True
                self._tab_was = None
        except Exception:
            pass

    def show_selected(self, data):
        c = self.c
        key = self.sel_key
        lay = self.layout
        if getattr(lay, "multi", False):
            return self._m_selected()
        c["pnlSelChecks"].Children.Clear()
        if key is None or lay is None or data is None:
            self._panel(None)
            return
        if key.startswith("wall:"):
            self._panel("wall")
            self.show_wall(key[5:])
            return
        self._panel("item")
        self._filling = True
        try:
            self._item_controls(key)
        finally:
            self._filling = False
        ghost = None
        if key == "door":
            d = lay.door
            c["txtSelName"].Text = u"Door"
            c["txtSelKind"].Text = u"In the {0} wall, swings {1}".format(d["wall"], d["swing"])
            c["txtSelDims"].Text = u'Leaf {0}, clear {1:g}"'.format(C.fmt_ft_in(d["leaf"]), round(d["clear"], 1))
            c["txtSelZones"].Text = u"Clearance: maneuvering, {0} side".format(u"pull" if d["swing"] == "in" else u"push")
            mine = [x for x in lay.checks if x.zone == "door" or "door" in (x.keys or ())]
            fam = None
        else:
            inst = [i for i in data.scene.insts if i.key == key]
            if not inst:
                inst = [g for g in data.ghosts if g.key == key]
                ghost = inst[0] if inst else None
            if not inst:
                self._panel(None)
                return
            inst = inst[0]
            it = lay.item(key)
            c["txtSelName"].Text = _role_label(key)
            c["txtSelKind"].Text = PV_KINDS.get(inst.kind, inst.kind) + (u"  -  left out" if ghost else u"")
            vw = view_walls(lay, self.hand()).get("canon", {}).get(inst.wall)
            c["txtSelDims"].Text = u'{0:g}" wide x {1:g}" deep, {2:g}"-{3:g}" AFF, on the {4}'.format(
                round(inst.w, 1), round(inst.d, 1), round(inst.z0, 1), round(inst.z1, 1),
                VWALL_NAME.get(vw, inst.wall).lower())
            zones = [z.label for z in inst.spr.zones]
            c["txtSelZones"].Text = (u"Clearance: " + u"; ".join(zones)) if zones else u"No clearance of its own."
            mine = [] if ghost else [x for x in lay.checks if key in (x.keys or ()) or x.zone == key]
            fam = getattr(it, "family", None) if it is not None else None
            if ghost is not None:
                sp = C.ACC.get(key)
                fam = getattr(sp, "family", None)
        # family to place for this item (same choice as Model settings > Families)
        if fam:
            self._filling = True
            try:
                opts = self._candidates(fam)
                c["cbSelFam"].ItemsSource = opts
                c["cbSelFam"].Tag = fam
                want = self.fam_sel.get(fam) if self.chk("chkShowFams") else None
                idx = 0
                for i, o in enumerate(opts):
                    if o.Key == want:
                        idx = i
                c["cbSelFam"].SelectedIndex = idx
            finally:
                self._filling = False
            c["pnlSelFam"].IsEnabled = True
        else:
            c["cbSelFam"].ItemsSource = [C.Option("n/a", u"Placed with its host (no family choice)")]
            c["cbSelFam"].SelectedIndex = 0
            c["pnlSelFam"].IsEnabled = False
        UC.fill(self.w, c["pnlSelChecks"], mine)
        if not mine and ghost is None:
            c["pnlSelChecks"].Children.Add(self._line(u"No rule for this item.", "grey"))

    # -- context panel: which one shows ------------------------------------------------------------
    def _panel(self, which):
        """Selection part of the palette: item (also the door), wall, or nothing. The Room part above never
        changes."""
        c = self.c
        c["pnlSel"].Visibility = Visibility.Visible if which == "item" else Visibility.Collapsed
        c["pnlWall"].Visibility = Visibility.Visible if which == "wall" else Visibility.Collapsed
        c["btnRoomSettings"].IsEnabled = which is not None
        if which != "item":
            for n in ("btnMLeft", "btnMRight", "btnMRemove"):
                c[n].IsEnabled = False
            c["txtBarSel"].Text = u"Click an item or a wall"
        if which is None:
            c["txtSelName"].Text = u"Nothing selected"
            c["txtSelKind"].Text = (u"Click an item or a wall in the plan. Grey dashed items are left out: click one "
                                    u"to add it.")

    def _include_box(self, key):
        return self.acc_boxes.get(key)

    def _item_controls(self, key):
        """Include / host wall + offset / if-no-room / hint for the selected item."""
        c, lay = self.c, self.layout
        box = self._include_box(key)
        if key == "urinal":
            c["chkSelInclude"].IsEnabled = self.room_type().urinal
            c["chkSelInclude"].IsChecked = self.step_key("urinal") != "none"
        else:
            c["chkSelInclude"].IsEnabled = box is not None and box.IsEnabled
            c["chkSelInclude"].IsChecked = bool(box.IsChecked) if box is not None else True
        it = lay.item(key)
        placed = it is not None and it.wall is not None and it.plane == "wall"
        can = key in PINNABLE and placed                    # the toolbar over the plan: move along its wall, take out
        c["btnMLeft"].IsEnabled = c["btnMRight"].IsEnabled = it is not None or key == "door"    # or it says why not
        c["btnMRemove"].IsEnabled = c["chkSelInclude"].IsEnabled and bool(c["chkSelInclude"].IsChecked)
        c["txtBarSel"].Text = u"Door" if key == "door" else _role_label(key)
        if can:
            vm = view_walls(lay, self.hand())
            vw = vm["canon"].get(it.wall)
            for i, o in enumerate(c["cbSelWall"].ItemsSource):
                if o.Key == vw:
                    c["cbSelWall"].SelectedIndex = i
            c["txtSelOffFrom"].Text = u"From left corner" if vw in ("door", "back") else u"From door corner"
            c["tbSelOff"].Text = self.format_length(view_offset(vm, it.wall, it.along))
            c["btnSelReset"].IsEnabled = key in self.by_hand()
            c["pnlSelPlace"].IsEnabled = True
        else:
            c["cbSelWall"].SelectedIndex = -1
            c["tbSelOff"].Text = u""
            c["txtSelOffFrom"].Text = u"Offset"
            c["pnlSelPlace"].IsEnabled = False
        if key in self.acc_drop and (box is None or box.IsChecked):
            c["cbSelDrop"].SelectedIndex = self.acc_drop[key].SelectedIndex
            c["pnlSelDrop"].IsEnabled = True
        else:
            c["cbSelDrop"].SelectedIndex = -1
            c["pnlSelDrop"].IsEnabled = False
        if key == "wc":
            hint = (u"The arrows over the plan take the WC from corner to corner with its grab bars, 16\"-18\" off the wall "
                    u"beside it; the rest is laid out again round it. Step 2 (top) sets its wall.")
        elif key == "lav" and key not in self.by_hand():
            hint = (u"Step 3 (top) sets its wall; it is centred in the wall left free. Type an offset to fix it "
                    u"yourself.")
        elif key == "urinal" and key not in self.by_hand():
            hint = u"Step 4 (top) sets its wall; placed after the lavatory."
        elif key in ("grab_side", "grab_rear", "grab_vert", "tp"):
            hint = u"Placed by ADA 604 with the WC (the WC moves it)."
        elif box is not None and not box.IsChecked:
            hint = u"Left out: shown grey where it would go. Tick Include to add it."
        elif key in self.by_hand():
            hint = u"Placed where you put it. Reset to optimal lets the layout place it again."
        elif key in PINNABLE:
            hint = u"Placed by the layout. The arrows over the plan move it, or pick another wall or type an offset."
        elif key == "door":
            hint = u"Step 1 (top) sets its end of the wall; leaf, swing and hinge side offset are under Room > Door and corridor."
        else:
            hint = u""
        if key in AR.SERVES:
            hint += u" It stays by the {0}, and goes along when that moves.".format(AR.NAMES[AR.SERVES[key]])
        c["txtSelHint"].Text = hint
        c["txtSelHint"].Visibility = Visibility.Visible if hint else Visibility.Collapsed

    # -- item actions ---------------------------------------------------------------------------------
    def _sel_include(self, sender, args):
        if self._filling or self.sel_key is None:
            return
        if self.sel_key == "urinal":
            self.set_steps({"urinal": "auto" if self.c["chkSelInclude"].IsChecked else "none"})
            self.pick = None
            self._changed(None, None)
            return
        box = self._include_box(self.sel_key)
        if box is not None:
            box.IsChecked = bool(self.c["chkSelInclude"].IsChecked)      # recomputes (debounced)

    def take_out(self):
        """The toolbar's Take out (Delete): the selected item leaves the room."""
        if self.is_multi():
            self.m_remove()
        elif self.sel_key is not None and self.c["btnMRemove"].IsEnabled:
            self.c["chkSelInclude"].IsChecked = False       # _sel_include does the rest

    def _on_screen(self, wall):
        """1.0 when going along the wall (its own direction) goes right or up in the plan as drawn, else -1.0."""
        lay, f = self.layout, self.plan.data.f
        (x0, y0), (x1, y1) = [f(*L.wall_point(wall, a, 0.0, lay.W, lay.D)) for a in (0.0, 1.0)]
        return 1.0 if (x1 - x0 if abs(x1 - x0) >= abs(y1 - y0) else y1 - y0) > 0 else -1.0

    def step_item(self, sign, small=None):
        """The toolbar's arrows (and the arrow keys): the selected item along its wall."""
        if self.is_multi():
            return self.m_step(sign, small)
        key, lay = self.sel_key, self.layout
        it = lay.item(key) if (lay is not None and key) else None
        if lay is None or not key or self._computing or not self.c["btnMLeft"].IsEnabled:
            return
        if small is None:
            small = MT.shift_down()
        if key == "wc" and it is not None:
            return self._step_wc(sign, small)
        if key not in PINNABLE or it is None or it.wall is None:
            return self.app.say(u"{0} not moved: {1}.".format(
                u"Door" if key == "door" else _role_label(key), AR.FIXED.get(key, u"the layout sets its place")), SV.WARN)
        d = 1 if sign * self._on_screen(it.wall) > 0 else -1            # along the wall, in its own direction
        if small:
            return self._moved(key, AR.nudge(lay, key, float(d), self._try_in(lay, key), self.by_hand()))
        if key == "mirror":
            return self.app.say(u"The mirror stays over the lavatory: move that instead. Shift moves the mirror 1\".",
                                SV.WARN)
        way = d * dict(AR.ROUND)[it.wall]
        if self._walk is not None and self._walk[0] == key:              # on round the corner the same way
            way = self._walk[2] * (1 if sign == self._walk[1] else -1)
        self._walk = (key, sign, way)
        r = AR.move(lay, key, way, self._try_in(lay, key), self.by_hand(), self.res.get("mode") != "optimum")
        self._moved(key, r)
        if not r.ok and self.res.get("mode") == "optimum":
            self.app.say(u"{0}: no other place in the smallest room; looking for the least it has to grow…".format(
                _role_label(key)))
            self._look_larger(key, way, r.why)

    def _step_wc(self, sign, small):
        """The WC to its next corner that works, the room laid out again round it (searched in the background)."""
        lay, hand = self.layout, self.hand()
        held = self.edit is not None and ((self.edit.settings or {}).get("held_wc") or (
            self.reading is not None and "wc" in self.reading.mine))
        if held or getattr(lay.cfg, "held_wc", None) is not None:
            return self.app.say(u"Water closet not moved: it stands in the room already, and the layout goes round it.",
                                SV.WARN)
        if small:
            return self.app.say(u"Water closet not moved: the code holds it 16\"-18\" off the wall beside it. Without Shift "
                                u"it goes to the next corner.", SV.WARN)
        vm = view_walls(lay, hand)["canon"]
        spot = (vm["back"], vm["left"])
        way = (1 if sign * self._on_screen("back") > 0 else -1) * AR.wc_along(spot)
        if self._walk is not None and self._walk[0] == "wc":
            way = self._walk[2] * (1 if sign == self._walk[1] else -1)
        self._walk = ("wc", sign, way)
        steps = self.steps()
        steps.pop("wc", None)
        free = dict((k, v) for k, v in steps.items() if k not in ("lav", "urinal"))
        tries = []                      # the door stays at its end when it can, then the lavatory's and urinal's steps hold
        for s in (dict(steps, door=layout_steps(lay, hand)["door"]), dict(free, door=layout_steps(lay, hand)["door"]),
                  steps, free):
            if s not in tries:
                tries.append(s)
        pins = dict((k, dict(p, soft=True)) for k, p in self.user_pins.items() if k not in ("lav", "urinal") and
                    not p.get("auto"))
        stand = None
        if self.edit is not None:       # in the room as it stands, round what is yours in it
            stand = L.standing_space(lay, hand, self.reading.obstacles() if self.reading is not None else ())
            own = self.reading.mine if self.reading is not None else ()
            walls = view_walls(lay, hand)
            for k, p in ((self.review or {}).get("pins") or {}).items():
                if k in own:
                    pins[k] = dict(p, vwall=walls["canon"][p["wall"]], off=view_offset(walls, p["wall"], p["along"]))
        todo = []
        for at in AR.wc_walk(spot, way):
            for s in tries:
                inp = self._inputs(dict(s, wc_at=at), stand)
                if not inp["no_match"]:
                    todo.append((at, s, dict(inp, pick=None, user_pins=pins, target=None, try_off=(), fixes="later")))
        self._gen += 1
        gen, n0 = self._gen, len(lay.failures)
        self._computing = True
        self.c["btnPlace"].IsEnabled = False
        self.app.working(u"Looking for the WC's next corner…")

        def work():
            got, first, err = None, None, None
            try:
                for at, s, inp in todo:
                    if got is not None and (at != got[0] or (inp["mode"] != "optimum" and got[2].passed)):
                        break
                    res = self.compute(inp)
                    new = res.get("lay")
                    # from a room that passes to one that passes; where nothing passes, each corner is shown as it is
                    if new is not None and new.item("wc") is not None and (new.passed or n0):
                        # the first that works; the size free, a later one when it is a much smaller room
                        if got is None or (new.passed, -new.area_sf * 1.15) > (got[2].passed, -got[2].area_sf):
                            got = (at, s, new, res["hand"])
                    elif new is not None and first is None:
                        first = (at, new.failures[0].text)
            except Exception:
                err = traceback.format_exc()

            def apply():
                if gen != self._gen:
                    return self._stale_done()
                self._computing = False
                self.c["btnPlace"].IsEnabled = not self._busy
                self.app.worked()
                why = None if first is None or (got is not None and got[0] == first[0]) else \
                    u"{0}: {1}".format(AR.spot_name(first[0]), first[1])
                if got is None:
                    return self.app.say(u"Water closet not moved: " + (
                        u"the corners could not be worked out" if err else u"no other corner works in this room" +
                        (u" ({0})".format(why) if why else u"")) + u".", SV.WARN)
                at, s, new, side = got
                if self.edit is not None:
                    self._turn(new, side)
                    for k in list(pins):
                        if not pins[k].get("soft"):         # yours: held by the review's pins from here on
                            del pins[k]
                kept = dict((k, self.step_key(k)) for k in ("lav", "urinal"))
                self.set_steps(dict(dict((k, "auto") for k, v in kept.items() if v not in ("auto", "none") and k not in s),
                                    wc=L.WC_ORIENT[new.door_wall]))
                self.wc_at, self.pick, self.user_pins = at, tuple(new.tpl), pins
                self._move_note = ("wc", lay, why)
                self.recompute()
            self.w.Dispatcher.BeginInvoke(Action(apply))
        th = Thread(ThreadStart(work))
        th.IsBackground = True
        th.Start()

    def _pins_in(self, lay, key, wall, along, hand, free=()):
        """user_pins with `key` there, every other item held where it is in `lay` but giving way; those in free let go."""
        vm, mine, pins = view_walls(lay, hand), self.by_hand(), {}
        for k, p in self.user_pins.items():
            if lay.item(k) is None and not p.get("auto"):               # taken out: where it goes when it comes back
                pins[k] = dict(p, soft=True)
        for k, (w, a) in AR.wanted(lay, key, wall, along).items():
            it = lay.item(k)
            pins[k] = dict(vwall=vm["canon"][w], off=round(view_offset(vm, w, a), 2), w=it.width, d=it.proj, z0=it.z0,
                           z1=it.z1)
            if k != key:
                pins[k]["soft"] = True
                if k not in mine:
                    pins[k].update(auto=True, tpl=tuple(lay.tpl))       # of no use in another arrangement
            if k in free:
                pins[k]["loose"] = True
        return pins

    def _try_in(self, lay, key, hand=None):
        """arrange.py's try_at for a layout: it is laid out again with the item there, the same size. hand: given off
        the window's thread."""
        base, hand = self.res["cfg"], hand or self.hand()

        def go(wall, along, free=()):
            return L.evaluate(with_user_pins(base, lay, hand, self._pins_in(lay, key, wall, along, hand, free)),
                              lay.W, lay.D, lay.tpl)
        return go

    def _moved(self, key, r):
        """Take a move (arrange.Result), or say why not."""
        name = _role_label(key)
        if not r.ok:
            return self.app.say(u"{0} not moved: {1}.".format(name, r.why), SV.WARN)
        was = self.layout
        self._move_note = (key, was, r.why if r.passed_over else None)
        self.user_pins = self._pins_in(was, key, r.wall, r.along, self.hand(), r.free)
        self.recompute()

    def _say_moved(self):
        """What the last move did, from the layout it gave."""
        note, self._move_note = self._move_note, None
        if note is None or self.layout.item(note[0]) is None:
            return
        key, was, over = note
        lay, name = self.layout, _role_label(key)
        a, b = was.item(key), lay.item(key)
        if key == "wc":
            vm = view_walls(lay, self.hand())["canon"]
            t = u"Water closet moved: now {0}, the rest laid out round it.".format(AR.spot_name((vm["back"], vm["left"])))
            if not lay.passed:
                n, m = len(lay.failures), len(was.failures)
                t += u" {0} to fix there{1}.".format(n, u" (it was {0})".format(m) if m != n else u"")
        elif a.wall != b.wall:
            vw = view_walls(lay, self.hand())["canon"].get(b.wall)
            t = u"{0} moved to the {1}.".format(name, VWALL_NAME.get(vw, b.wall).split(u" (")[0].lower())
        else:
            t = u"{0} moved {1:g}\".".format(name, round(abs(b.along - a.along), 1))
        if sorted((was.W, was.D)) != sorted((lay.W, lay.D)):
            x, y = L.user_dims(lay)
            t += u" The room is now {0} x {1}.".format(C.fmt_ft_in(x), C.fmt_ft_in(y))
        elif key != "wc":
            others = AR.moved(was, lay, key)
            along = [k for k in others if AR.SERVES.get(k) == key]
            room = [k for k in others if k not in along]
            for head, ks in ((u"Went along", along), (u"Made room", room)):
                if ks:
                    t += u" {0}: {1}.".format(head, u", ".join(_role_label(k).lower().replace(u"gfci", u"GFCI") for k in ks))
        old = set(x.text for x in was.failures)
        new = [x.text for x in lay.failures if x.text not in old]
        if key != "wc" and new:                 # the checks it costs, by name
            t += u" To fix there: {0}.".format(u"; ".join(new))
        if over:
            t += u" Passed over a nearer place: {0}.".format(over)
        self.app.say(t, None if lay.passed else SV.WARN)

    def _look_larger(self, key, way, why):
        """In the background: the room's size is free, so it grows by the least that gives the item its next place."""
        lay, gen, base, hand = self.layout, self._gen, self.res["cfg"], self.hand()
        it = lay.item(key)
        held = with_user_pins(base, lay, hand, dict((k, dict(p, soft=True)) for k, p in
                                                    self._pins_in(lay, key, it.wall, it.along, hand).items()))
        self.app.working(u"Looking for room for the {0} in a larger room…".format(_role_label(key).lower()))

        def work():
            try:
                got = AR.larger(lay, key, way, lambda W, D: L.evaluate(held, W, D, lay.tpl), lambda g: self._try_in(g, key, hand))
            except Exception:
                got = None
            def apply():
                if not (gen == self._gen and self.layout is lay and self.sel_key == key):
                    return self._stale_done()
                self.app.worked()
                if got is None:
                    return self.app.say(u"{0} not moved: {1}, also in a room 5' larger.".format(
                        _role_label(key), why), SV.WARN)
                g, r = got
                self._move_note = (key, lay, None)
                self.user_pins = self._pins_in(g, key, r.wall, r.along, hand, r.free)
                self.recompute()
            self.w.Dispatcher.BeginInvoke(Action(apply))
        th = Thread(ThreadStart(work))
        th.IsBackground = True
        th.Start()

    def _pin(self, key, vwall, off, it):
        """Hold an item exactly where the user put it; the rest makes room."""
        lay = self.layout
        canon, start, sign, _l = view_walls(lay, self.hand())[vwall]
        self.user_pins = self._pins_in(lay, key, canon, (off - start) * sign, self.hand())
        self.recompute()

    def _sel_drop_picked(self, sender, args):
        if self._filling or self.sel_key not in self.acc_drop:
            return
        self.acc_drop[self.sel_key].SelectedIndex = self.c["cbSelDrop"].SelectedIndex

    def _sel_wall_picked(self, sender, args):
        if self._filling:
            return
        self._sel_off_apply(new_wall=True)

    def _sel_off_key(self, sender, args):
        if str(args.Key) == "Return":
            self._sel_off_apply()

    def _sel_off_apply(self, new_wall=False):
        if self._filling:
            return
        key, lay = self.sel_key, self.layout
        o = self.c["cbSelWall"].SelectedItem
        it = lay.item(key) if (lay is not None and key) else None
        if it is None or o is None or key not in PINNABLE:
            return
        vm = view_walls(lay, self.hand())
        if o.Key not in vm:
            return
        canon, start, sgn, Lw = vm[o.Key]
        if new_wall:                                   # the place nearest its middle that works
            self._walk = None
            r = AR.to_wall(lay, key, canon, self._try_in(lay, key), self.by_hand())
            self._moved(key, r)
            if not r.ok:
                self.show_selected(self.plan.data)     # the list back to the wall it is on
            return
        off = self.parse_length(self.c["tbSelOff"].Text)
        if off is None:
            return
        half = it.width / 2.0
        off = min(max(off, half + 1.0), Lw - half - 1.0)
        if not L.at_home(L.home(lay, key), canon, (off - start) * sgn):
            self.show_selected(self.plan.data)
            return self.app.say(u"{0} not moved: it stays by the {1}.".format(_role_label(key), AR.NAMES[AR.SERVES[key]]),
                                SV.WARN)
        if (key not in self.by_hand() and it.wall == canon and
                abs(view_offset(vm, it.wall, it.along) - off) < 0.05):
            return                                     # nothing changed (focus left the box)
        self._pin(key, o.Key, off, it)

    def _sel_reset(self, sender, args):
        if self.user_pins.pop(self.sel_key, None) is not None:
            self.recompute()

    # -- wall panel -----------------------------------------------------------------------------------
    def show_wall(self, canon):
        c, lay = self.c, self.layout
        vm = view_walls(lay, self.hand())
        vw = vm["canon"].get(canon)
        along, deep = L.user_dims(lay)
        Lw = L.wall_length(canon, lay.W, lay.D)
        c["txtSelName"].Text = u"Wall: " + VWALL_NAME.get(vw, canon).replace(u" (inside face)", u"")
        c["txtSelKind"].Text = u"Restroom boundary - type a size to move it"
        if vw in ("left", "right"):
            c["txtWallDim"].Text = u"Length along the corridor"
            c["tbWallDim"].Text = self.format_length(along)
        else:
            c["txtWallDim"].Text = u"Depth from the corridor"
            c["tbWallDim"].Text = self.format_length(deep)
        info = u"{0} long inside the finishes.".format(C.fmt_ft_in(Lw))
        if vw == "door":
            info += u" The door and the corridor are on this wall."
        c["txtWallInfo"].Text = info
        c["btnWallFree"].IsEnabled = self.chk("chkFitSpace")
        self._filling = True
        try:
            lb = c["lbWallItems"]
            lb.Items.Clear()
            for it in sorted([i for i in lay.items if i.wall == canon and i.plane in ("wall", "exterior")],
                             key=lambda i: view_offset(vm, canon, i.along)):
                tb = self._line(u"{0}  -  {1} from the corner{2}".format(
                    _role_label(it.key), C.fmt_ft_in(view_offset(vm, canon, it.along)),
                    u"  (placed by you)" if it.key in self.by_hand() else u""))
                tb.Tag = it.key
                lb.Items.Add(tb)
            if lb.Items.Count == 0:
                lb.Items.Add(self._line(u"Nothing on this wall.", "grey"))
        finally:
            self._filling = False

    def _wall_dim_key(self, sender, args):
        if str(args.Key) != "Return" or self.layout is None or not (self.sel_key or u"").startswith("wall:"):
            return
        v = self.parse_length(self.c["tbWallDim"].Text)
        if v is None or v < 30.0:
            self.app.say(u"Type a size of 2'-6\" or more.")
            return
        lay = self.layout
        vw = view_walls(lay, self.hand())["canon"].get(self.sel_key[5:])
        along, deep = L.user_dims(lay)
        if vw in ("left", "right"):
            along = v
        else:
            deep = v
        c = self.c
        self._filling = True
        try:
            c["tbAlong"].Text = self.format_length(along)
            c["tbDeep"].Text = self.format_length(deep)
            c["chkFitSpace"].IsChecked = True
        finally:
            self._filling = False
        self.pick = tuple(lay.tpl)                  # keep this arrangement; it re-flows in the new size
        self._sync_enabled()
        self.recompute()

    def _baby_off(self):
        """The hinge side offset that lets a baby station fold behind the open door, tried as 'Arrange for me' does when
        the offset is still the typical 4": behind the door is the best place for it (out of the way), kept when the
        room stays within 5% of the smallest."""
        off = C.ACC["baby"].proj + C.LEAF_HANDLE_GAP
        if self.edit is None and self.acc_boxes["baby"].IsChecked and self.swing() != "out" and \
                abs(self.length_in("tbHingeOff") - C.HINGE_RETURN) < 0.01:
            return (off,)
        return ()

    def take_offset(self, res):
        """Show the hinge side offset the search settled on (see _smallest) in its field."""
        self._try_off = ()
        if not res.get("new_off"):
            return
        self._filling = True
        try:
            self.c["tbHingeOff"].Text = self.format_length(res["new_off"][0])
        finally:
            self._filling = False
        if self._now is not None:               # part of the same change, for Undo
            self._now[1]["hinge"] = self.c["tbHingeOff"].Text

    def _smallest(self, sender, args):
        """One click to the smallest room that passes: steps to Auto (a urinal stays wanted, on any wall),
        no size held, hand-placed items and a picked layout let go. With a baby station the hinge side offset
        that lets it fold behind the door is tried too, and kept when the room comes out smaller."""
        if self.edit is not None:
            return
        urinal = self.step_key("urinal")
        self.set_steps({"door": "auto", "wc": "auto", "lav": "auto",
                        "urinal": "none" if urinal in (None, "none") else "auto"})
        self.pick = None
        self.user_pins, self.wc_at, self.wall_moves = {}, None, {}
        self._filling = True
        try:
            self.c["chkFitSpace"].IsChecked = False
        finally:
            self._filling = False
        self.blocked = None
        self.app.say(u"Finding the smallest room that passes…" if self.space is None else
                     u"Finding the best fit within the room's walls…")
        self._changed(sender, args)             # clears _try_off: set it after
        off = C.ACC["baby"].proj + C.LEAF_HANDLE_GAP
        if self.acc_boxes["baby"].IsChecked and self.swing() != "out" and \
                abs(self.length_in("tbHingeOff") - off) > 0.01:
            self._try_off = (off,)

    def _wall_free(self, sender, args):
        self.c["chkFitSpace"].IsChecked = False      # recomputes (debounced)

    def _wall_item_picked(self, sender, args):
        if self._filling:
            return
        it = self.c["lbWallItems"].SelectedItem
        if it is not None and it.Tag:
            self.select(it.Tag)

    def _sel_fam_picked(self, sender, args):
        if self._filling:
            return
        o = sender.SelectedItem
        fam = sender.Tag
        if o is None or not fam:
            return
        if o.Key == "odi":
            self.fam_sel.pop(fam, None)
        else:
            self.fam_sel[fam] = o.Key
            if not self.chk("chkShowFams"):
                self.c["chkShowFams"].IsChecked = True
        cb = self.fam_combos.get(fam)
        if cb is not None:
            for i, x in enumerate(list(cb.ItemsSource or [])):
                if x.Key == o.Key:
                    cb.SelectedIndex = i

    # -- buttons -------------------------------------------------------------
    def _cancel(self, sender, args):
        self.app.Close()

    def _place(self, sender, args):
        by_room = self.edit is None and self.chk("rbPlaceRoom") and not self.in_row()
        if self._busy or ((self.layout is None or self._computing) and not by_room):
            return
        self._busy = True
        self.c["btnPlace"].IsEnabled = False
        self.app.say(u"Working in Revit…")
        if self.edit is not None and bool((self.edit.settings or {}).get("multi")) != self.is_multi():
            self._busy = False
            self.c["btnPlace"].IsEnabled = True
            return self.app.say(u"Not updated: this restroom was placed as a {0} room. Set Users back to {0}, or "
                                u"place a new one.".format(u"multi-user" if self.is_multi() is False else u"single-user"),
                                SV.WARN)
        if self.edit is not None:
            ok = self.app.run_in_revit(self.m_update if self.is_multi() else self._update_in_revit)
        elif self.is_multi():
            ok = self.app.run_in_revit(self.m_place)
        else:
            ok = self.app.run_in_revit(self._place_in_room if by_room and self.line_base is None
                                       else self._place_in_revit)
        if not ok:
            self._done(u"Revit is busy - try again.")

    def _done(self, status=None, sev=None):
        """Back from Revit: Place usable again, and the outcome in the status bar (sev colours it)."""
        def go():
            self._busy = False
            self.c["btnPlace"].IsEnabled = self.layout is not None or (self.edit is None and self.chk("rbPlaceRoom"))
            if status:
                self.app.say(status, sev)
        self._dispatch(go)

    def _failed(self, what):
        """An error that stops Place / Update: the status bar says so, the details go in the Systems tab."""
        tb = traceback.format_exc()
        self._dispatch(lambda: self._show_placed([what, u"", tb]))
        self._done(what + u" The details are in the Systems tab.", SV.FAIL)
        self._dispatch(lambda: self.app._show_error(what, tb))

    def _read_back(self, res, what, edit):
        """After the build stands in the model (what: "Placed" / "Updated"): Check reads its room, and Create goes on
        editing it (edit). An error here is not one of the build, and is not reported as one."""
        try:
            self.app.after_build(res)
            if edit:
                self.start_edit(res["restrooms"][0])
        except Exception:
            tb = traceback.format_exc()
            text = u"{0}, but the window could not read it back. Select the room and click ADA Restroom again.".format(what)
            self._done(text, SV.WARN)
            self._dispatch(lambda: self.app._show_error(text, tb))

    def _show_placed(self, lines, show=True):
        """The result of the last Place / Update in the window (Systems tab, Placed last), not in a dialog.
        show: bring that tab forward."""
        c = self.c
        c["txtPlaced"].Text = NL.join(lines)
        c["expPlaced"].Visibility = Visibility.Visible
        c["expPlaced"].IsExpanded = True
        if show:
            self.app.tabsCreate.SelectedItem = self.app.tabCrSystems

    def _save_last(self):
        try:
            self.cfg_store.last = self.save_store()
            script.save_config()
        except Exception:
            pass

    def _place_in_revit(self):
        """Place along a line, or against a wall with offsets: picks, families, build (Revit API context)."""
        try:
            doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
            by_wall = self.chk("rbPlaceWall")
            if not by_wall and getattr(doc.ActiveView, "GenLevel", None) is None:
                return self._done(u"Not placed: open a floor plan to place the restroom.", SV.FAIL)
            if self._computing or self.layout is None:
                self._plan_now()
            lay = self.layout
            if lay is None:
                return self._done(u"Not placed: there is no layout yet.")
            self._save_last()
            if not _confirm_failures(lay, "Place"):
                return self._done(u"Not placed.")
            level = get_level(doc)
            if level is None:
                return self._done(u"Not placed: there is no Level in the project.", SV.FAIL)
            count = max(1, int(_f(self.c["tbCount"].Text, 1)))
            opts = _options(self, count)
            t_in = opts.wall_finish.thickness
            base_t = opts.base_wall_type.Width / B.IN if (opts.base_walls and opts.base_wall_type) else opts.partition_in
            pitch = lay.W + 2.0 * t_in + base_t
            try:
                if by_wall:
                    frame = pick_frame_wall(doc, uidoc, lay, self.hand(), t_in, count, pitch,
                                            self.parse_length(self.c["tbOffAlong"].Text) or 0.0,
                                            self.parse_length(self.c["tbOffDepth"].Text) or 0.0)
                else:
                    b = self.line_base
                    if b is None:
                        b = placing.pick_base(uidoc, u"restroom", u"corridor wall")
                        if b is not None and self.flow_world is not None:
                            shown = (tuple(lay.tpl), self.hand())
                            self.line_base = b              # now it is known how the room stands for the sewer
                            self._plan_now()
                            lay = self.layout
                            if lay is None or (tuple(lay.tpl), self.hand()) != shown:
                                return self._done(u"Laid out again for that line, toward the sewer. Review it, then "
                                                  u"choose Place.")
                            pitch = lay.W + 2.0 * t_in + base_t
                    frame = frame_on_line(b, lay, self.hand(), t_in, count, pitch)
                    self.line_base = None                   # used: the next one asks again
            except OperationCanceledException:
                return self._done(u"Placing cancelled.")
            except ValueError as ex:
                return self._done(u"Not placed: {0}".format(ex), SV.FAIL)
            except Exception as ex:
                return self._done(u"Not placed: could not pick points in this view ({0}). Use a floor plan.".format(ex),
                                  SV.FAIL)
            if frame is None:
                return self._done(u"Not placed.")
            fams, fam_notes = _ensure(doc, lay, opts, self.resources_dir)
            try:
                res, dwv_lines = _apply_layout_and_networks(
                    doc, self, lambda: B.build(doc, lay, frame[0], frame[1], frame[2], level, opts, fams, self.calc,
                                               settings=self.save_store()))
            except Exception:
                return self._failed(u"Not placed: the restroom layout failed.")
            more = _summary(self, lay, opts, fam_notes, res, [
                u"Placed {0} restroom(s): ODI Restroom ID {1}".format(count, u", ".join(res["rids"]))], dwv_lines)
            if _plumbing_failed(dwv_lines):
                self._done(u"Placed. Pipes, ducts or circuits leave something to fix: see Systems.", SV.WARN)
            else:
                self._done(u"Placed {0}. It is open in the Check tab when you want to review it.".format(
                    res["name"]) + more, SV.OK if lay.passed else SV.WARN)
            self._read_back(res, u"Placed", False)
        except Exception:
            self._failed(u"Not placed: something went wrong.")

    def _walls_question(self):
        """The part of Place's question about the walls: which go out, how far, and what that does."""
        if not self.wall_moves:
            return u"Existing walls and the room stay. "
        t = u"First {0} {1} moved out".format(self.moves_text(self.wall_moves),
                                              u"is" if len(self.wall_moves) == 1 else u"are")
        more = []
        for side in L.MOVE_SIDES:
            s = (self.space.get("sides") or {}).get(side)
            e = s.effects() if (s is not None and self.wall_moves.get(side)) else u""
            if e:
                more.append(u"- {0}: {1}".format(s.label, e))
        return t + (u":\n{0}\n".format(u"\n".join(more)) if more else u". ") + \
            u"Walls joined to it follow; no exterior wall moves. One Undo in Revit puts everything back.\n\n"

    def _place_in_room(self):
        """Place in an existing room: pick it (or read it again), lay it out, build (Revit API context). No room: along
        a line."""
        doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
        try:
            picked = self.space is None
            if picked:
                try:
                    room, wall = pick_space(uidoc)
                except OperationCanceledException:
                    return self._done(u"Placing cancelled.")
                if room is None:
                    return self._place_in_revit()
                was = None
            else:
                was = dict(self.space)
                room, wall = doc.GetElement(was["room"]), doc.GetElement(was["wall"])
            self._space_why = None
            if room is None or wall is None or not self._read_space(room, wall):
                self.space = None
                self._dispatch(self._sync_enabled)
                return self._done(u"Not placed: " + (self._space_why or u"pick the room again."), SV.FAIL)
            sp = self.space
            if picked or self._computing or self.layout is None or not same_space(was, sp):
                self._plan_now()
                if self.layout is None:
                    return self._done(u"Not placed: no layout fits this room.", SV.FAIL)
                return self._done(u"Room preview refreshed. Review it, then choose Place to continue.")
            lay = self.layout
            if lay is None:
                return self._done(u"Not placed: no layout fits this room.")
            from adarestroom import roommodel as RM
            conflicts = RM.existing_item_conflicts(sp["found"], (it.key for it in lay.items),
                                                   getattr(lay.cfg, "held_wc", None))
            if conflicts:
                return self._done(u"Not placed: existing items cannot yet be safely reused ({0}). "
                                  u"Review the existing room; automatic repair is not available.".format(
                                      u", ".join(f.name for f in conflicts)), SV.FAIL)
            self._save_last()
            if not _confirm_failures(lay, "Place"):
                return self._done(u"Not placed.")
            if not forms.alert(u"Apply the displayed layout in {0}?\n\n".format(sp["name"]) + self._walls_question() +
                               u"The existing door and held WC stay; a door is added if missing. "
                               u"Other displayed items and enabled finishes or systems may be created. "
                               u"Review all systems and connections after placement.",
                               yes=True, no=True, title="Apply restroom layout"):
                return self._done(u"Not placed.")
            opts = _options(self, 1)
            opts.base_walls, opts.rooms, opts.wall_t = False, False, sp["wall_t"]
            fams, fam_notes = _ensure(doc, lay, opts, self.resources_dir)

            def build():
                """The walls first, then the room as it is then: one undo, and nothing stays when one fails."""
                at = move_walls(doc, room, wall, sp, self.wall_moves) if self.wall_moves else sp
                a = at["a"]
                frame = frame_from(a, a + at["R"], a + at["Y"], lay, self.hand(), opts.wall_finish.thickness)
                return build_in_room(doc, lay, frame, opts, fams, self.calc, self.save_store(), at)
            try:
                res, dwv_lines = _apply_layout_and_networks(doc, self, build)
            except ValueError as ex:                # a wall did not move: said in its own words, nothing changed
                if not self.wall_moves:
                    raise
                return self._done(u"Not placed: {0}".format(ex), SV.FAIL)
            self.wall_moves = {}
            more = _summary(self, lay, opts, fam_notes, res, [
                u"Placed in {0}: ODI Restroom ID {1}".format(sp["name"], res["rid"])], dwv_lines)
            self.space = None
            self._dispatch(self._sync_enabled)
            if _plumbing_failed(dwv_lines):
                self._done(u"Placed. Pipes, ducts or circuits leave something to fix: see Systems.", SV.WARN)
            else:
                self._done(u"Placed in {0}. It is open in the Check tab when you want to review it.".format(
                    sp["name"]) + more, SV.OK if lay.passed else SV.WARN)
            self._read_back(res, u"Placed", True)         # the room holds it now: Create goes on from what stands there
        except Exception:
            self._failed(u"Not placed: something went wrong.")

    def _update_in_revit(self):
        """Update the edited restroom (Revit API context)."""
        try:
            doc = HOST_APP.doc
            lay, info, rv = self.layout, self.edit, self.review
            if not _confirm_failures(lay, "Update"):
                return self._done(u"Not updated.")
            opts = _options(self)
            fams, fam_notes = _ensure(doc, lay, opts, self.resources_dir)
            settings = self.save_store()
            old_rids = DWV.row_rids(doc, info, self.level)
            keep = rv["keep"] if (rv and self.chk("chkKeepMine")) else None
            if self.is_turned and (abs(lay.W - info.W) > 0.05 or abs(lay.D - info.D) > 0.05):
                return self._done(u"Not updated: a WC that changes corners keeps the room's size.", SV.FAIL)
            if keep:                            # moved to another wall here: placed there anew, not shifted along
                keep = dict((k, v) for k, v in keep.items() if lay.item(k) is None or
                            (lay.cfg.pins.get(k) or {}).get("model", (lay.item(k).wall,))[0] == lay.item(k).wall)
            try:
                res, dwv_lines = _apply_layout_and_networks(
                    doc, self, lambda: E.update(
                        doc, info, lay, opts, fams, self.calc, settings, all_copies=self.chk("chkAllCopies"),
                        move_walls=self.chk("chkMoveWalls"), level_fallback=self.level,
                        door_symbol=opts.door_symbol if (info.settings or {}).get("chkBaseWalls") else None,
                        keep=keep, own=self.reading.mine if self.reading is not None else (),
                        turned=self.is_turned),
                    old_rids)
            except Exception:
                return self._failed(u"Not updated: the restroom layout failed.")
            more = _summary(self, lay, opts, fam_notes, res, [
                u"Updated: {0}  ({1} restroom(s))".format(res["name"], len(res["restrooms"]))], dwv_lines)
            if _plumbing_failed(dwv_lines):
                self._done(u"Updated. Pipes, ducts or circuits leave something to fix: see Systems.", SV.WARN)
            else:
                self._done(u"Updated {0}. It is open in the Check tab when you want to review it.".format(
                    res["name"]) + more, SV.OK if lay.passed else SV.WARN)
            self._read_back(res, u"Updated", True)        # keep editing what stands there now
        except Exception:
            self._failed(u"Not updated: something went wrong.")

    def save_store(self):
        st = {}
        for key in COMBO_KEYS:
            it = self.sel(key)
            if it is not None:
                st[STORE_KEYS[key]] = it.Key
        for key in TEXT_KEYS:
            st[key] = self.c[key].Text
        st["len_ftin"] = True             # lengths are stored as typed (feet-inches), not bare inches
        for key in CHECK_KEYS:
            st[key] = self.chk(key)
        st["room_type"] = self.room_type().Key
        st["swing"] = self.swing()
        st["hand"] = self.hand()
        st["lav_mode"] = "beside" if self.step_key("lav") == "beside" else "auto"
        for _n, _o, k in STEP_COMBOS:
            st["step_" + k] = self.step_key(k)
        st["chkUrinal"] = self.step_key("urinal") != "none"
        st["acc"] = [k for k, cb in self.acc_boxes.items() if cb.IsChecked]
        st["acc_drop"] = [k for k, dd in self.acc_drop.items() if dd.SelectedIndex == 1]
        st["fam_subs"] = dict(self.fam_sel)
        st["user_pins"] = dict(self.user_pins)
        st["wc_at"] = list(self.wc_at) if self.wc_at and self.edit is None else None
        st["place_mode"] = "wall" if self.chk("rbPlaceWall") else "room"
        st["flow_world"] = self.flow_world
        st["flow_lead"] = list(self.flow_lead) if self.flow_world is not None else []
        st["users"] = "multi" if self.is_multi() else "single"
        if self.is_multi():
            st["multi_state"], st["multi_fresh"] = copy.deepcopy(self.mstate), self.mfresh
            st["multi_other"], st["other_fresh"] = copy.deepcopy(self.mother), self.mother_fresh
        elif self.layout is not None and hasattr(self.layout, "tpl"):
            st["tpl"] = list(self.layout.tpl)
        return st


STORE_KEYS = {
    "cbWC": "wc", "cbWcCl": "wc_cl", "cbLav": "lav", "cbUrinal": "urinal", "cbDoorLeaf": "door_leaf",
    "cbWallFinish": "wall_finish", "cbFloorFinish": "floor_finish", "cbCeiling": "ceiling", "cbCeilingH": "ceiling_h",
    "cbLight": "light", "cbBaseWall": "base_wall", "cbDoorFamily": "door_family",
    "cbDwvOutlet": "dwv_outlet", "cbDwvSlope": "dwv_slope", "cbDwvPipeType": "dwv_pipe_type",
    "cbCwPipeType": "cw_pipe_type", "cbHwPipeType": "hw_pipe_type",
    "cbDuctType": "duct_type", "cbElecPanel": "elec_panel",
    "cbConduitType": "conduit_type", "cbOccupancy": "occupancy",
}
STORE_KEYS.update(MT.SETUP_KEYS)
COMBO_KEYS = tuple(STORE_KEYS)
SYSTEM_DEFAULT_KEYS = ("cw_pipe_type", "hw_pipe_type", "dwv_pipe_type", "duct_type", "elec_panel", "conduit_type")
TEXT_KEYS = ("tbCorridorW", "tbHingeOff", "tbCount", "tbPartition", "tbPsi", "tbElev", "tbLoss", "tbInvert",
             "tbTarget", "tbAlong", "tbDeep", "tbOffAlong", "tbOffDepth", "tbOccLoad", "tbMWet")
MULTI_ONLY = tuple(MT.SETUP_KEYS) + ("tbMWet",)
# What a multi-user room does not take from the settings: it has one entry door set over the plan, no accessories, ceiling
# or devices of its own yet, and is placed along a line.
FIT_TEXT = u"Hold a given size (else the smallest that passes)"
FIT_ROOM = u"Size: the picked room's walls hold it"
FIT_ROOM_TIP = (u"A room is picked, so its walls set the size and there is nothing to type here. To change the size, "
                u"take an offer that moves a wall. For a size of your own, click Pick room or line, press Esc and draw "
                u"a line along the corridor wall instead.")

SINGLE_ONLY = ("cbDoorLeaf", "rbSwingAuto", "rbSwingIn", "rbSwingOut", "tbHingeOff", "tbCorridorW", "tbCount", "chkMirror",
               "cbWcCl", "chkFloorDrain", "chkMirrorPrivacy", "chkTarget", "tbTarget", "accPanel", "cbFloorFinish",
               "cbCeiling", "cbLight", "chkClearances", "chkRefPlanes", "chkShowFams", "famPanel", "rbPlaceWall",
               "tbPartition", "chkHvacDuct", "cbDuctType", "chkElecCircuits", "cbElecPanel", "chkConduit", "cbConduitType",
               "tbPsi", "tbElev", "tbLoss")
EDIT_LOCKED = ("tbCount", "chkMirror", "chkBaseWalls", "cbBaseWall", "chkRoom", "rbWcLeft", "rbWcRight",
               "cbStepDoor", "cbStepWc")
# Controls of the context panel / placement: they act themselves, they don't just recompute.
CONTEXT_CONTROLS = ("pnlChecks", "lbPlumbing", "lbNotes", "cbSelFam", "pnlSelChecks", "chkSelInclude", "cbSelWall",
                    "tbSelOff", "cbSelDrop", "tbWallDim", "lbWallItems", "rbPlaceWall", "tbOffAlong",
                    "tbOffDepth", "pnlThemes", "pnlPresets", "cbStepDoor", "cbStepWc", "cbStepLav",
                    "cbStepUrinal", "cbOccupancy", "tbOccLoad", "txtCount",
                    "cbAuditDwv", "cbAuditWater", "cbAuditHvac", "cbAuditElec")
CHECK_KEYS = ("chkMirror", "chkUrinal", "chkFloorDrain", "chkBaseWalls", "chkClearances", "chkRefPlanes", "chkPipes",
              "chkRoom", "chkMirrorPrivacy", "chkDwv", "chkShowFams", "chkTarget", "chkFitSpace",
              "chkHvacDuct", "chkElecCircuits", "chkConduit")


def hinge_note(lay):
    """One line under the hinge side offset: what it does for the baby station."""
    need = C.ACC["baby"].proj + C.LEAF_HANDLE_GAP
    if "baby" not in lay.cfg.acc:
        return u"Side wall to the hinge jamb; 4\" is typical."
    if lay.swing != "in":
        return u"The baby station can go behind the door only when it swings in."
    b = lay.item("baby")
    if b is not None and b.rect is not None and R.behind_leaf_gap(lay.door, b.rect) is not None:
        return u"Baby station folds flat behind the open door; open it with the door closed."
    if lay.cfg.hinge_off < need - 0.01:
        return u"{0} or more lets the baby station go behind the open door.".format(C.fmt_ft_in(need))
    return u"No clear spot behind the door in this layout: the baby station is on another wall."


def finish_notes(lay, win):
    wf = win.sel("cbWallFinish")
    ff = win.sel("cbFloorFinish")
    ce = win.sel("cbCeiling")
    ch = win.sel("cbCeilingH")
    cfm, cont = getattr(lay, "exhaust", (70, 50))
    n_lights = len([i for i in lay.items if i.key.startswith("light")])
    out = [
        u"Walls: {0}. IBC 1210.2.2: smooth, hard, non-absorbent to 48\" AFF within 2' of WC/urinal.".format(wf.Label),
        u"Floor: {0}. IBC 1210.2.1: non-absorbent floor with 4\" cove base; ADA 302 firm, stable, slip resistant.".format(ff.Label),
        u"Ceiling: {0} at {1}.".format(ce.Label, ch.Label),
        u"Lighting: {0} fixture(s) (~1 per 50 sf), occupancy sensor control (IECC C405.2.1).".format(n_lights),
        u"Exhaust: {0} cfm intermittent / {1} cfm continuous (IMC Table 403.3.1.1, public toilet); ducted to the "
        u"outdoors, not recirculated (IMC 403.2.1).".format(cfm, cont),
        (u"Supply: {0} cfm grille (~{1:.0%} of exhaust) keeps the room negative; balance the rest through a door "
         u"undercut or transfer grille.".format(lay.supply, C.SUPPLY_RATIO) if lay.supply else
         u"Supply: none - make-up air by door undercut (3/4\" min) or transfer grille from the corridor."),
        u"Power: GFCI protection for every 125 V receptacle in a bathroom (NEC 210.8(B)(1)); receptacle beside the "
        u"lavatory, not over the basin; 15\"-48\" AFF (ADA 308).",
        u"Power: hand dryer on its own circuit, hardwired j-box at the dryer (typ. 120 V 20 A or 208-277 V per cut "
        u"sheet); exhaust fan, sensor faucet / flush valve transformers and any point-of-use water heater need power.",
        (u"Lighting control: ceiling occupancy sensor (dual technology) - sees the whole room even behind the door; "
         u"auto-off 20 min max (IECC C405.2.1.1)." if lay.item("occ_ceiling") is not None else
         u"Lighting control: wall-switch occupancy sensor, auto-off 20 min max (IECC C405.2.1.1); with an in-swing "
         u"door check the open leaf does not block its view, or use a ceiling sensor."),
        u"Exhaust fan: run with the lights / occupancy sensor (or continuous at the lower rate).",
        (u"Emergency light: battery unit over the door, 90 min (IBC 1008.3)." if lay.item("emergency") is not None else
         u"Emergency light: not required for toilet rooms of 300 sf or less (IBC 1008.3.3); owner standards may "
         u"still ask for one."),
        u"Door: {0}; hardware operable without tight grasping, 34\"-48\" AFF (ADA 404.2.7); privacy lock.".format(
            C.fmt_ft_in(lay.cfg.door_leaf) + " leaf"),
        u"Signage: tactile + Braille, latch side, 48\"-60\" AFF (ADA 703.4); all-gender pictogram if unisex.",
        u"Mirror bottom 40\" max over lavatory (ADA 603.3); coat hook 48\" max (ADA 603.4).",
        (u"Fire alarm: visual strobe on the wall, entire lens 80\"-96\" AFF (NFPA 72 18.5.5, IBC 907.5.2.3)."
         if lay.item("strobe") is not None else
         u"Fire alarm: if the building has notification appliances, add a visual strobe here (IBC 907.5.2.3)."),
        u"Blocking: in-wall blocking for grab bars (250 lbf, ADA 609.8), lavatory carrier, dispensers and baby station.",
        u"Cleanouts: at the base of the stack / end of the horizontal branch (IPC 708); keep them accessible.",
        u"Lavatory: insulate or guard exposed supply and drain pipes (ADA 606.5); tempered water 85-110 F at public hand-washing (IPC 416.5).",
    ]
    if lay.item("floor_drain") is not None:
        out.append(u"Floor drain: 2\" trap with trap primer or trap-seal device (IPC 1002.4); slope the floor 1:48 "
                   u"max inside clear floor / turning spaces (ADA 302, 304.2, 305.2); grate openings 1/2\" max.")
    else:
        out.append(u"Floor drain: not required by the IPC for a single-user toilet room; some health / local codes "
                   u"require one - check with the AHJ.")
    if lay.item("baby") is not None:
        out.append(u"Baby station: nothing mounted over it; hand dryer kept 18\" min to the side (air blast and "
                   u"noise at the infant); its open table must not block the door or the turning space.")
        if R.behind_leaf_gap(lay.door, lay.item("baby").rect) is not None:
            out.append(u"Baby station behind the door: opened only with the door closed - privacy lock with occupancy "
                       u"indicator, and a door stop that keeps the handle off the station.")
    if lay.cfg.urinal is not None:
        out.append(u"Urinal: privacy screen optional in a single-user room; keep it out of the WC clearance.")
    return out


# ---------------------------------------------------------------------------
# Placement
# ---------------------------------------------------------------------------
def pick_space(uidoc):
    """(Room, corridor wall): the Room selected or picked, then its wall. (None, None): Esc at the Room, there is none.
    Esc at the wall raises OperationCanceledException."""
    room = placing.selected_room(uidoc) or placing.pick_room(uidoc, u"restroom")
    if room is None:
        return None, None
    with forms.WarningBar(title="Pick the room's CORRIDOR WALL (where its door is, or goes)"):
        ref = uidoc.Selection.PickObject(ObjectType.Element, _WallsOnly(), "Pick the corridor wall")
    return room, uidoc.Document.GetElement(ref.ElementId)


def frame_on_line(b, lay, hand, t_in, count=1, pitch_in=0.0):
    """Room frame from a line along the corridor wall's room-side face (placing.Base)."""
    return frame_from(b.origin, b.origin + b.along, b.origin + b.into, lay, hand, t_in, count, pitch_in)


def space_text(sp):
    d = sp["door"]
    out = [u"{0}: {1} along the corridor x {2} deep between the walls.".format(
        sp["name"], C.fmt_ft_in(sp["along"]), C.fmt_ft_in(sp["deep"]))]
    out.append(u'Its door stays: {0:g}" leaf, swings {1}, hinge on the {2}.'.format(
        round(d["leaf"], 1), d["swing"], u"left" if d["left"] else u"right") if d is not None else
        u"No door yet: one of the door family in Options is placed.")
    if sp["obstacles"]:
        out.append(u"Planned around: {0}.".format(u", ".join(o[0] for o in sp["obstacles"])))
    return u" ".join(out)


def same_space(a, b):
    def num(sp):
        d = sp["door"] or {}
        wc = sp["wc"]
        return [sp["along"], sp["deep"], d.get("hinge", -1.0), d.get("leaf", -1.0)] + (
            list(wc[1]) if wc else []) + [
            x for o in sp["obstacles"] for x in o[1]]
    x, y = num(a), num(b)
    return len(x) == len(y) and all(abs(p - q) < 0.05 for p, q in zip(x, y)) and \
        (a["door"] or {}).get("swing") == (b["door"] or {}).get("swing") and \
        (a["door"] or {}).get("left") == (b["door"] or {}).get("left") and \
        a["door_id"] == b["door_id"] and \
        (a["wc"][2] if a["wc"] else None) == (b["wc"][2] if b["wc"] else None) and \
        [o[2] for o in a["obstacles"]] == [o[2] for o in b["obstacles"]]


def move_walls(doc, room, wall, sp, moves):
    """The room's walls moved out (inside the transaction group), and the room read again. ValueError: says why not."""
    RW.move(doc, room, [(sp["sides"][k], i / 12.0) for k, i in moves.items()])
    at, want = RS.read_space(doc, room, wall), L.moved_space(sp, moves)
    if abs(at["along"] - want["along"]) > 0.1 or abs(at["deep"] - want["deep"]) > 0.1:
        raise ValueError(u"The room did not come out as planned. Move the walls by hand; the layout follows.")
    return at


def build_in_room(doc, lay, frame, opts, fams, calc, settings, sp):
    """Build in an existing room (roomscene.read_space): its walls, door and Room stay and get the restroom's ID; a
    door is added when there is none."""
    def finish(placed, notes):
        pr, room = placed[0], doc.GetElement(sp["room"])
        if held is not None:                # the WC that stands there is the restroom's WC
            old = doc.GetElement(MS.eid(held))
            if old is not None:
                B.tag(old, pr.rid, "wc")
                notes.append(u"The WC that stands in the room is kept; the layout is built around it.")
        door = doc.GetElement(sp["door_id"]) if sp["door_id"] is not None else None
        if door is None:
            doc.Regenerate()
            door = E.set_door(doc, None, opts.door_symbol, lay, pr.fr, pr.fr.level, notes, u"Door",
                              wall=doc.GetElement(sp["wall"]))
        for e, role in ((door, "door"), (room, "room")):
            if e is not None:
                B.tag(e, pr.rid, role)
        return [room.Id]
    held = getattr(lay.cfg, "held_wc", None)
    if held is not None:                    # not placed again, and kept by every Update (edit.update)
        opts = copy.copy(opts)
        opts.keep = set(opts.keep or ()) | {"wc"}
        settings = dict(settings or {}, held_wc=int(held))
    return B.build(doc, lay, frame[0], frame[1], frame[2], sp["level"], opts, fams, calc, settings=settings,
                   after=finish)


class _WallsOnly(ISelectionFilter):
    def AllowElement(self, e):
        return isinstance(e, Wall)

    def AllowReference(self, ref, pt):
        return False


def pick_frame_wall(doc, uidoc, lay, hand, t_in, count, pitch_in, off_along, off_depth):
    """Place against a wall: pick the corridor wall, then a point on the room side near the end to measure
    from. The room's corner is off_along (inches) from that end of the wall's location line, and its
    corridor-side face is off_depth from the wall's room-side face."""
    sel = uidoc.Selection
    with forms.WarningBar(title="1/2  Pick the CORRIDOR WALL the room is placed against"):
        ref = sel.PickObject(ObjectType.Element, _WallsOnly(), "Pick the corridor wall")
    wall = doc.GetElement(ref.ElementId)
    crv = getattr(wall.Location, "Curve", None)
    if crv is None or crv.GetType().Name != "Line":
        raise ValueError(u"pick a straight wall.")
    with forms.WarningBar(title="2/2  Pick a point on the ROOM SIDE of the wall, near the end to measure from"):
        c = sel.PickPoint("Pick a point on the room side, near the end to measure from")
    return frame_on_wall(wall, c, lay, hand, t_in, count, pitch_in, off_along, off_depth)


def frame_on_wall(wall, c, lay, hand, t_in, count, pitch_in, off_along, off_depth):
    """Room frame against a straight wall; c: a point on the room side, nearer the end measured from."""
    crv = wall.Location.Curve
    p0, p1 = crv.GetEndPoint(0), crv.GetEndPoint(1)
    p0, p1 = XYZ(p0.X, p0.Y, 0.0), XYZ(p1.X, p1.Y, 0.0)
    c = XYZ(c.X, c.Y, 0.0)
    S, E_ = (p0, p1) if c.DistanceTo(p0) <= c.DistanceTo(p1) else (p1, p0)
    D_ = (E_ - S).Normalize()
    N = XYZ(-D_.Y, D_.X, 0.0)
    if (c - S).DotProduct(N) < 0:
        N = XYZ(-N.X, -N.Y, 0.0)
    a = S + D_.Multiply(off_along * B.IN) + N.Multiply(wall.Width / 2.0 + off_depth * B.IN)
    return frame_from(a, a + D_, a + N, lay, hand, t_in, count, pitch_in)


def frame_from(a, b, c, lay, hand, t_in, count=1, pitch_in=0.0):
    """Room frame from the start corner a (on the corridor wall's room-side face), a point b along that
    wall the way the room / row runs, and a point c on the room side."""
    P_ = XYZ(b.X - a.X, b.Y - a.Y, 0.0)
    if P_.GetLength() < 1e-3:
        return None
    P_ = P_.Normalize()
    Y = XYZ(-P_.Y, P_.X, 0.0)
    if XYZ(c.X - a.X, c.Y - a.Y, 0.0).DotProduct(Y) < 0:
        Y = XYZ(-Y.X, -Y.Y, 0.0)
    R = XYZ(Y.Y, -Y.X, 0.0)                    # the viewer's right, looking into the room from the corridor
    f, Wx, Dy = L.view(lay, hand)
    IN = B.IN
    xoff = 0.0 if R.DotProduct(P_) > 0 else -(Wx + 2.0 * t_in)
    p0 = XYZ(a.X, a.Y, 0.0)

    def world(u, v):
        x, y = f(u, v)
        return p0 + R.Multiply((x + t_in + xoff) * IN) + Y.Multiply((y + t_in) * IN)

    origin = world(-t_in, -t_in)
    U = (world(1.0, 0.0) - world(0.0, 0.0)).Normalize()
    V = (world(0.0, 1.0) - world(0.0, 0.0)).Normalize()
    if count > 1 and U.DotProduct(P_) < 0:
        origin = origin + P_.Multiply((count - 1) * pitch_in * IN)     # copies run back toward the start
    return origin, U, V


def needed_families(lay, opts):
    names = set()
    for it in lay.items:
        if it.family and it.family not in opts.substitutes:
            names.add(it.family)
    if opts.light_symbol is None:
        names.add("ODI - LED Troffer 2x2")
    return sorted(names)


def _ensure(doc, lay, opts, resources_dir):
    notes = {}
    for n, (sym, rec) in PF.resolve(doc, resources_dir, needed_families(lay, opts), notes).items():
        if n == ST.TROFFER.family:                  # your standard families (Prepare Family)
            opts.light_symbol = sym
        else:
            opts.substitutes[n], opts.standards[n] = sym, rec
    names = needed_families(lay, opts)
    with forms.ProgressBar(title="Loading ODI restroom families ({value} of {max_value})") as pb:
        def prog(i, n, name):
            pb.update_progress(i, n)
        fams, how = F.ensure_families(doc, HOST_APP.app, resources_dir, names, prog)
    return fams, dict(how, **notes)


def _options(win, count=1):
    bw = win.sel("cbBaseWall")
    df = win.sel("cbDoorFamily")
    light = win.sel("cbLight")
    return B.BuildOptions(
        wall_finish=win.sel("cbWallFinish"), floor_finish=win.sel("cbFloorFinish"), ceiling=win.sel("cbCeiling"),
        ceiling_h=win.sel("cbCeilingH").inches, base_walls=win.chk("chkBaseWalls") and win.edit is None,
        base_wall_type=getattr(bw, "wall_type", None) if bw else None,
        door_symbol=getattr(df, "symbol", None) if df else None,
        light_symbol=getattr(light, "symbol", None), clearances=win.chk("chkClearances"),
        ref_planes=win.chk("chkRefPlanes"), pipes=win.chk("chkPipes"), count=count,
        partition_in=_f(win.c["tbPartition"].Text, B.DEFAULT_PARTITION_IN),
        mirror_alternate=win.chk("chkMirror"), rooms=win.chk("chkRoom") and win.edit is None,
        substitutes=win.substitutes(), dwv=win.chk("chkDwv"))


def _audit_actions(win):
    """Return {discipline: effective_action} combining UI toggles, audit decisions, and cbAudit* overrides."""
    decisions = getattr(win, "audit_decisions", None) or {}
    chk_map = {
        "dwv": win.chk("chkDwv"),
        "water": win.chk("chkPipes"),
        "hvac": win.chk("chkHvacDuct"),
        "elec": win.chk("chkElecCircuits") or win.chk("chkConduit"),
    }
    cb_map = {
        "dwv": "cbAuditDwv",
        "water": "cbAuditWater",
        "hvac": "cbAuditHvac",
        "elec": "cbAuditElec",
    }
    actions = {}
    controls = getattr(win, "c", None) or {}
    for disc in ("dwv", "water", "hvac", "elec"):
        if not chk_map[disc]:
            actions[disc] = SA.ACTION_SKIP
            continue
        cb = controls.get(cb_map[disc])
        sel = cb.SelectedItem if cb is not None else None
        override = sel.Key if sel is not None else "auto"
        if override and override != "auto":
            actions[disc] = override
            continue
        dec = decisions.get(disc)
        actions[disc] = dec.action if dec is not None else SA.ACTION_ADD_NEW
    return actions


def _run_systems(doc, win, restroom_ids, extra_rids=None):
    """Bring the pipes, ducts, conduit and circuits of the rows holding these restrooms up to date (systems.build). In a
    room that was there already the audit says what is kept. Returns systems.Lines."""
    st = win.save_store()
    space = getattr(win, "space", None)
    in_room = space is not None and getattr(win, "edit", None) is None
    actions = _audit_actions(win)
    lines = SYS.Lines()
    if in_room:
        for disc, name in (("dwv", u"Drain"), ("water", u"Water")):
            dec = (getattr(win, "audit_decisions", None) or {}).get(disc)
            if actions[disc] == SA.ACTION_KEEP_TIEIN:
                lines.append(u"{0}: what stands is kept ({1}).".format(name, dec.existing_summary if dec is not None
                                                                     else u"sized"))
        if SA.ACTION_CONNECT_EXACT in (actions["dwv"], actions["water"]):
            _connect_matching(doc, space.get("room"), lines)
    else:                                   # the tool's own: an update, whatever the audit says of it
        actions = dict((k, SA.ACTION_SKIP if v == SA.ACTION_SKIP else None) for k, v in actions.items())
    done = SYS.build(doc, restroom_ids, SYS.options(st), SYS.wanted(st, actions),
                     SYS.circuit_options(st, actions["elec"]), extra_rids)
    lines.ok = lines.ok and done.ok
    lines.extend(done)
    return lines


def _connect_matching(doc, room_id, lines):
    """Join the fixtures to the pipe ends that already meet them in a room the tool did not build."""
    from adarestroom import tiein as TI
    room = doc.GetElement(room_id) if room_id is not None else None
    try:
        rr = RS.read_room(doc, room) if room is not None else None
        if rr is None or not rr.ok:
            return
        plan = TI.direct_connection_plan(doc, room, rr.found)
        if plan["issues"]:
            raise ValueError(u"; ".join(plan["issues"][:5]))
        n = TI.apply_direct_connections(doc, room, rr.found, plan) if plan["pairs"] else 0
        lines.append(u"{0} matching pipe end(s) connected.".format(n))
    except Exception as ex:
        lines.ok = False
        lines.append(u"Fix: the matching pipe ends were not connected ({0})".format(ex))


def _plumbing_failed(lines):
    """True when a result (systems.Lines) leaves something to fix."""
    return not getattr(lines, "ok", True)


def _apply_layout_and_networks(doc, win, build_layout, extra_rids=None):
    """Commit the restroom layout, then its pipes, ducts, conduit and circuits: those failing leaves the layout."""
    from Autodesk.Revit.DB import TransactionGroup, TransactionStatus
    whole = TransactionGroup(doc, "ODI restroom")       # one Undo for the walls, the layout and its systems
    if whole.Start() != TransactionStatus.Started:
        raise RuntimeError(u"Could not start the restroom's transaction group.")
    group = TransactionGroup(doc, "ODI restroom layout and plumbing")
    try:
        if group.Start() != TransactionStatus.Started:
            raise RuntimeError(u"Could not start the restroom layout transaction group.")
        result = build_layout()
        if group.Assimilate() != TransactionStatus.Committed:
            raise RuntimeError(u"Restroom layout transaction group did not commit.")
    except Exception as ex:
        status = TransactionStatus.RolledBack
        try:
            if group.GetStatus() == TransactionStatus.Started:
                status = group.RollBack()
        finally:                                        # never left open, whatever failed
            if whole.GetStatus() == TransactionStatus.Started:
                whole.RollBack()
        if status != TransactionStatus.RolledBack:
            raise RuntimeError(u"Restroom build failed ({0}); rollback returned {1}. Review the model."
                               .format(ex, status))
        raise
    try:
        lines = _run_systems(doc, win, result["restrooms"], extra_rids)
    finally:
        whole.Assimilate()                              # the layout stays also when a system failed
    return result, lines


def _summary(win, lay, opts, fam_notes, res, head, extra=None):
    built = [n for n, h in fam_notes.items() if h.startswith("built")]
    failed = [u"{0}: {1}".format(n, h) for n, h in fam_notes.items() if h.startswith("failed")]
    lines = head + [
        u"Clear size: {0} x {1} ({2:.1f} sf), {3}".format(C.fmt_ft_in(lay.W), C.fmt_ft_in(lay.D), lay.area_sf, lay.describe()),
        u"ADA: {0} passed, {1} failed, {2} warning(s)".format(
            len([c for c in lay.checks if c.ok]), len(lay.failures), len(lay.warnings)),
        u"",
    ] + P.summary_lines(win.calc)
    yours = sorted(n for n, h in fam_notes.items() if h.startswith("yours"))
    if built:
        lines += [u"", u"Families generated into _Resources: {0}".format(len(built))]
    if yours:
        lines += [u"", u"Your own families used as-is ({0}): {1}".format(len(yours), u", ".join(yours))]
    if opts.substitutes:
        lines += [u"", u"Picked families ({0}):".format(len(opts.substitutes))] + [
            u"  {0} -> {1} : {2}".format(k.replace("ODI - ", ""), s.FamilyName, B.elem_name(s))
            for k, s in sorted(opts.substitutes.items())]
    if failed:
        lines += [u"", u"Family problems:"] + failed
    if res["notes"]:
        lines += [u"", u"Notes:"] + res["notes"]
    lines += extra or []
    win._dispatch(lambda: win._show_placed(lines))
    return u"  " + SV.headline(lay.checks)


def _confirm_failures(lay, verb):
    if lay.passed:
        return True
    res = forms.alert(u"This layout fails {0} ADA check(s):\n\n- {1}\n\n{2} anyway?".format(
        len(lay.failures), u"\n- ".join(c.text for c in lay.failures[:8]), verb),
        options=[verb + " anyway", "Cancel"])
    return res == verb + " anyway"


def _role_label(role):
    for key, label, _d in ACC_CHOICES:
        if key == role or (key == "supply" and role == "supply_grille"):
            return label
    return {"wc": "Water closet", "lav": "Lavatory", "urinal": "Urinal", "grab_side": "Side grab bar",
            "grab_rear": "Rear grab bar", "tp": "Toilet paper dispenser", "floor_drain": "Floor drain",
            "exhaust_fan": "Exhaust fan"}.get(role, role.replace("_", " "))


def view_walls(lay, hand):
    """The room's walls as the user sees them from the corridor (door wall at the bottom):
    {view wall: (canonical wall, start, sign, length)} where the view offset of a point `along` the wall
    is start + sign * along (x for the door / back walls from the left corner, y for the side walls from
    the door-wall corner), plus "canon": {canonical wall: view wall}."""
    f, Wx, Dy = L.view(lay, hand)
    out, canon = {}, {}
    for w in ("front", "back", "left", "right"):
        Lw = L.wall_length(w, lay.W, lay.D)
        x0, y0 = f(*L.wall_point(w, 0.0, 0.0, lay.W, lay.D))
        x1, y1 = f(*L.wall_point(w, Lw, 0.0, lay.W, lay.D))
        if abs(y1 - y0) < 1e-6:
            vw = "door" if (y0 + y1) / 2.0 < Dy / 2.0 else "back"
            start, sign = x0, (1.0 if x1 > x0 else -1.0)
        else:
            vw = "left" if (x0 + x1) / 2.0 < Wx / 2.0 else "right"
            start, sign = y0, (1.0 if y1 > y0 else -1.0)
        out[vw] = (w, start, sign, Lw)
        canon[w] = vw
    out["canon"] = canon
    return out


def view_offset(vm, canon_wall, along):
    vw = vm["canon"][canon_wall]
    _w, start, sign, _l = vm[vw]
    return start + sign * along


def with_user_pins(cfg, lay, hand, user_pins):
    """cfg with the user's placements (view wall + offset) as engine pins for this layout."""
    vm = view_walls(lay, hand)
    c2 = copy.copy(cfg)
    pins = dict(cfg.pins)
    for key, p in user_pins.items():
        m = vm.get(p.get("vwall"))
        if m is None or (p.get("tpl") and tuple(p["tpl"]) != tuple(lay.tpl)):
            continue
        canon, start, sign, Lw = m
        off = float(p["off"])
        pin = dict(wall=canon, w=p.get("w"), d=p.get("d"), z0=p.get("z0"), z1=p.get("z1"))
        for k in ("soft", "loose"):
            if p.get(k):
                pin[k] = True
        if key in cfg.pins:                     # where the model has it: how far an update takes it (edit._kept_move)
            pin["model"] = (cfg.pins[key]["wall"], cfg.pins[key]["along"], bool(cfg.pins[key].get("from_hi")))
        if sign > 0:
            pin["along"] = off - start
        else:                               # the view's corner is the wall's far end: hold it there on resize
            pin["along"], pin["from_hi"] = Lw - (start - off), True
        pins[key] = pin
    c2.pins = pins
    return c2


def hand_for(allow, tpl, pref):
    """The WC side that shows template `tpl` the way the placement steps say (prefer `pref`)."""
    tpl = tuple(tpl)
    hands = allow.get((tpl[0], tpl[1], tpl[3])) or allow.get((tpl[0], tpl[1], None)) or ()
    if not hands or pref in hands:
        return pref
    return hands[0]


def layout_steps(lay, hand):
    """The four placement steps a layout has, seen from the corridor (values of STEP_*)."""
    vm, end = L.view_map(lay.cfg, lay.door_pos, hand)
    out = {"door": end, "wc": L.WC_ORIENT[lay.door_wall]}
    lav = lay.item("lav")
    if lav is not None and lav.wall:
        out["lav"] = "beside" if lav.wall == "back" else vm[lav.wall]
    ur = lay.item("urinal")
    out["urinal"] = vm[ur.wall] if (ur is not None and ur.wall) else "none"
    return out


def ghost_insts(lay, allowed):
    """Sprite insts of the allowed items the layout left out, where they would go (same template / size)."""
    if lay is None:
        return []
    have = set(it.key for it in lay.items)
    missing = [k for k in allowed if k not in have]
    if not missing:
        return []
    c3 = copy.copy(lay.cfg)
    c3.acc = set(lay.cfg.acc) | set(missing)
    c3.acc_drop = set()
    c3.grab_vert = lay.cfg.grab_vert or "grab_vert" in missing
    g = L.evaluate(c3, lay.W, lay.D, lay.tpl, quick=True)
    return [i for i in L.scene_of(g).insts if i.key in missing and i.body is not None]


def _failing_keys(lay):
    keys = set()
    for c in lay.failures:
        keys |= set(c.keys or ())
        if c.zone:
            keys.add(c.zone)
    return keys


def find_fixes(lay, inp):
    """Single changes that make a failing layout pass (or fail less), each one tried on the rules.
    Returns [dict(label, detail, action, payload, left)] best first; left = failures that remain."""
    cfg, tpl, W, D = lay.cfg, tuple(lay.tpl), lay.W, lay.D
    held = inp["mode"] != "optimum"
    n0 = len(lay.failures)
    bad = _failing_keys(lay)
    out = []

    def add(label, test, action, payload, why=u""):
        if test is None:
            return
        left = len(test.failures)
        if left >= n0:
            return
        detail = u"passes every check" if test.passed else u"{0} of {1} failures fixed".format(n0 - left, n0)
        if why:
            detail = why + u"  ·  " + detail
        out.append(dict(label=label, detail=detail, action=action, payload=payload, left=left))

    # 1. size: the smallest room where everything you chose passes (when the size is held, or pins clash)
    in_room = inp["mode"] == "room"
    if in_room:
        return room_fixes(lay, inp)
    sized = L._template_best(cfg, tpl) if not in_room else None
    if sized is not None and (held or abs(sized.W - W) > 0.01 or abs(sized.D - D) > 0.01):
        a, d = L.user_dims(sized)
        add(u"Resize to {0} x {1} ({2:.1f} sf)".format(C.fmt_ft_in(a), C.fmt_ft_in(d), sized.area_sf), sized,
            "size", (a, d), u"smallest room where your choices pass")
    # 2. an item you placed: let the layout place it again
    for key in sorted(inp.get("user_pins") or ()):
        if key in bad:
            c2 = copy.copy(cfg)
            c2.pins = dict((k, v) for k, v in cfg.pins.items() if k != key)
            add(u"Let the layout place the {0}".format(_role_label(key).lower()), L.evaluate(c2, W, D, tpl),
                "unpin", key)
    # 3. leave out an accessory that is in the way
    for key in sorted(bad):
        if key in cfg.acc and key not in ("switch", "sign"):
            add(u"Leave out the {0}".format(_role_label(key).lower()),
                L.evaluate(L._relaxed(cfg, acc=set(cfg.acc) - {key}), W, D, tpl), "drop", key)
    # 4. the other door swing
    other = "out" if tpl[2] == "in" else "in"
    if not L.corridor_blocks(cfg, other) and not (in_room and inp["space"]["door"]):
        t2 = (tpl[0], tpl[1], other, tpl[3])
        add(u"Swing the door {0}".format(other), L.evaluate(cfg, W, D, t2), "tpl", t2)
    # 5. another arrangement at this size (held size only: otherwise the chips show them)
    if held and not in_room:
        n = 0
        for l2 in space_layouts(cfg, *L.user_dims(lay)):
            if tuple(l2.tpl) != tpl and l2.passed:
                add(u"Use the layout: " + chip_label(l2), l2, "tpl", tuple(l2.tpl), u"same size")
                n += 1
                if n >= 2:
                    break
    out.sort(key=lambda f: (f["left"], 0 if f["action"] != "size" else 1))
    seen, uniq = set(), []
    for f in out:
        if f["label"] not in seen:
            seen.add(f["label"])
            uniq.append(f)
    return uniq[:6]


def room_fixes(lay, inp):
    """What makes a selected room pass, the least change first, each tried: another arrangement within its walls, then
    the wall that moves least (two when no single one does it), then one thing left out. As find_fixes."""
    cfg, space, allow, limits = inp["cfg"], inp["space"], inp["allow"], inp.get("limits")
    ok = u"passes every check"
    out = []

    def add(label, action, payload, why):
        out.append(dict(label=label, detail=why + u"  ·  " + ok, action=action, payload=payload, left=0))
    free = L._relaxed(cfg, only=None, sewer_hands=None)
    steps = bool(cfg.only)
    if L.room_passes(cfg, space, allow):
        add(u"Arrange the rest again", "again", None, u"the items you placed or the layout you picked let go")
    elif steps and L.room_passes(free, space, None):
        add(u"Another arrangement within these walls", "free", None, u"the placement steps and the WC's corner back to Auto")
    if out:
        return out
    walls = L.least_moves(cfg, space, allow, limits)
    unread = [k for k in inp.get("unread") or () if k != "front"]
    if not walls and unread:                    # walls not read stay: would moving one in Revit do it?
        free_limits = dict(limits or {})
        for k in unread:
            free_limits[k] = None
        for m in L.least_moves(cfg, space, allow, free_limits)[:1]:
            out.append(dict(label=u"", detail=u"", action="hint", payload=m, left=0))
    n = 2 if walls and len(walls[0]) == 1 else 1
    for m in walls[:n]:
        add(u"Move walls", "walls", (m, False), u"one wall, as little as it takes" if len(m) == 1 else
            u"no single wall does it")
    if steps and (not walls or len(walls[0]) > 1 or sum(walls[0].values()) > 6):      # the corner you asked for may cost more than another one
        best = L.least_moves(free, space, None, limits)[:1]
        if best and (not walls or (len(best[0]), sum(best[0].values())) < (len(walls[0]), sum(walls[0].values()))):
            add(u"Move walls", "walls", (best[0], True), u"less, with the WC where it fits best")
    for key in sorted(cfg.acc):
        if key in C.ACC and key not in ("switch", "sign") and \
                L.room_passes(L._relaxed(cfg, acc=set(cfg.acc) - {key}), space, allow):
            add(u"Leave out the {0}".format(_role_label(key).lower()), "drop", key, u"within these walls")
    if cfg.urinal is not None:
        c2 = L._relaxed(cfg, urinal=None, only=frozenset((l, d, None) for l, d, _u in cfg.only) if cfg.only else None)
        if L.room_passes(c2, space, dict(((l, d, None), h) for (l, d, _u), h in (allow or {}).items()) or None):
            add(u"Leave out the urinal", "drop", "urinal", u"within these walls")
    return out[:7]


def nothing_passes(limits, name):
    """What How to pass says when nothing tried makes a selected room pass: what was tried, the walls named (name(side))
    only when they could move. limits: wall_limits()."""
    movable = [k for k in L.MOVE_SIDES if (limits or {}).get(k, 0 if k == "front" else None) != 0]
    if not movable:
        return (u"Nothing tried makes it pass here: not another arrangement, not leaving one thing out. No wall of the room "
                u"can be moved from here.")
    names = [name(k) for k in movable]
    walls = names[0] if len(names) == 1 else u", ".join(names[:-1]) + u" or " + names[-1]
    return (u"Nothing tried makes it pass here: not another arrangement, not {0} moved out as far as {1} (up to {2}), not "
            u"leaving one thing out.".format(walls, u"it can" if len(names) == 1 else u"each can", C.fmt_ft_in(L.MOVE_MAX)))


def space_layouts(cfg, along, depth):
    """Every template laid out in a given space (along the corridor x depth), best first."""
    out = []
    for tpl in L.templates(cfg):
        wall = L.parse_door(tpl[1])[0]
        W, D = (along, depth) if wall in ("front", "back") else (depth, along)
        lay = L.evaluate(cfg, W, D, tpl)
        out.append(((len(lay.failures),) + L.rank(cfg, lay)[1:], lay))
    out.sort(key=lambda x: x[0])
    return [l for _k, l in out]


def distinct(lays, n):
    out, seen = [], set()
    for l in lays or ():
        k = l.short()
        if k in seen:
            continue
        seen.add(k)
        out.append(l)
        if len(out) >= n:
            break
    return out


def chip_label(lay):
    """Short name of an arrangement for a theme chip."""
    bits = [{"front": u"WC faces door", "back": u"WC on door wall", "right": u"WC side-on",
             "left": u"WC side-on, by door"}[lay.door_wall]]
    lav = lay.item("lav")
    if lav is not None and lav.wall != "back":
        bits.append(u"lav " + lay.rel(lav.wall).replace(u"on the ", u"").replace(u"facing the door", u"opposite"))
    ur = lay.item("urinal")
    if ur is not None:
        bits.append(u"urinal " + (u"by WC" if ur.wall == "back" else
                                  lay.rel(ur.wall).replace(u"on the ", u"").replace(u"facing the door", u"opposite")))
    if lay.swing == "out":
        bits.append(u"out-swing")
    return u", ".join(bits)


def _plan_of(cfg, info, tpl):
    """The layout the placed room was built from (its stored template at the built size)."""
    if tpl:
        try:
            return L.evaluate(cfg, info.W, info.D, tuple(tpl))
        except Exception:
            pass
    return L.fit_fixed(cfg, info.W, info.D)
