# -*- coding: utf-8 -*-
"""Walk-In Cooler: one modeless window (same concept as the ADA Restroom window).

The window follows docs/UI_STANDARD.md and is built with odishared.ui: theme (no styles or colours of its own),
form (the settings, from the list in formview.py), severity and checks, review markers, and window (one window per
tool, the busy state). Results are said in the window: the status bar, the Checks list and Numbers; a dialog only
asks a question (place with checks that fail, move a wall, doors that were moved, panels to share).

  Tabs       Create lays out a new cooler or changes the placed one that is selected; Check reads a placed one.
  Chips      box type, display-door count, clear depth, product: one click re-plans the cooler.
  Settings   on the left, Revit-style Properties: Room, Box, Doors, Shelving, Lighting and power, Refrigeration,
             Electrical service. Every change re-runs the engine (loadcalc, electrical, rules) and the plan.
  Plan       the box as it will be built, seen from the sales floor; click an item for its properties.
  Results    on the right: Checks (to fix, to look at, met; a failing check offers its fixes) and Numbers
             (refrigeration, load calculation, panel order, electrical; for a placed cooler what is installed).
  Check      the placed cooler read back from the model (reader.py): its items where they stand, the equipment
             installed, code checks, pipes and clearances; it follows the selection and every change in Revit.
  Room       docs/LAYOUT_STANDARD.md: in a Room every wall and end is tried (standing.py) and the largest cooler shown, or
             the size the user typed; again after every change in the model. What does not fit gets offers, the least
             change first (offers.py); a room wall moves only on Place, after a question. No room: the smallest cooler
             for the doors or the storage area (smallest.py).
  Units      a placed cooler is never a Revit group: its parts carry ODI Unit ID (Select unit selects them all), a
             copy becomes a unit of its own, parts the user moved stay on Update and deleted ones are made again.
             While a placed cooler is edited, changes that leave its size alone go to the model at once.
  Place      builds in the room, or along the line of the back wall (odishared/placing.py: a reference plane, wall
             or line, picked with Pick room or line... or asked for on Place), and groups the cooler; with a placed cooler selected when the window opens (or right after placing), the button updates that
             cooler in place. With a room selected when the window opens, the cooler is fitted to it.

Revit work (picks, transactions, reading the selection) runs in Revit's API context (execute_in_revit_context).
The design settings are stored with the placed cooler and read back when it is edited. (Revit / IronPython.)"""

import io
from odishared import jsontext as json
import os
import traceback

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

import System
from System import Action, TimeSpan
from System.Collections.Generic import List
from System.Windows import FontWeights, TextWrapping, Thickness, Visibility
from System.Windows.Controls import Button, Grid, ColumnDefinition, StackPanel, TextBlock, WrapPanel
from System.Windows import GridLength, GridUnitType
from System.Windows.Input import Key, Keyboard, ModifierKeys
from System.Windows.Threading import DispatcherTimer

from Autodesk.Revit.DB import ElementId, TransactionGroup
from Autodesk.Revit.Exceptions import OperationCanceledException

from pyrevit import forms, script, HOST_APP
from pyrevit.revit import events
try:
    from pyrevit import EXEC_PARAMS
except Exception:
    EXEC_PARAMS = None

from walkincooler import arrange as AR
from walkincooler import builder as B
from walkincooler import calcsheet as CS
from walkincooler import calcview as CV
from walkincooler import catalog as C
from walkincooler import electrical as E
from walkincooler import formview as FV
from walkincooler import offers as OF
from walkincooler import layout as LY
from walkincooler import loadcalc as LC
from walkincooler import panels as PN
from walkincooler import planview as PV
from walkincooler import reader as RD
from walkincooler import roomfit as RO
from walkincooler import roomread as RR
from walkincooler import shape as SH
from walkincooler import smallest as SM
from walkincooler import standing as ST
from walkincooler import clash as CX
from walkincooler import rules as R
from walkincooler.viewmodel import format_feet_inches
from odishared import placing
from odishared.ui import checks as UC
from odishared.ui import review as UR
from odishared.ui import severity as SV
from odishared.ui import theme as UT
from odishared.ui import window as UW

ENVVAR_KEY = "ODI_WALKIN_COOLER_WINDOW"
# The kind of plan item a check is about, by the check's key: where its marker goes on the plan.
MARK_KINDS = {"aisle": "aisle", "front_space": "aisle", "entry_space": "entry", "closer": "entry",
              "safety_release": "entry", "entrapment_alarm": "entry", "glass": "door", "heated_frame": "door",
              "evap_fit": "evap", "evap_clear": "evap", "fans": "evap", "condensate": "evap", "drain_drop": "evap",
              "drain_sink": "sink", "drain_beside": "beside", "lighting": "light", "light_eff": "light",
              "egress_light": "light", "off_floor": "shelf", "roof_edge": "cu", "roof_ref": "cu", "roof_access": "cu",
              "roof_moved": "cu", "intake": "cu", "service_rcpt": "cu", "disconnect": "cu", "cu_circuit": "cu",
              "cu_breaker": "cu"}
DOOR_CHIPS = (3, 5, 8, 11, 15)
DEPTH_CHIPS = (8.0, 10.0, 12.0)
PRODUCT_CHIPS = ("general", "beverage", "dairy", "produce", "meat")
LEGEND_REAL = (u"The cooler as it stands in the model: equipment, shelving, lights and pipes where they are now. Click "
               u"an item for its properties. Change a setting to preview it.")
LEGEND_PREVIEW = (u"Preview of the change, not in the model yet: click Update. Dashed blue: proposed unit cooler and its "
                  u"air throw.")
NO_ROOM = u"No room picked: Place… asks for the line of the back wall and the cooler's side of it."
LINE_PICKED = u"The line of the back wall is picked: Place… builds the cooler on it."
REAL_SECTION = {"evap": "refrigeration", "cu": "refrigeration", "shelf": "shelving", "light": "lighting",
                "entry": "doors", "aisle": "box"}
LEGEND = {False: u"Plan, seen from the sales floor. Click an item for its properties. Dashed blue: proposed unit cooler "
                 u"and its air throw.",
          True: u"The cooler as it stands in the model. Click an item to select it in Revit. Dashed purple: condensing "
                u"unit on the roof. Pipes: blue suction, brown liquid, green condensate."}
FIX_KEYS = ("panel_in", "refrigerant", "safety", "max_evaporators", "floor_insulated", "box_lights",
            "offer", "fit_room", "front_in", "entry_in", "entry_side", "ref", "doors", "depth",
            "turn", "entry_end", "doors2", "depth2", "add_missing", "share", "enter", "turn_lights", "reset_moves",
            "accept", "clash_fix", "show")
# The fixes that change the placed cooler itself: the only ones offered while checking one.
MODEL_FIX_KEYS = ("add_missing", "share", "enter", "turn_lights", "reset_moves", "accept", "clash_fix", "show")
SIZE_KEYS = ("Shape", "Turn", "DoorsFace", "EntryEnd", "DoorCount", "DoorCount2", "ClearDepthFt", "ClearDepth2Ft")


def _tb(text, color="KitText", bold=False, size=None, margin=None, wrap=True):
    """A line of text in a kit brush (KitText, KitTextLight, KitFail...): it follows the theme."""
    t = TextBlock()
    t.Text = text
    t.SetResourceReference(TextBlock.ForegroundProperty, color)
    if bold:
        t.FontWeight = FontWeights.SemiBold
    if size:
        t.FontSize = size
    if margin is not None:
        t.Margin = Thickness(*margin)
    if wrap:
        t.TextWrapping = TextWrapping.Wrap
    return t


def _kv(label, value, bold=False):
    """A label | value row (value right-aligned)."""
    g = Grid()
    c0, c1 = ColumnDefinition(), ColumnDefinition()
    c0.Width = GridLength(1, GridUnitType.Star)
    c1.Width = GridLength.Auto
    g.ColumnDefinitions.Add(c0)
    g.ColumnDefinitions.Add(c1)
    a = _tb(label, "KitText", bold)
    b = _tb(value, "KitText", bold, wrap=False)
    b.Margin = Thickness(8, 0, 0, 0)
    Grid.SetColumn(b, 1)
    g.Children.Add(a)
    g.Children.Add(b)
    g.Margin = Thickness(0, 1, 0, 1)
    return g


def _eid(i):
    try:
        return ElementId(System.Int64(i))
    except Exception:
        return ElementId(int(i))


class VMO(object):
    """An entry of a list filled by the window."""

    def __init__(self, label):
        self.Label = label


def _btuh(x):
    return u"{0:,.0f} Btu/h".format(x)


def _ft(x):
    return "{0:.4f}".format(x).rstrip("0").rstrip(".")


def _panel_order(vm):
    """panels.takeoff for the window's settings ([] while they are incomplete)."""
    try:
        ws = SH.wings(vm)
        if not ws:
            return []
        t = vm.SelectedPanelThickness.thickness_ft
        return PN.takeoff(ws, vm.SelectedCeilingHeight.height_ft + t, vm.SelectedDoorSize.height_ft,
                          bool(vm.FloorInsulated))
    except Exception:
        return []


def _doors(p):
    return u" + ".join(u"{0}".format(w.door_n) for w in p.wings) or u"{0}".format(p.door_n)


class CoolerWindow(forms.WPFWindow, UW.Bridge):
    def __init__(self, resources_dir):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "app.xaml"),
                                 handle_esc=False, set_owner=True)
        UT.apply(self)
        self.bridge(busy_buttons=[self.btnPick, self.btnPlane, self.btnNew])
        self.view = None              # formview.View: the settings column
        self.btnPickSink = None       # made by the form
        self._say_sev = None          # severity of the status line being said
        self._confirmed = False       # Place with failing checks was agreed to
        self.resources_dir = resources_dir
        self.vm = None
        self.edit_ids = None          # ids that select the cooler being edited (group, else door wall)
        self.edit_name = None
        self.doc_key = None
        self.sel = None               # loadcalc.Selection
        self.design = None            # loadcalc.BoxDesign
        self.plan = None
        self.elec = None
        self.findings = []
        self.sel_key = None
        self.checking = False         # Check mode
        self.check_ids = None         # ids that find the cooler being checked
        self.reading = None           # reader.Reading
        self.real = None              # reader.Reading of the cooler being edited: the Design tab draws it as it stands
        self._real_pending = False
        self.check_key = None
        self._pending = self._closing = False
        self.room = None              # roomread.Read of the room the cooler goes in
        self.line_base = None         # placing.Base of the back wall, picked before Place (no room)
        self._form_w = None           # width of the settings column, kept while Check hides it
        self.fit = None               # roomfit.Fit of the design in it
        self.nofit = None             # why no cooler at all fits the room, or None
        self._places = {}             # {what they were worked out for: standing.places}
        self._placing = False         # the tool is choosing the place: not the user's choice
        self._bad_room = None         # why the selected room cannot be used
        self.small = None             # smallest.find() without a room
        self._sized = (None, None, None)     # (what it was worked out for, smallest.find, the size it set)
        self._area = ""               # the storage area last looked at
        self._moves = {}              # {room side: inches} of the wall moves the user took as an offer
        self._stepped = None          # (FixWall, FixEntry, place key) before the first Next place
        self._auto = None             # (doors, depth) last set by "Largest that fits"
        self._offers = (None, [])     # (what they were worked out for, roomfit.options)
        self._pushed = None           # (settings, size key) as last built in the model, while a cooler is edited
        self._room_pending = self._filling = False
        self._undo = None             # TransactionGroup open while room walls move and the cooler is built
        self._exec_id = getattr(EXEC_PARAMS, "exec_id", None) if EXEC_PARAMS is not None else None

        self.planview = PV.PlanCanvas(self.cvPlan, self._plan_clicked, win=self, on_mark=self._mark_clicked)
        self.chkMarks.Click += lambda s, e: self.render()
        self.timer = DispatcherTimer()
        self.timer.Interval = TimeSpan.FromMilliseconds(150)
        self.timer.Tick += self._tick
        self.btnPlace.Click += self._place_clicked
        self.btnNew.Click += self._new_clicked
        self.btnSelect.Click += self._select_clicked
        self.btnSync.Click += self._sync_clicked
        self.btnPick.Click += self._pick_room_clicked
        self.btnPlane.Click += self._plane_clicked
        self.btnClearRoom.Click += lambda s, e: self.set_room(None)
        self.cbRef.SelectionChanged += self._ref_picked
        self.btnCsv.Click += lambda s, e: self._calc_clicked(self._save_csv)
        self.btnCalc.Click += lambda s, e: self._calc_clicked(self._draw_calc)
        self.tabs.SelectionChanged += self._tab_changed
        self.Closed += self._on_closed
        self._build_chips()
        self._arr_init()

    # -- view model ---------------------------------------------------------------------------------
    def set_vm(self, vm, edit_ids=None, edit_name=None, room=None, room_note=None, bad_room=None):
        self.vm, self._bad_room = vm, bad_room
        self._sized, self._area, self.small = (None, None, None), vm.StorageArea, None       # nothing of the design before
        self.arr_undo = []
        self.room, self.fit, self._auto, self.line_base, self._stepped = room, None, None, None, None
        self._moves = {}
        self.edit_ids = edit_ids
        self.edit_name = edit_name
        self._show_room(room_note)
        if edit_ids:
            self.check_ids = edit_ids
        self.DataContext = vm                           # the status bar shows vm.StatusText
        self.view = FV.build(self, vm, self.pnlForm, self.pnlRoomForm, self._form_button,
                             self.view.open_cats() if self.view is not None else None)
        vm.add_PropertyChanged(self._vm_changed)
        if not edit_ids:
            self.expPlaced.Visibility = Visibility.Collapsed
        self.btnNew.Visibility = self.btnSelect.Visibility = Visibility.Visible if edit_ids else Visibility.Collapsed
        self.chkLive.Visibility = self.btnNew.Visibility
        self.recompute()
        self._arr_buttons()
        self._pushed = (self._live_key(), self._size_key()) if edit_ids else None
        if edit_ids and self.real is not None:
            self.render()                           # as it stands in the model, now that the settings are known as its

    def _form_button(self, name, button):
        """A button the settings form made (formview.build)."""
        if name == "btnPickSink":
            self.btnPickSink = button
            if getattr(self.vm, "drain_sink", None):
                button.Content = u"Pick another floor sink…"
            button.Click += self._pick_sink_clicked

    def _vm_changed(self, sender, args):
        if getattr(args, "PropertyName", args) == "StatusText":
            sev, self._say_sev = self._say_sev, None    # a line said with say() has its colour; any other is plain
            self._paint_status(sev)
            return
        self._user_set(getattr(args, "PropertyName", args))
        self.timer.Stop()
        self.timer.Start()

    def _user_set(self, name):
        """What the user chose for the place stays: an entry door end, an L's corner."""
        if self._placing or (self.room is None and name != "SelectedEntryEnd"):
            return
        flag = {"SelectedSideDoor": "FixEntry", "SelectedEntryEnd": "FixEntry", "SelectedTurn": "FixWall",
                "SelectedDoorsFace": "FixWall"}.get(name)
        if flag:
            setattr(self.vm, flag, True)
            self._fill_refs()

    def _tick(self, sender, args):
        self.timer.Stop()
        self.recompute()
        self._push_live()

    def _size_key(self):
        vm = self.vm
        return tuple(vm._sel[k].key if k in vm._sel else u"{0}".format(getattr(vm, k)) for k in SIZE_KEYS) + (
            vm.SelectedDoorSize.Label, vm.SelectedPanelThickness.Label, vm.SelectedCeilingHeight.Label,
            vm.SelectedHingeSide.Label, vm.SelectedSideDoor.Label, repr(vm.room_ref))

    def _live_key(self):
        """Everything the window sets, as text: a change in it is a change to push."""
        vm = self.vm
        picks = [u"{0}".format(getattr(getattr(vm, n, None), "Label", None)) for n in sorted(dir(type(vm)))
                 if n.startswith("Selected")]
        return json.dumps(vm.settings(), sort_keys=True) + u"|".join(picks) + repr(self._size_key())

    def _push_live(self):
        """While a placed cooler is edited, a change that leaves the box's size alone goes to the model at once."""
        vm = self.vm
        if vm is None or not self.edit_ids or self.checking or self._busy or self._closing:
            return
        if not self.chkLive.IsChecked or vm.ValidationMessage or self.plan is None or not self.plan.ok:
            return
        now = self._live_key()
        if self._pushed is None or now == self._pushed[0]:
            return
        if self._size_key() != self._pushed[1]:
            vm.StatusText = u"The size or shape changed: click Update to rebuild the cooler."
            return
        self._place_clicked(None, None, True)

    def _beside(self, fix):
        """Check tab: share one panel with the unit beside this one, or enter this one through that panel."""
        if self._busy:
            return
        self._set_busy(True)

        def go():
            try:
                doc = B.bind(self.resources_dir)
                if "share" in fix:
                    a, b = [doc.GetElement(ElementId(i)) for i in fix["share"]]
                    text = B.share_walls(a, b)
                else:
                    ctx = RD.find(self.check_ids)
                    vm, _n = B.new_viewmodel(ctx)
                    vm.SelectedSideDoor = [o for o in vm.SideDoorOptions if o.wall == fix["enter"]][0]
                    out = B.place(vm, ctx, None)
                    if out is None:
                        return
                    ids, _drawn = self._after_build(vm, out[0])
                    if ids:
                        self.check_ids = ids
                    text = u"The entry door is in the shared panel."
                self._say(text)
            except ValueError as ex:
                self._say(u"{0}".format(ex))
            finally:
                self.dispatch(lambda: self._set_busy(False))
                self.request_refresh()
        if not self.run_in_revit(go):
            self._set_busy(False)

    def _render_redo(self):
        """Check tab: one button per part of the design, to make that part again as designed and nothing else."""
        self.spBuilt.Children.Add(_tb(u"Make again as designed, one part at a time:", "KitTextLight", size=11,
                                      margin=(0, 8, 0, 0)))
        wp = WrapPanel()
        for key, text, roles in B.CATEGORIES + (("all", u"Everything", B.ALL_REDO),):
            btn = Button()
            btn.Content = text
            btn.Margin = Thickness(0, 4, 6, 0)
            btn.Padding = Thickness(6, 1, 6, 1)
            btn.IsEnabled = not self._busy
            btn.ToolTip = (u"Makes every part again where the layout has it, the ones you moved too."
                           if key == "all" else
                           u"Makes the {0} again where the layout has them. The rest of the cooler stays as it is, "
                           u"with the parts you moved.".format(text.lower()))
            btn.Click += lambda s, e, r=roles, t=text: self._redo(r, t)
            wp.Children.Add(btn)
        self.spBuilt.Children.Add(wp)

    def _redo(self, roles, text):
        """Check tab: make one part of the cooler shown again as designed (Revit API context)."""
        if self._busy:
            return
        self._set_busy(True)

        def go():
            try:
                B.bind(self.resources_dir)
                ctx = RD.find(self.check_ids)
                if ctx is None:
                    return
                vm, _n = B.new_viewmodel(ctx)
                if len(roles) == len(B.ALL_REDO):
                    vm.accepted = []
                out = B.place(vm, ctx, None, None, roles)
                if out is None:
                    return
                ids, _drawn = self._after_build(vm, out[0])
                if ids:
                    if self.edit_ids and self.edit_ids == self.check_ids:
                        self.edit_ids = ids
                    self.check_ids = ids
                self._say(u"{0}: made again as designed.".format(text))
            finally:
                self.dispatch(lambda: self._set_busy(False))
                self.request_refresh()
        if not self.run_in_revit(go):
            self._set_busy(False)

    def _model_fix(self, fix):
        """Check tab: put something of the cooler shown back as designed, or note that the user leaves it."""
        if self._busy:
            return
        self._set_busy(True)

        def go():
            try:
                B.bind(self.resources_dir)
                ctx = RD.find(self.check_ids)
                if ctx is None:
                    return
                r = RD.read(ctx, False)
                if "turn_lights" in fix:
                    n = B.turn_lights(ctx, r.frame, r.vm)
                    B.accept_finding(ctx, "lights_across", False)
                    self._say(u"Turned {0} ceiling light{1} along the aisle.".format(n, u"" if n == 1 else u"s"))
                elif "reset_moves" in fix:
                    n = B.reset_moves(ctx, r.frame)
                    B.accept_finding(ctx, "moved", False)
                    self._say(u"Put {0} part{1} back as designed.".format(n, u"" if n == 1 else u"s"))
                elif fix.get("clash_fix") == "slide_light":
                    ok = CX.slide_light(r, fix["ids"][0], fix["ids"][1])
                    self._say(u"The light is clear of the unit cooler." if ok else
                              u"No clear place for the light in its row: move it by hand.")
                elif fix.get("clash_fix") == "remove_shelf":
                    n = CX.remove_shelving(ctx, fix["ids"])
                    self._say(u"Took out {0} shelving unit{1}.".format(n, u"" if n == 1 else u"s"))
                elif fix.get("clash_fix") == "drain_other":
                    label = CX.other_drain_end(ctx, r.vm)
                    RD.sync(RD.read(RD.find(self.check_ids), False))
                    self._say(u"Drain: {0}. The pipes were drawn again.".format(label))
                elif fix.get("clash_fix") == "move_cu":
                    vm, _n = B.new_viewmodel(ctx)
                    out = B.place(vm, ctx, None, None, ("COND_UNIT",))
                    if out is not None:
                        ids, _drawn = self._after_build(vm, out[0])
                        if ids:
                            self.check_ids = ids
                    self._say(u"The condensing unit was placed again.")
                else:
                    B.accept_finding(ctx, fix["accept"])
                    if self.vm is not None and self.edit_ids and self.edit_ids == self.check_ids:
                        self.vm.accepted = list(getattr(self.vm, "accepted", None) or []) + [fix["accept"]]
                    self._say(u"Left as it is. Check shows it as a note from now on.")
            finally:
                self.dispatch(lambda: self._set_busy(False))
                self.request_refresh()
        if not self.run_in_revit(go):
            self._set_busy(False)

    def _restore_missing(self):
        """Check tab: make the missing parts of the cooler shown again, with its own settings (Revit API context)."""
        if self._busy:
            return
        self._set_busy(True)

        def go():
            try:
                B.bind(self.resources_dir)
                ctx = RD.find(self.check_ids)
                if ctx is None:
                    return
                vm, _n = B.new_viewmodel(ctx)
                was = B.missing_text(B.missing_items(ctx))
                out = B.place(vm, ctx, None)
                if out is None:
                    return
                ids, _drawn = self._after_build(vm, out[0])
                if ids:
                    if self.edit_ids and self.edit_ids == self.check_ids:
                        self.edit_ids = ids
                    self.check_ids = ids
                self._say(u"Added: {0}.".format(was) if was else u"Nothing was missing.")
            finally:
                self.dispatch(lambda: self._set_busy(False))
                self.request_refresh()
        if not self.run_in_revit(go):
            self._set_busy(False)

    def _after_build(self, vm, result):
        """Store the design with what was built, then draw the pipes and clearances. Returns (ids, lines of text)."""
        wall = B.door_wall_of(result.get("created_ids"))
        settings = vm.settings()
        settings["Built"] = result.get("built") or {}
        try:
            B.store_design(json.dumps(settings), result.get("group_id"), wall)
        except Exception:
            pass
        said = []
        if wall is not None:                            # a panel of the unit beside it serves both
            try:
                cid = B._parse_cooler_tag(wall)[0]
                said = B.share_beside(cid)
                if said:
                    wall = B.unit_door_wall(cid)
                    B.sync_sharing(vm, B.detect_existing_cooler_selection([wall.Id]))
            except Exception as ex:
                said.append(u"The panel between the two units could not be shared: {0}".format(ex))
                wall = wall if wall.IsValidObject else None
        ids, drawn = ([wall.Id] if wall is not None else None), []
        if ids:
            try:
                drawn = RD.sync(RD.read(B.detect_existing_cooler_selection(ids), False))
            except Exception as ex:
                drawn = [u"Pipes and clearances could not be drawn: {0}".format(ex)]
        return ids, said + drawn

    # -- engine ---------------------------------------------------------------------------------------
    def recompute(self):
        vm = self.vm
        if vm is None:
            return
        try:
            self._fit_room()
            plan = LY.plan_from(vm) if self.nofit is None else LY.Plan()
            self.sel = self.design = self.elec = None
            self.findings = []
            if self.nofit is not None:                         # the room, why, and nothing of another size
                plan.message = self.nofit
                if self.room is None:
                    self.findings = [R.Finding("room_fit", R.FAIL, u"The room cannot be used", self.nofit)]
                else:
                    plan.room = RO.room_picture(self.room.space.view())
                    self.findings = RO.with_offers([R.Finding("room_fit", R.FAIL, u"No cooler fits {0}".format(
                        self.room.space.name), self.nofit)], self._room_offers())
            if plan.ok:
                self.design = LY.box_design(vm, plan)
                self.sel = LC.design(self.design)
                plan = LY.plan_from(vm, self.sel)
                self.elec = E.electrical(self.sel, self.design, vm.SelectedVoltage.key, **LY.counts(vm, plan))
                self.findings = R.check(self.design, self.sel, self.elec, LY.facts(vm, plan))
            if self.fit is not None and plan.ok:
                plan.room = RO.picture(self.fit)
                self.findings = sorted(self.findings + RO.findings(vm, self.fit, () if self.fit.ok else self._room_offers()), key=lambda f: R.ORDER[f.status])
            elif self.room is None and plan.ok and not self.edit_ids:
                self.findings = sorted(self.findings + self._floor_findings(), key=lambda f: R.ORDER[f.status])
            self.plan = plan
            self.render()
        except Exception:
            self.txtChecks.Text = u"Could not compute the design:\n" + traceback.format_exc()
            self.txtChecks.SetResourceReference(TextBlock.ForegroundProperty, "KitFail")

    # -- room -----------------------------------------------------------------------------------------
    def _fit_room(self):
        """Fit the design into the room: the size follows the room until the user types one."""
        vm = self.vm
        self.nofit = self.small = None
        if self.room is None:
            self.fit, self.nofit = None, self._bad_room
            if self._bad_room is None:
                self._fit_free()
            return
        if vm.FitRoom and self._auto is not None and self._auto[0] == vm.IsL and self._auto != self._typed():
            vm.FitRoom = False
        space, size = self.room.space, None if vm.FitRoom else ST.size_of(vm)
        p = None
        if vm.FitRoom or size is not None:
            p = ST.pick(vm, space, self._all_places(size))
            if p is not None:
                self._take(p, vm.FitRoom)
            elif self._moves:                                  # the walls the user agreed to, no farther than it takes
                for m in OF.least(vm, space, size, *self._held(), can=self._moves)[:1] if size is not None else ():
                    p = OF.at(vm, space, size, m, *self._held())
                    if p is not None:
                        self._take(p, False)
        self._auto = self._typed() if vm.FitRoom else None
        if p is not None:
            if not p.fit.moves:
                self._moves = {}
            self.fit = p.fit
            return
        if vm.FitRoom and not self.edit_ids:                   # a cooler that stands is shown as it stands
            self.fit, self.nofit = None, ST.why_none(vm, space, self._held()[0])
            return
        size = ST.size_of(vm)
        self.fit = RO.solve(space.view(), RO.need_for(vm), size[0], size[1], vm.SelectedKeepTo.key, size[2], size[3]) if size is not None else None

    def _fit_free(self):
        """No room: the smallest cooler for the doors or the storage area, until the user types a depth."""
        vm, self.small = self.vm, None
        doors, deep = self._typed()[1::2], self._typed()[2::2]
        key, _got, was = self._sized
        area, self._area = self._area, vm.StorageArea
        if vm.StorageArea and vm.StorageArea != area and not vm.Smallest:
            vm.Smallest, was = True, None                      # an area was typed: the tool finds its size
        if vm.Smallest and was is not None and was[0] == vm.IsL:
            if deep != was[2]:
                vm.Smallest, vm.StorageArea = False, ""        # a depth was typed
            elif doors != was[1] and vm.StorageArea:
                vm.StorageArea = ""                            # doors were typed: they are what is asked for now
        if not vm.Smallest or self.edit_ids:
            self._sized = (None, None, None)
            return
        d = vm.settings()
        for n in ("Depth", "ClearDepth2Ft") + (("DoorCount2",) if vm.StorageArea else ()):
            d.pop(n, None)
        now = repr((sorted(d.items(), key=lambda x: x[0]), doors if not vm.StorageArea else None, vm.SelectedDoorSize.Label,
                    vm.SelectedHingeSide.Label, vm.SelectedPanelThickness.Label, vm.SelectedCeilingHeight.Label,
                    vm.SelectedSideDoor.Label))
        self.small = self._sized[1] if now == key else SM.find(vm)
        if self.small is not None:
            self._placing = True
            try:
                SM.put(vm, self.small[0])
            finally:
                self._placing = False
        self._sized = (now, self.small, (vm.IsL, self._typed()[1::2], self._typed()[2::2]))

    def _floor_findings(self):
        """No room: the floor it takes with the space people need, and the less deep one beside it."""
        vm = self.vm
        size = ST.size_of(vm)
        z = SM.floor(vm, RO.need_for(vm), size, vm.SelectedEntryEnd.key) if size is not None else None
        if z is None:
            return []
        out = [R.Finding("floor", R.INFO, u"Takes {0} × {1}, {2:.0f} sq ft of floor".format(
            RO.ft_in(z.along), RO.ft_in(z.out), z.floor), u"With the space at the doors. {0:.0f} sq ft of storage inside.{1}".format(
                z.clear, u" The smallest that works." if self.small is not None else u""))]
        return out

    def _beside_smallest(self):
        """No room: the cooler that is not so deep, offered beside the smallest; a Finding or None."""
        take, more = self.small[:2] if self.small is not None else (None, None)
        if more is None:
            return None
        n, d, n2, d2 = more.size
        fix = {"doors": n, "depth": d}
        if n2:
            fix.update(doors2=n2, depth2=d2)
        return R.Finding("opt_floor", R.INFO, u"Not so deep: " + more.text(), u"{0:.0f} sq ft more floor.".format(
            more.floor - take.floor), None, (u"Use this", fix))

    def _held(self):
        """(the wall, the entry door's end) stay as set: the user's choice, or a cooler that stands there."""
        return bool(self.vm.FixWall or self.edit_ids), bool(self.vm.FixEntry or self.edit_ids)

    def _all_places(self, size, free=False):
        """standing.places() for the settings; free: every wall and end, whatever is held."""
        held = (False, False) if free else self._held()
        key = repr((self._offers_key(), size, held))
        if key not in self._places:
            if len(self._places) > 8:
                self._places = {}
            self._places[key] = ST.places(self.vm, self.room.space, size, *held)
        return self._places[key]

    def _take_offer(self, o):
        """An offer the user clicked (offers.Offer): its place, size, clearances and wall moves."""
        vm, was = self.vm, self._stood()
        if o.minimum:
            vm.UseMinimums = True
        if not o.shelving:
            vm.AddBackShelving = False
        self._moves = dict(o.walls)
        self._take(o.place, True)
        vm.FitRoom, self._auto = o.free, None
        self._arr_done(AR.copy_state(vm), None, u"Taken: {0}. Undo takes it back.".format(o.label))
        self.arr_undo[-1] = self.arr_undo[-1][:2] + (was,)

    def _take(self, p, size=True):
        """Stand the cooler at place p (standing.Place); size: with its doors and depth."""
        was, self._placing = self.room.space.ref, True
        try:
            ST.put(self.vm, self.room.space, p, size)
        finally:
            self._placing = False
        if was != p.k or self.vm.room_ref is None:
            self.vm.room_ref = RR.reference(self.room)
        self._fill_refs()

    def _typed(self):
        """The size in the window, as far as the room sets it."""
        vm = self.vm
        return (vm.IsL, str(vm.DoorCount), str(vm.ClearDepthFt)) + (
            (str(vm.DoorCount2), str(vm.ClearDepth2Ft)) if vm.IsL else ())

    def _suit_corner(self, space):
        """An L in a room: the glass doors go where the corner lets them; the other end when this one has no wall."""
        vm, view = self.vm, space.view()
        if not vm.IsL:
            return
        turn = vm.SelectedTurn.key
        if not view.edges[RO.corner_side(view, turn)].solid:
            other = "right" if turn == "left" else "left"
            turn = other if view.edges[RO.corner_side(view, other)].solid else turn
        vm.select_key("Turn", turn)
        vm.select_key("DoorsFace", RO.corner_kind(view, turn))

    def _offers_key(self):
        vm = self.vm
        return repr((id(self.room), self.room.space.ref, sorted(self._moves.items()), vm.settings(), vm.SelectedDoorSize.Label, vm.SelectedHingeSide.Label,
                     vm.SelectedPanelThickness.Label, vm.SelectedCeilingHeight.Label, vm.SelectedSideDoor.Label))

    def _room_offers(self):
        key = self._offers_key()
        if self._offers[0] != key:
            vm, space, held, stands = self.vm, self.room.space, self._held(), bool(self.edit_ids)
            if self._fails():
                got = OF.find(vm, space, None if self.nofit is not None else ST.size_of(vm), held, stands)
            elif self.fit is None or self.fit.moves:
                got = []
            else:
                got = OF.larger(vm, space, self.fit, held, stands)
            self._offers = (key, [o.finding() for o in got])
        return self._offers[1]

    def _fails(self):
        """The cooler does not fit the room as it is set."""
        return self.nofit is not None or (self.fit is not None and not self.fit.ok)

    def _render_room(self):
        self._fill_options()
        self.spOptions.Visibility = Visibility.Visible if self.spOptions.Children.Count else Visibility.Collapsed

    def _fill_options(self):
        """Under the room: what makes it fit, or ways to a larger cooler; without a room, the one beside the smallest."""
        self.spOptions.Children.Clear()
        if self.room is None:
            f = self._beside_smallest()
            if f is not None:
                self.spOptions.Children.Add(self._finding_row(f))
            return
        if self.vm.IsL and not self._fails() and self._offers[0] != self._offers_key():      # takes seconds for an L: only when asked
            btn = Button()
            btn.Content = u"Look for a larger cooler"
            btn.ToolTip = u"Other walls, minimum clearances or one more door. Takes a few seconds."
            btn.HorizontalAlignment = System.Windows.HorizontalAlignment.Left
            btn.Click += lambda s, e: self._look_larger()
            self.spOptions.Children.Add(btn)
            return
        offers = self._room_offers()
        if not offers and self.vm.IsL:
            self.spOptions.Children.Add(_tb(OF.why_no_offer(self.room.space, bool(self.edit_ids)) if self._fails() else
                                            u"No larger cooler found within code.", "KitText"))
        elif not offers and self._fails():
            self.spOptions.Children.Add(_tb(OF.why_no_offer(self.room.space, bool(self.edit_ids)), "KitText"))
        if offers:
            self.spOptions.Children.Add(_tb(u"What makes it fit, the least change first" if self._fails() else
                                            u"Ways to a larger cooler, within code", "KitText", True))
            for f in offers:
                self.spOptions.Children.Add(self._finding_row(f))

    def _look_larger(self):
        if self.room is not None:
            self._room_offers()
            self._render_room()

    def _show_room(self, note=None):
        """The room's name, walls and settings in the palette."""
        rd = self.room
        self._filling = True
        try:
            show = Visibility.Visible if rd is not None else Visibility.Collapsed
            self.spRoom.Visibility = self.btnClearRoom.Visibility = show
            if self._bad_room is not None:
                self.btnClearRoom.Visibility = Visibility.Visible
            if rd is None:
                self.txtRoom.Text = note or NO_ROOM
                return
            sp = rd.space
            self._fill_refs()
            v = sp.view()
            xs, ys = [p[0] for p in v.pts], [p[1] for p in v.pts]
            self.txtRoom.Text = u"{0}: {1} × {2} between the walls{3}.{4} Follows the model.".format(
                sp.name, format_feet_inches(max(xs) - min(xs)), format_feet_inches(max(ys) - min(ys)),
                u"" if len(v.pts) == 4 else (u", L-shaped" if len(v.pts) == 6 else u", {0} corners".format(len(v.pts))),
                u" " + note if note else u"")
        finally:
            self._filling = False

    def _fill_refs(self):
        """The walls to choose from: the first line leaves it to the tool and says which one it took."""
        if self.room is None:
            return
        was, self._filling = self._filling, True
        try:
            sp, held = self.room.space, self._held()[0]
            self._refs = [None] + [i for i, e in enumerate(sp.edges) if e.solid]
            at = u"Auto" if held else u"Auto: {0}".format(sp.edges[sp.ref].label)
            self.cbRef.Items.Clear()
            for i in self._refs:
                self.cbRef.Items.Add(VMO(at if i is None else sp.edges[i].label))
            if not held or sp.ref in self._refs:
                self.cbRef.SelectedIndex = self._refs.index(sp.ref) if held else 0
        finally:
            self._filling = was

    def set_room(self, rd, note=None):
        """Design in this room (None: in no room)."""
        self.room, self._auto, self.line_base, self._stepped = rd, None, None, None
        self._bad_room = None
        self._moves = {}
        if rd is None or self.vm.room_ref is None:
            self.vm.FitRoom = True
        if rd is None:
            self.vm.room_ref = None
        self._show_room(note)
        self.recompute()

    def set_ref(self, k):
        """The user's wall for the back; None: the tool tries every wall."""
        if self.room is None or (k is not None and not self.room.space.edges[k].solid):
            return
        self._stepped = None
        if k is None:
            if self.edit_ids:
                self.say(u"A placed cooler stays at its wall: pick the wall it goes to.")
            self.vm.FixWall = False
        else:
            self.room.space.ref = k
            self._placing = True
            try:
                self._suit_corner(self.room.space)
            finally:
                self._placing = False
            self.vm.FixWall = True
            self.vm.room_ref = RR.reference(self.room)
        self._auto = None
        self._show_room()
        self.recompute()

    def _ref_picked(self, sender, args):
        if not self._filling and self.cbRef.SelectedIndex >= 0:
            self.set_ref(self._refs[self.cbRef.SelectedIndex])

    def _own_ids(self):
        """Ids of the cooler being edited: not in the way of itself (Revit API context)."""
        live = [i for i in self.edit_ids or () if B.doc.GetElement(i) is not None]
        ctx = B.detect_existing_cooler_selection(live) if live else None
        if ctx is None:
            return set()
        return set(B.get_id_val(i) for i in list(ctx["delete_ids"]) + list(ctx["extra_ids"]))

    def _pick_sink_clicked(self, sender, args):
        """Pick the floor sink this unit's drain runs to."""
        if self._busy or self.vm is None:
            return
        vm = self.vm

        def go():
            from Autodesk.Revit.UI.Selection import ObjectType
            doc = B.bind(self.resources_dir)
            try:
                el = doc.GetElement(HOST_APP.uidoc.Selection.PickObject(
                    ObjectType.Element, "Pick the floor sink the drain runs to").ElementId)
            except OperationCanceledException:
                self._say(u"No floor sink picked.")
                return
            try:
                name = el.Symbol.FamilyName
            except Exception:
                name = B.get_element_name(el) or u"the picked element"
            if B._get_element_xy(el) is None:
                self._say(u"{0} has no point to run the drain to: pick a floor sink or floor drain.".format(name))
                return
            uid = el.UniqueId

            def use():
                vm.drain_sink = uid
                vm.select_key("DrainDrop", "sink")
                if self.btnPickSink is not None:
                    self.btnPickSink.Content = u"Pick another floor sink…"
                vm.StatusText = u"The drain runs to {0}. Click Place or Update to draw it.".format(name)
            self.dispatch(use)
        self.run_in_revit(go)

    def _pick_room_clicked(self, sender, args):
        if self._busy or self.vm is None:
            return

        def go():
            doc = B.bind(self.resources_dir)
            if self._doc_key(doc) != self.doc_key:
                self.route()
            try:
                got = RR.pick(self.vm.IsL)
                if got is None:                         # Esc at the room: the line of the back wall instead
                    self._pick_line()
                    return
                room, wall, other = got
                rd = RR.read(room, wall, self._own_ids())
                if wall is None:
                    RR.any_wall(rd)
                corner = None
                if other is not None:
                    corner = RO.corner_at(rd.space.view(), B.get_id_val(other.Id))
                    if corner is None:
                        raise ValueError(u"The wall of wing 2 must meet the reference wall in a corner of the room.")
            except OperationCanceledException:
                self._say(u"No room picked.")
                return
            except ValueError as ex:
                self.say(u"{0}".format(ex), SV.FAIL)
                return
            self.vm.room_ref = None

            def use():
                if corner is not None:
                    self.vm.select_key("Turn", corner[0])
                    self.vm.select_key("DoorsFace", corner[1])
                self.vm.FixWall = wall is not None      # the wall the user picked stays
                self.set_room(rd)
            self.dispatch(use)
            self.vm.room_ref = RR.reference(rd)
        self.run_in_revit(go)

    def _pick_line(self):
        """Pick room or line..., no room: the line of the back wall, kept for Place (Revit API context)."""
        if self.edit_ids:
            self._say(u"No room picked. A placed cooler stays where it stands.")
            return
        try:
            base = B.pick_line(self.vm)
        except ValueError as ex:
            self.say(u"{0}".format(ex), SV.FAIL)
            return
        if base is None:
            self._say(u"No room and no line picked.")
            return

        def use():
            self.set_room(None, LINE_PICKED)
            self.line_base = base
            self.vm.StatusText = LINE_PICKED
        self.dispatch(use)

    def _plane_clicked(self, sender, args):
        """Reference plane: Revit's own tool, to draw the line of the back wall with every snap."""
        def go():
            B.bind(self.resources_dir)
            if placing.start_reference_plane(HOST_APP.uiapp):
                self._say(u"Draw the reference plane along the cooler's back wall (Revit's snaps and alignment work), "
                          u"press Esc twice, then Pick room or line…, press Esc at the room and pick the plane.")
            else:
                self._say(u"Revit cannot open the Reference Plane tool now: open a floor plan and finish the command "
                          u"in progress.")
        self.run_in_revit(go)

    def request_room(self):
        if self._closing or self._room_pending or self._busy:
            return
        self._room_pending = True
        if not events.execute_in_revit_context(self._room_now):
            self._room_pending = False

    def _room_now(self):
        """Read the room again after a change in the model (Revit API context)."""
        self._room_pending = False
        if self._closing or self.room is None or self._busy:
            return
        doc = B.bind(self.resources_dir)
        if self._doc_key(doc) != self.doc_key:
            return
        self.read_room_again()

    def read_room_again(self):
        """False when the room cannot be used any more; the window says why and keeps the last size."""
        try:
            rd = RR.find(self.vm.room_ref, self._own_ids())
            note = None
        except ValueError as ex:
            self.dispatch(lambda m=u"{0}".format(ex): setattr(self.txtRoom, "Text", m))
            return False
        except Exception:
            self.dispatch(lambda m=traceback.format_exc(): setattr(self.txtRoom, "Text", u"Could not read the room:\n" + m))
            return False

        def show():
            self.room = rd
            self._show_room(note)
            self.recompute()
        self.dispatch(show)
        return True

    # -- rendering ------------------------------------------------------------------------------------
    def render(self):
        self.btnCsv.IsEnabled = self.btnCalc.IsEnabled = self._calc_source() is not None
        if self.checking:
            self.render_check()
            return
        vm, p, s = self.vm, self.plan, self.sel
        if self.view is not None:
            self.view.refresh(vm)
        shown = self._shown_plan()
        self.planview.set_plan(shown, self.sel_key, self._marks(self.findings, shown))
        self.txtLegend.Text = LEGEND[False] if not self.edit_ids else (LEGEND_REAL if shown is not p else LEGEND_PREVIEW)
        self._render_chips()
        editing = bool(self.edit_ids)
        self.btnPlace.Content = u"Update" if editing else u"Place…"
        valid = vm.ValidationMessage
        self.btnPlace.IsEnabled = not valid and not self._busy and self.nofit is None
        if self.nofit is not None:
            self.txtHeadline.Text = u"Walk-In Cooler"
            for sp in (self.spRefResult, self.spLoad, self.spPanels, self.spElec):
                sp.Children.Clear()
            self._render_summary(self.findings)
            self._render_checks()
            self._render_selection()
            self._render_room()
            self._arr_buttons()
            return
        if not p.ok or s is None:
            self.txtHeadline.Text = u"Walk-In Cooler"
            self.txtChecks.Text = valid or p.message
            self.txtChecks.SetResourceReference(TextBlock.ForegroundProperty, "KitFail")
            return
        head = u"{0} · {1} doors · {2} clear · {3}".format(
            vm.SelectedBoxType.Label, _doors(p), p.size_text(format_feet_inches), _btuh(s.load.required_btuh))
        if editing:
            head = u"{0}: {1}".format(self.edit_name or u"Placed cooler", head)
        self.txtHeadline.Text = head
        self._render_summary(self.findings, valid)
        self._render_refrigeration()
        self._render_load()
        self._render_panels()
        self._render_electrical()
        self._render_checks()
        self._render_selection()
        self._render_room()
        self._arr_buttons()

    def _render_summary(self, findings, valid=u""):
        """The line under the headline: what is left to do (odishared.ui.severity), in the colour of the worst."""
        left = len([f for f in findings if getattr(f, "left", False)])
        parts = [valid] if valid else []
        if not self.checking and self.fit is not None and self.fit.moves:
            parts.append(u"Place moves {0} out, after a question.".format(OF.walls_text(
                self.room.space, dict((i, d * 12.0) for i, d in self.fit.moves.items()))))
        parts.append(SV.headline(findings))
        for f in findings if not self.checking else ():
            if f.key == "floor":
                parts.append(f.title + (u": the smallest that works." if self.small is not None else u"."))
        if left:
            parts.append(u"{0} left by choice.".format(left))
        self.txtChecks.Text = u" ".join(parts)
        worst = SV.FAIL if valid else SV.worst([f for f in findings if SV.of(f) != SV.INFO])
        self.txtChecks.Foreground = UT.sev_brush(worst if findings or valid else SV.INFO, UT.is_dark(self))

    def _render_refrigeration(self):
        sp, s, d = self.spRefResult, self.sel, self.design
        sp.Children.Clear()
        ok = s.evap_ok and s.cu_ok
        sp.Children.Add(_kv(u"Required", _btuh(s.load.required_btuh), True))
        sp.Children.Add(_kv(u"  box + display doors", u"{0:,.0f} + {1:,.0f}".format(s.load.box_btuh,
                                                                                   s.load.doors_btuh)))
        if s.evaporator is not None:
            sp.Children.Add(_kv(u"Unit cooler{0}".format(u"s" if s.evap_count > 1 else u""),
                                u"{0} ×{1}".format(s.evaporator.model, s.evap_count)))
            sp.Children.Add(_kv(u"  at {0:.0f} °F TD".format(d.td), _btuh(s.evap_btuh)))
        if s.condensing_unit is not None:
            sp.Children.Add(_kv(u"Condensing unit (roof)", s.condensing_unit.model))
            sp.Children.Add(_kv(u"  at {0:.0f} °F SST / {1:.0f} °F".format(s.sst_f, s.ambient_f),
                                _btuh(s.cu_btuh)))
        sp.Children.Add(_tb(u"Equipment data is typical (catalog placeholder), not a manufacturer's nameplate.",
                            "KitTextLight", size=11, margin=(0, 4, 0, 0)))
        if not ok:
            sp.Children.Add(_tb(u" ".join(s.notes) or u"Equipment short of the load.", "KitFail",
                                margin=(0, 4, 0, 0)))

    def _render_panels(self):
        sp = self.spPanels
        sp.Children.Clear()
        pieces = _panel_order(self.vm)
        for std, title in ((True, u"Standard panels"), (False, u"Cut to size")):
            rows = [p for p in pieces if p.standard == std]
            if rows:
                sp.Children.Add(_tb(title, "KitText", True, margin=(0, 6, 0, 1)))
            for p in rows:
                sp.Children.Add(_kv(u"{0}, {1}".format(p.kind, PN.size_text(p)), u"{0}".format(p.qty)))
        if pieces:
            sp.Children.Add(_kv(u"Total", u"{0} standard + {1} cut".format(*PN.totals(pieces)), True))
            sp.Children.Add(_tb(u"46\" panels with 23\" and 11 1/2\" fillers and 12\" corner panels. Width x length; "
                                u"check against your panel maker's modules before ordering.", "KitTextLight", size=11))

    def _render_load(self):
        sp, s = self.spLoad, self.sel
        sp.Children.Clear()
        groups = (("transmission", u"Transmission"), ("infiltration", u"Infiltration"), ("product", u"Product"),
                  ("misc", u"Lights, people, fans"))
        for g, title in groups:
            lines = [l for l in s.load.lines if l.group == g]
            if not lines:
                continue
            sp.Children.Add(_tb(title, "KitText", True, margin=(0, 6, 0, 1)))
            for l in lines:
                sp.Children.Add(_kv(u"{0}".format(l.label), u"{0:,.0f}".format(l.btu_day)))
                if l.note:
                    sp.Children.Add(_tb(u"   " + l.note, "KitTextLight", size=11))
        ld = s.load
        sp.Children.Add(_tb(u"Btu per 24 h", "KitTextLight", size=11, margin=(0, 6, 0, 0)))
        sp.Children.Add(_kv(u"Subtotal", u"{0:,.0f}".format(ld.subtotal)))
        sp.Children.Add(_kv(u"Safety {0:.0f} %".format(100.0 * self.design.safety), u"{0:,.0f}".format(ld.safety_btu)))
        sp.Children.Add(_kv(u"Total", u"{0:,.0f}".format(ld.total_day), True))
        sp.Children.Add(_kv(u"÷ {0:.0f} h run time".format(ld.run_hours), _btuh(ld.box_btuh)))
        sp.Children.Add(_kv(u"+ {0} display door{1}".format(self.design.display_doors,
                                                          u"s" if self.design.display_doors != 1 else u""),
                            _btuh(ld.doors_btuh)))
        sp.Children.Add(_kv(u"Required", _btuh(ld.required_btuh), True))
        sp.Children.Add(_tb(C.REFS["load_method"], "KitTextLight", size=11, margin=(0, 4, 0, 0)))

    def _render_electrical(self):
        sp, el = self.spElec, self.elec
        sp.Children.Clear()
        for c in el.circuits:
            sp.Children.Add(_tb(c.label, "KitText", True, margin=(0, 5, 0, 0)))
            sp.Children.Add(_tb(u"{0:.0f} V {1}P · {2:,.0f} VA · {3:.1f} A · {4} A breaker · {5}".format(
                c.volts, c.poles, c.va, c.amps, c.breaker, C.fmt_awg(c.conductor)), "KitText"))
            for it in c.items:
                sp.Children.Add(_tb(u"   {0}{1}".format(it.label, (u" — " + it.note) if it.note else u""),
                                    "KitTextLight", size=11))
            if c.note:
                sp.Children.Add(_tb(u"   " + c.note, "KitTextLight", size=11))
        sp.Children.Add(_tb(u"Connected load", "KitText", True, margin=(0, 8, 0, 0)))
        for k, va in sorted(el.va_by_voltage().items()):
            sp.Children.Add(_kv(k, u"{0:,.0f} VA".format(va)))
        sp.Children.Add(_tb(u"Place / Update creates the circuits in the model.", "KitTextLight", size=11,
                            margin=(0, 4, 0, 0)))

    def _finding_row(self, f, with_fix=True):
        """One check as the kit draws it (mark, text, detail, reference), and under it the buttons of its fixes:
        the standard's "How to pass". with_fix: True, or the fix keys allowed (Check: those that change the model)."""
        b = UC.line(self, f, self._check_picked)
        row = WrapPanel()
        row.Margin = Thickness(16, 0, 0, 2)
        allowed = FIX_KEYS if with_fix is True else (with_fix or ())
        for choice in (f.fix, getattr(f, "alt", None), getattr(f, "show", None)):
            if choice is None or not any(k in allowed for k in choice[1]):
                continue
            btn = Button()
            btn.Content = choice[0]
            btn.Margin = Thickness(0, 3, 6, 0)
            btn.Padding = Thickness(6, 1, 6, 1)
            btn.Click += lambda s, e, fx=choice[1]: self.apply_fix(fx)
            row.Children.Add(btn)
        if row.Children.Count:
            b.Child.Children.Add(row)
        b.Tag = row.Children.Count
        return b

    # -- the review layer: a check's marker on the plan, or its line, selects the item it is about ---------------
    def _marks(self, findings, plan):
        """Give every finding the plan items it is about (its keys) and return the markers of what is to fix or to
        look at: [(item key, severity, tooltip, finding)]."""
        out = []
        if plan is None or not plan.ok:
            return out
        for f in findings:
            keys, ids = [], set()
            try:
                for choice in (f.fix, getattr(f, "alt", None), getattr(f, "show", None)):
                    if choice is not None:
                        for k in ("show", "ids"):
                            ids.update(choice[1].get(k) or ())
                if ids:
                    keys = [it.key for it in plan.items if ids & set(it.extra.get("ids") or ())]
            except Exception:
                keys = []
            if not keys:
                kind = MARK_KINDS.get(f.key) or ("aisle" if f.key.startswith("zone_") else None)
                if f.key.startswith("beside_"):
                    kind = "beside"
                keys = [it.key for it in plan.items if it.kind == kind][:1] if kind else []
                if not keys and kind in ("sink", "beside"):            # not on this plan: at the unit cooler
                    keys = [it.key for it in plan.items if it.kind == "evap"][:1]
            f.keys = tuple(k for i, k in enumerate(keys) if k not in keys[:i])
            if SV.of(f) in (SV.FAIL, SV.WARN):
                tip = u"{0}\n{1}".format(f.title, f.detail) if f.detail else f.title
                out.extend((k, SV.of(f), tip, f) for k in f.keys)
        return out if self.chkMarks.IsChecked else []

    def _check_picked(self, f):
        """A line of the Checks list was clicked."""
        if getattr(f, "keys", None):
            self._mark_clicked(f.keys[0], f)

    def _mark_clicked(self, key, f):
        """Select the item on the plan; in Check, Revit selects it and zooms to it (odishared.ui.review)."""
        self.say(f.title, SV.of(f))
        if self.checking:
            self._check_clicked(key, True)
        else:
            self._plan_clicked(key)

    def _fill_checks(self, findings, with_fix=True):
        """The Checks list: to fix, to look at, then what is met (the order and divider of odishared.ui.checks)."""
        sp = self.spChecks
        sp.Children.Clear()
        divided = False
        for f in UC.ordered(findings):
            if SV.of(f) in (SV.OK, SV.INFO) and not divided:
                sp.Children.Add(_tb(UC.MET, "KitTextLight", margin=(2, 8, 2, 2)))
                divided = True
            sp.Children.Add(self._finding_row(f, with_fix))

    def _render_checks(self):
        self._fill_checks(self.findings)
        rows = [self._finding_row(f) for f in self.findings if f.status == R.FAIL]
        rows = [b for b in rows if b.Tag]                      # the failing checks the tool can fix
        self.spFixes.Children.Clear()
        if rows:
            self.pnlFix.Visibility = Visibility.Visible
            self.txtFixHead.Text = u"How to pass  ({0} to fix)".format(
                len([f for f in self.findings if f.status == R.FAIL]))
            for b in rows:
                self.spFixes.Children.Add(b)
        else:
            self.pnlFix.Visibility = Visibility.Collapsed

    def _shown_plan(self):
        """The plan the Design tab draws: a placed cooler as it stands in the model while the window's settings are
        the model's; the designed layout for a new cooler, and as the preview of a change not yet in the model."""
        p, r = self.plan, self.real
        if p is None or not p.ok or r is None or not self.edit_ids or self._pushed is None:
            return p
        try:
            real = r.built.plan
            if not real.ok or self._live_key() != self._pushed[0]:
                return p
            real.room = p.room
            return real
        except Exception:
            return p

    def read_real(self, ids=None):
        """Read the cooler being edited as it stands (call in Revit API context)."""
        self._real_pending = False
        self.real = None
        try:
            ids = [i for i in (ids or self.edit_ids or ()) if B.doc.GetElement(i) is not None]
            ctx = B.detect_existing_cooler_selection(ids) if ids else None
            if ctx is not None:
                self.real = RD.read(ctx, False)
        except Exception:
            self.real = None

    def request_real(self):
        """One new reading of the edited cooler when Revit is idle."""
        if self._closing or self._real_pending or self.checking or not self.edit_ids:
            return
        self._real_pending = True

        def go():
            B.bind(self.resources_dir)
            self.read_real()
            self.dispatch(self.render)
        if not events.execute_in_revit_context(go):
            self._real_pending = False

    def _render_selection(self):
        p = self._shown_plan() or self.plan
        it = p.item(self.sel_key) if (p is not None and self.sel_key) else None
        if it is None:
            self.txtSelName.Text = u"Walk-In Cooler"
            self.txtSelKind.Text = u"{0} × {1} exterior".format(
                p.size_text(format_feet_inches, False), format_feet_inches(p.height)) if p.ok else u""
            return
        self.txtSelName.Text = it.label
        kinds = {"wall": u"Insulated panel", "door": u"Glass display door", "mullions": u"Door bank",
                 "entry": u"Walk-in entry door", "shelf": u"Shelving", "light": u"Light fixture",
                 "evap": u"Unit cooler (proposed)", "aisle": u"Aisle", "cu": u"Condensing unit",
                 "sink": u"Floor sink", "beside": u"Unit beside this one"}
        txt = kinds.get(it.kind, u"")
        if it.extra.get("built"):
            txt = {"evap": u"Unit cooler", "cu": u"Condensing unit on the roof"}.get(it.kind, txt) + u" · in the model"
        elif it.kind == "evap" and self.sel is not None and self.sel.evaporator is not None:
            e = self.sel.evaporator
            txt = u"Unit cooler (proposed): {0:,.0f} Btu/h at 10 °F TD, {1} fan(s), throw {2:.0f} ft, {3}\" × " \
                  u"{4}\" × {5}\" (typ.)".format(e.btuh_10td, e.fans, float(e.throw_ft), e.w_in, e.d_in, e.h_in)
        self.txtSelKind.Text = txt

    # -- chips ----------------------------------------------------------------------------------------
    def _chip(self, panel, label, fn, tip=None):
        b = Button()
        b.Content = label
        b.Style = self.FindResource("Chip")
        if tip:
            b.ToolTip = tip
        b.Click += lambda s, e: fn()
        panel.Children.Add(b)
        return b

    def _build_chips(self):
        self._chips = []
        for key in C.BOX_TYPE_ORDER:
            b = self._chip(self.pnlBoxType, C.BOX_TYPES[key].label, lambda k=key: self.vm.select_key("BoxType", k))
            self._chips.append((b, lambda k=key: self.vm.SelectedBoxType.key == k))
        for label, shape, turn in ((u"Rectangle", "rect", None), (u"L left", "L", "left"), (u"L right", "L", "right")):
            b = self._chip(self.pnlShape, label, lambda s=shape, t=turn: self._shape_chip(s, t),
                           None if turn is None else u"Wing 2 on the {0}, seen facing the doors of wing 1".format(turn))
            self._chips.append((b, lambda s=shape, t=turn: self.vm.SelectedShape.key == s
                                and t in (None, self.vm.SelectedTurn.key)))
        for n in DOOR_CHIPS:
            b = self._chip(self.pnlDoors, u"{0}".format(n), lambda n=n: setattr(self.vm, "DoorCount", str(n)))
            self._chips.append((b, lambda n=n: self.vm.get_parsed_door_count() == n))
        for dft in DEPTH_CHIPS:
            b = self._chip(self.pnlDepth, format_feet_inches(dft),
                           lambda d=dft: setattr(self.vm, "ClearDepthFt", "{0:g}".format(d)))
            self._chips.append((b, lambda d=dft: abs((self.vm.get_parsed_clear_depth_ft() or 0) - d) < 1e-6))
        for key in PRODUCT_CHIPS:
            b = self._chip(self.pnlProduct, C.PRODUCTS[key].label.split(u" (")[0].split(u" /")[0],
                           lambda k=key: self.vm.select_key("Product", k), C.PRODUCTS[key].label)
            self._chips.append((b, lambda k=key: self.vm.SelectedProduct.key == k))

    def _shape_chip(self, shape, turn):
        if turn:
            self.vm.select_key("Turn", turn)
        self.vm.select_key("Shape", shape)

    def _render_chips(self):
        self.capDoors.Text = u"Display doors, wing 1" if self.vm is not None and self.vm.IsL else u"Display doors"
        for b, is_on in self._chips:
            try:
                on = self.vm is not None and is_on()
            except Exception:
                on = False
            b.SetResourceReference(Button.BorderBrushProperty, "KitPrimary" if on else "KitLine")
            b.BorderThickness = Thickness(2 if on else 1)
            b.FontWeight = FontWeights.SemiBold if on else FontWeights.Normal

    # -- fixes ----------------------------------------------------------------------------------------
    def apply_fix(self, fix):
        vm = self.vm
        was = ("size", ST.size_of(vm), vm.StorageArea, vm.Smallest) if self.room is None and not self.edit_ids and "depth" in fix else None
        if "add_missing" in fix:
            self._restore_missing()
            return
        if "share" in fix or "enter" in fix:
            self._beside(fix)
            return
        if "show" in fix:
            ids = fix["show"]
            self.run_in_revit(lambda: HOST_APP.uidoc.Selection.SetElementIds(CX.points_for_show(ids)))
            return
        if "turn_lights" in fix or "reset_moves" in fix or "accept" in fix or "clash_fix" in fix:
            self._model_fix(fix)
            return
        for k, v in fix.items():
            if k == "panel_in":
                for o in vm.PanelThicknessOptions:
                    if abs(o.thickness_in - v) < 1e-6:
                        vm.SelectedPanelThickness = o
            elif k == "refrigerant":
                vm.select_key("Refrigerant", v)
            elif k == "safety":
                vm.SafetyPct = "{0:g}".format(round(v * 100.0))
            elif k == "max_evaporators":
                vm.MaxEvaporators = str(int(v))
            elif k == "floor_insulated":
                vm.FloorInsulated = bool(v)
            elif k == "front_in":
                vm.FrontClearIn = v
            elif k == "entry_in":
                vm.EntryClearIn = v
            elif k == "entry_side":
                for o in vm.SideDoorOptions:
                    if o.wall == v:
                        vm.SelectedSideDoor = o
            elif k == "entry_end":
                vm.select_key("EntryEnd", v)
            elif k == "ref":
                self.set_ref(v)
            elif k == "doors2":
                vm.DoorCount2 = str(v)
            elif k == "depth2":
                vm.ClearDepth2Ft = _ft(v)
            elif k == "doors":
                vm.FitRoom, self._auto = False, None
                vm.DoorCount = str(v)
            elif k == "depth":
                vm.ClearDepthFt = _ft(v)
            elif k == "box_lights":
                vm.AddLights = True
                opts = sorted(vm.LightSpacingOptions, key=lambda o: -o.spacing_ft)
                for o in opts:
                    vm.SelectedLightSpacing = o
                    if len(LY.plan_from(vm).lights) >= v:
                        break
        if fix.get("offer") is not None:
            self._take_offer(fix["offer"])
        if fix.get("turn"):                         # after the reference wall, which suits its own corner
            vm.select_key("Turn", fix["turn"])
            vm.select_key("DoorsFace", fix["face"])
        if fix.get("fit_room"):
            self._auto = None
            vm.FitRoom = True
        if was is not None:                         # a size without a room: Undo brings the one before back
            self._arr_done(AR.copy_state(vm), None, u"Taken. Undo takes it back.")
            self.arr_undo[-1] = self.arr_undo[-1][:2] + (was,)
            return
        self.recompute()

    # -- plan -----------------------------------------------------------------------------------------
    def _plan_clicked(self, key):
        if self.checking:
            self._check_clicked(key)
            return
        if key and key.startswith("room:"):
            self.set_ref(int(key[5:]))
            return
        self.sel_key = key
        self._render_selection()
        self._arr_buttons()
        shown = self._shown_plan() or self.plan
        it = shown.item(key) if (shown is not None and key) else None
        if it is None:
            return
        cats = self.view.form.cats if self.view is not None else {}
        exp = cats.get(it.section) or cats.get(REAL_SECTION.get(it.kind))
        if exp is not None:
            exp.IsExpanded = True
            try:
                exp.BringIntoView()
            except Exception:
                pass

    # -- arranging by hand (docs/UI_STANDARD.md section 4, arrange.py) ------------------------------
    def _arr_init(self):
        self.arr_undo = []              # (arrangement, entry door place) before each move, newest last
        self.btnArrLeft.Click += lambda s, e: self.arr_step(-1.0, 0.0)
        self.btnArrRight.Click += lambda s, e: self.arr_step(1.0, 0.0)
        self.btnArrUp.Click += lambda s, e: self.arr_step(0.0, 1.0)
        self.btnArrDown.Click += lambda s, e: self.arr_step(0.0, -1.0)
        self.btnArrOut.Click += lambda s, e: self.arr_take_out()
        self.btnArrNext.Click += lambda s, e: self.arr_next()
        self.btnArrUndo.Click += lambda s, e: self.arr_undo_one()
        self.btnArrAuto.Click += lambda s, e: self.arr_auto()
        self.PreviewKeyDown += self._arr_key
        self._arr_buttons()

    def _arr_plan(self, vm):
        """The plan of vm with its unit coolers (what the rules are checked on)."""
        _sel, plan = B.equipment_selection(vm)
        return plan if plan is not None else LY.plan_from(vm)

    def _arr_buttons(self):
        kind = AR.kind_of(self.sel_key) if not self.checking else None
        for b in (self.btnArrLeft, self.btnArrRight, self.btnArrUp, self.btnArrDown):
            b.IsEnabled = kind in ("light", "shelf", "evap", "entry")
        self.btnArrOut.IsEnabled = kind in ("light", "shelf", "camshelf")
        self.btnArrUndo.IsEnabled = bool(self.arr_undo)
        self.btnArrNext.IsEnabled = self.vm is not None and self.room is not None and self.nofit is None and not self.checking
        from walkincooler.viewmodel import anchored
        self.btnArrAuto.IsEnabled = self.vm is not None and (AR.is_changed(self.vm) or self._stepped is not None or (
            self.room is None and not self.edit_ids and not self.vm.Smallest) or bool(anchored(getattr(self.vm, "EntryAt", None))))
        if self.vm is not None and not kind:
            self.txtArrHint.Text = AR.summary(self.vm) or \
                u"Click a unit cooler, shelving unit, ceiling light or the entry door to move it."
        elif kind:
            self.txtArrHint.Text = {
                "light": u"Arrows: along the wing; up / down: toward the back or the doors. Shift: 1 in.",
                "shelf": u"Arrows: along the back wall; the next units give way. Shift: 1 in.",
                "camshelf": u"It stands behind its door: Take out, or move the doors (Doors shift).",
                "evap": u"Arrows: along the wall it hangs on. Shift: 1 in.",
                "entry": u"Arrows: along its end wall (sets Entry door place). Shift: 1 in."}[kind]

    def _arr_done(self, arr, at, note):
        """Keep a move: the one before goes on the Undo list; the plan, checks and (editing) the model follow."""
        vm = self.vm
        self.arr_undo.append((AR.copy_state(vm), dict(getattr(vm, "EntryAt", None) or {}), None))
        del self.arr_undo[:-50]
        vm.Arrangement = arr
        if at is not None:
            vm.EntryAt = at
        vm.OnPropertyChanged("Arrangement")
        self.recompute()
        self._arr_buttons()
        self.say(note or u"Moved.")

    def arr_step(self, along, across):
        if self.vm is None or self.checking:
            return
        kind = AR.kind_of(self.sel_key)
        if kind is None:
            return self.say(u"Select a unit cooler, shelving unit, ceiling light or the entry door in the plan first.")
        step = (AR.FINE_IN if Keyboard.Modifiers & ModifierKeys.Shift else AR.STEP_IN) / 12.0
        if kind != "light" and across:                 # up / down: along the wall for everything but a light
            along, across = across, 0.0
        arr, at, why = AR.step(self.vm, self._arr_plan, self.sel_key, along * step, across * step)
        if arr is None:
            return self.say(u"Not moved: " + why, SV.WARN)
        self._arr_done(arr, at, why)

    def arr_take_out(self):
        if self.vm is None or self.checking:
            return
        key = self.sel_key
        arr, at, why = AR.take_out(self.vm, self._arr_plan, key)
        if arr is None:
            return self.say(u"Not taken out: " + why, SV.WARN)
        self.sel_key = None
        self._render_selection()
        self._arr_done(arr, at, why)

    def arr_undo_one(self):
        if not self.arr_undo or self.vm is None:
            return
        arr, at, stood = self.arr_undo.pop()
        if stood is not None and stood[0] == "size" and self.room is None:
            if stood[1] is not None:
                SM.put(self.vm, SM.Size(stood[1], self.vm.SelectedEntryEnd.key, 0, 0, 0))
            self.vm.Smallest, self.vm.StorageArea, self._sized = stood[3], stood[2], (None, None, None)
        elif stood is not None and stood[0] != "size" and self.room is not None:
            self._stand_back(stood)
        self.vm.Arrangement = arr
        self.vm.EntryAt = at or {"from": "auto", "along": None, "back": None}
        self.vm.OnPropertyChanged("Arrangement")
        self.recompute()
        self._arr_buttons()
        self.say(u"Undone.")

    def arr_auto(self):
        if self.vm is None:
            return
        arr, at = AR.arrange_for_me()
        if self._stepped is not None and self.room is not None:        # the place goes back to the tool, or to the user's
            stood, self._stepped = self._stepped, None
            now = self._stood()
            self._stand_back(stood)
            self._arr_done(arr, at, u"The cooler is back at its best place (Undo brings yours back).")
            self.arr_undo[-1] = self.arr_undo[-1][:2] + (now,)
            return
        if self.room is None and not self.edit_ids and not self.vm.Smallest:
            was = ("size", ST.size_of(self.vm), self.vm.StorageArea, False)
            self.vm.Smallest, self._sized = True, (None, None, None)
            self._arr_done(arr, at, u"The smallest cooler that works (Undo brings yours back).")
            self.arr_undo[-1] = self.arr_undo[-1][:2] + (was,)
            return
        self._arr_done(arr, at, u"Everything is back where the tool puts it (Undo brings your arrangement back).")

    def _stood(self):
        """Where the cooler stands and what of it is held, to come back to."""
        vm = self.vm
        return (ST.now(vm, self.room.space), vm.SelectedDoorsFace.key, vm.FixWall, vm.FixEntry, vm.FitRoom, ST.size_of(vm),
                self._stepped, dict(self._moves), vm.UseMinimums, vm.AddBackShelving)

    def _stand_back(self, was):
        """Back to what _stood() gave."""
        (k, entry, turn, end), face, wall, door, largest, size, stepped, moves, minimum, shelving = was
        vm = self.vm
        if k >= len(self.room.space.edges):             # the room changed since
            return
        p = ST.Place(k, None, entry, turn, face, end)
        if size is not None:
            p.fit = RO.Fit(None, None, size[0], size[1], None)
            p.fit.n2, p.fit.depth2 = size[2], size[3]
        self._take(p, size is not None)
        vm.FixWall, vm.FixEntry, vm.FitRoom, self._stepped, self._auto = wall, door, largest, stepped, None
        self._moves, vm.UseMinimums, vm.AddBackShelving = dict(moves), minimum, shelving
        vm.room_ref = RR.reference(self.room)

    def arr_next(self):
        """The cooler at the next wall or end where it fits, the best first; it stays there until Arrange for me."""
        vm = self.vm
        if vm is None or self.room is None or self.checking:
            return
        ps = [p for p in self._all_places(None if vm.FitRoom else ST.size_of(vm), True)
              if not ST.rules_out(vm, self.room.space, p)]
        ps.sort(key=lambda p: (tuple(-x for x in ST.aim(p.fit)), p.k, p.entry or u"", p.turn or u"", p.end or u""))
        here = ST.now(vm, self.room.space)
        keys = [p.key for p in ps]
        if not [k for k in keys if k != here]:
            return self.say(u"It fits nowhere else in {0}.".format(self.room.space.name), SV.WARN)
        i = (keys.index(here) + 1) % len(ps) if here in keys else 0
        was = self._stood()
        if self._stepped is None:
            self._stepped = was
        self._take(ps[i], vm.FitRoom)
        vm.FixWall = vm.FixEntry = True
        self._auto = None
        self._arr_done(AR.copy_state(vm), None, u"Place {0} of {1}: {2}, {3}.".format(
            i + 1, len(ps), ST.label(self.room.space, ps[i]), RO._size(ps[i].fit)))
        self.arr_undo[-1] = self.arr_undo[-1][:2] + (was,)

    def _arr_key(self, sender, e):
        """Arrow keys step, Delete takes out, Esc clears, Ctrl+Z undoes: on the Create tab, not while typing."""
        try:
            if self.checking or self.vm is None:
                return
            fe = Keyboard.FocusedElement
            if fe is not None and fe.GetType().Name in ("TextBox", "ComboBox", "ComboBoxItem", "PasswordBox"):
                return
            k = e.Key
            if k == Key.Z and Keyboard.Modifiers & ModifierKeys.Control:
                self.arr_undo_one()
            elif AR.kind_of(self.sel_key) is None:
                return
            elif k == Key.Left:
                self.arr_step(-1.0, 0.0)
            elif k == Key.Right:
                self.arr_step(1.0, 0.0)
            elif k == Key.Up:
                self.arr_step(0.0, 1.0)
            elif k == Key.Down:
                self.arr_step(0.0, -1.0)
            elif k == Key.Delete:
                self.arr_take_out()
            elif k == Key.Escape:
                self._plan_clicked(None)
            else:
                return
            e.Handled = True
        except Exception:
            pass

    # -- check mode -----------------------------------------------------------------------------------
    def _tab_changed(self, sender, args):
        if args.OriginalSource is self.tabs:
            self.set_mode(self.tabs.SelectedItem is self.tabCheck)

    def set_mode(self, checking):
        """Create or Check: the tabs choose what the one plan and the one Checks list show."""
        if checking == self.checking:
            return
        self.checking = checking
        show, hide = Visibility.Visible, Visibility.Collapsed
        want = self.tabCheck if checking else self.tabCreate
        if self.tabs.SelectedItem is not want:
            self.tabs.SelectedItem = want
        for el in (self.bdChips, self.bdForm, self.gsForm, self.btnPlace, self.btnPick, self.btnPlane, self.spNumbers,
                   self.bdArrange):
            el.Visibility = hide if checking else show
        self.spBuiltBox.Visibility = show if checking else hide
        col, gap = self.FindName("colForm"), self.FindName("colFormGap")
        if checking:                                           # the plan takes the settings column
            self._form_w = col.Width
            col.Width = gap.Width = GridLength(0)
        else:
            col.Width = self._form_w or GridLength(340)
            gap.Width = GridLength(8)
        self.btnNew.Visibility = show if (self.edit_ids and not checking) else hide
        self.chkLive.Visibility = self.btnNew.Visibility
        self.txtLegend.Text = LEGEND[checking]
        self.render()
        if checking:
            self.request_refresh()

    def render_check(self):
        r = self.reading
        self.pnlFix.Visibility = Visibility.Collapsed
        self.spBuilt.Children.Clear()
        self.spChecks.Children.Clear()
        self.btnSync.Visibility = Visibility.Visible if r is not None else Visibility.Collapsed
        if r is None or not r.built.plan.ok:
            p = LY.Plan()
            p.message = r.built.plan.message if r is not None else u"Select a placed cooler, or anything in it."
            self.planview.set_plan(p)
            self.txtHeadline.Text = u"Walk-In Cooler"
            self.txtChecks.Text = self.txtSelKind.Text = u""
            self.txtSelName.Text = p.message
            return
        b = r.built
        p, s = b.plan, b.sel
        self.planview.set_plan(p, self.check_key, self._marks(b.findings, p))
        self.txtHeadline.Text = u"In the model: {0} · {1} doors · {2} clear".format(
            r.vm.SelectedBoxType.Label, _doors(p), p.size_text(format_feet_inches))
        self._render_summary(b.findings)
        it = p.item(self.check_key) if self.check_key else None
        self.txtSelName.Text = it.label if it is not None else u"Placed cooler"
        self.txtSelKind.Text = u"Selected in Revit" if it is not None else u"Updates as you change the model"
        add = self.spBuilt.Children.Add
        add(_kv(u"Load", _btuh(s.load.required_btuh), True))
        if s.evaporator is not None:
            add(_kv(u"Unit coolers installed", u"{0} · {1}".format(s.evap_count, _btuh(s.evap_btuh))))
        if s.condensing_unit is not None:
            add(_kv(u"Condensing unit installed", _btuh(s.cu_btuh)))
        add(_kv(u"Narrowest aisle", u"{0:.0f}\"".format(p.aisle_in)))
        for t in RD.pipe_text(b):
            add(_tb(t[0].upper() + t[1:], "KitText"))
        due = r.due(RD.LINE_ROLE) or r.due(RD.ZONE_ROLE)
        self.btnSync.IsEnabled = bool(due) and not self._busy
        self._render_redo()
        self._fill_checks(b.findings, MODEL_FIX_KEYS)

    def _check_clicked(self, key, zoom=False):
        """An item of the placed cooler was clicked: Revit selects it; zoom: and zooms the view to it."""
        self.check_key = key
        self.render_check()
        it = self.reading.built.plan.item(key) if (self.reading is not None and key) else None
        ids = it.extra.get("ids") if it is not None else None
        if ids:
            def go():
                if zoom:
                    UR.show(HOST_APP.uidoc, [_eid(v) for v in ids])
                    return
                HOST_APP.uidoc.Selection.SetElementIds(List[ElementId](
                    [i for i in (_eid(v) for v in ids) if HOST_APP.doc.GetElement(i) is not None]))
            self.run_in_revit(go)

    def request_refresh(self):
        """One new reading when Revit is idle, however many changes asked for it."""
        if self._closing or self._pending or not self.checking:
            return
        self._pending = True
        if not events.execute_in_revit_context(self._refresh_now):
            self._pending = False

    def _refresh_now(self):
        self._pending = False
        if self._closing or not self.checking:
            return
        try:
            doc = B.bind(self.resources_dir)
            ctx = None
            if doc is not None and not doc.IsFamilyDocument:
                ctx = RD.find(HOST_APP.uidoc.Selection.GetElementIds()) or RD.find(self.check_ids)
            self.reading = RD.read(ctx) if ctx is not None else None
            if ctx is not None:
                self.check_ids = [e.Id for e in (ctx.get("group"), ctx["door_wall"]) if e is not None]
            self._follow_selection()
            self.dispatch(self.render)
        except Exception:
            err = traceback.format_exc()
            self.reading = None
            self.dispatch(lambda: (self.render(), setattr(self.txtChecks, "Text", u"Could not read the cooler:\n" + err)))

    def _follow_selection(self):
        """Mark the selected item on the plan. True when a selected element is not part of this cooler."""
        vals = set(B.get_id_val(i) for i in HOST_APP.uidoc.Selection.GetElementIds())
        r = self.reading
        if r is None:
            return bool(vals)
        self.check_key = next(("id:{0}".format(f.id) for f in r.found if f.id in vals), None)
        return bool(vals - r.watch)

    def on_doc_changed(self, sender, args):
        if self.room is not None and not (self._closing or self._room_pending or self._busy):
            try:
                doc = args.GetDocument()
                if doc.Equals(B.doc) and self.room.touched(
                        doc, list(args.GetAddedElementIds()) + list(args.GetModifiedElementIds()),
                        args.GetDeletedElementIds()):
                    self.request_room()
            except Exception:
                pass
        if not (self._closing or self.checking or self._busy or self._real_pending) and self.real is not None \
                and self.edit_ids:
            try:                                # the edited cooler was changed in Revit: draw it as it stands now
                doc = args.GetDocument()
                if doc.Equals(B.doc) and self.real.touched(
                        doc, list(args.GetAddedElementIds()) + list(args.GetModifiedElementIds()),
                        args.GetDeletedElementIds()):
                    self.request_real()
            except Exception:
                pass
        if self._closing or not self.checking or self._pending or self.reading is None:
            return
        try:
            doc = args.GetDocument()
            if doc.Equals(B.doc) and self.reading.touched(
                    doc, list(args.GetAddedElementIds()) + list(args.GetModifiedElementIds()),
                    args.GetDeletedElementIds()):
                self.request_refresh()
        except Exception:
            pass

    def on_selection_changed(self, sender, args):
        if self._closing or not self.checking:
            return
        try:
            if self._follow_selection():
                self.request_refresh()
            else:
                self.dispatch(self.render)
        except Exception:
            pass

    def on_context_changed(self, sender, args):
        """View activated or document closed: the cooler may be in another model now."""
        if self.checking and not self._closing:
            try:
                doc = HOST_APP.doc
                if doc is None or not doc.Equals(B.doc):
                    self.reading = self.check_ids = None
                    self.request_refresh()
            except Exception:
                self.reading = None

    def _sync_clicked(self, sender, args):
        if self._busy:
            return
        self.btnSync.IsEnabled = False

        def go():
            B.bind(self.resources_dir)
            ctx = RD.find(self.check_ids)
            if ctx is None:
                self.request_refresh()
                return
            lines = RD.sync(RD.read(ctx, False)) or [u"Pipes and clearances already match the cooler."]
            self.dispatch(lambda: setattr(self.vm, "StatusText", u" ".join(lines)))
            self.request_refresh()
        if not self.run_in_revit(go):
            self.btnSync.IsEnabled = True

    # -- calculation sheet ----------------------------------------------------------------------------
    def _calc_source(self):
        """(design, selection, electrical, findings, vm, pipe nets, basis) of what the window shows, or None."""
        if self.checking:
            r = self.reading
            b = r.built if r is not None else None
            if b is None or not b.plan.ok or b.sel is None:
                return None
            return b.design, b.sel, b.elec, b.findings, r.vm, b.nets, u"Basis: the cooler as it stands in the model"
        if self.sel is None or self.elec is None:
            return None
        return (self.design, self.sel, self.elec, self.findings, self.vm, (),
                u"Basis: the design settings in the Walk-In Cooler window")

    def _calc_clicked(self, then):
        if not self.checking:
            self.timer.Stop()
            self.recompute()                # a change typed just now counts
        src = self._calc_source()
        if src is None:
            return
        d, sel, elec, findings, vm, nets, basis = src
        ids = self.check_ids if self.checking else self.edit_ids

        def go():
            doc = B.bind(self.resources_dir)
            if not self.checking and self._doc_key(doc) != self.doc_key:
                self._say(u"The active model changed: reopening for it.")
                self.route()
                return
            ctx = RD.find(ids) if ids else None
            info = doc.ProjectInformation
            project = u"  ".join(x for x in (info.Number, info.Name) if x)
            tabs = CS.tables(d, sel, elec, findings, vm.SelectedRefrigerant.key, nets, _panel_order(vm))
            head = CS.heading(project, basis, System.DateTime.Now.ToString("yyyy-MM-dd"))
            label = u"{0} door {1}".format(d.display_doors, d.box_type)
            then(doc, ctx.get("cooler_id") if ctx is not None else None, label, tabs, head)
        self.run_in_revit(go)

    def say(self, text, sev=None):
        """One line in the status bar, in the colour of its severity (odishared.ui.severity). The bar shows the view
        model's StatusText, which the builder writes too."""
        def go():
            self._say_sev = sev
            self._paint_status(sev)
            if sev is None:
                self.statusLabel.ToolTip = None
            if self.vm is not None:
                self.vm.StatusText = text or u""
        self.dispatch(go)

    _say = say

    def _paint_status(self, sev):
        if sev is None:
            self.statusLabel.SetResourceReference(TextBlock.ForegroundProperty, "KitText")
        else:
            self.statusLabel.Foreground = UT.sev_brush(sev, UT.is_dark(self))

    def _save_csv(self, doc, cooler_id, label, tabs, head):
        path = forms.save_file(file_ext="csv", default_name=u"Walk-In Cooler Calculations - " + label)
        if not path:
            return
        try:
            with io.open(path, "w", encoding="utf-8-sig", newline="") as f:       # the mark makes Excel read ft² and °F
                f.write(CS.to_csv(tabs, head))
        except (IOError, OSError) as ex:
            self.say(u"The file could not be saved. If it is open in Excel, close it and try again. ({0})".format(ex),
                     SV.FAIL)
            return
        self._say(u"Calculations saved: {0}".format(path))

    def _draw_calc(self, doc, cooler_id, label, tabs, head):
        view, redrawn, placed = CV.draw(doc, cooler_id, label, tabs, head)
        sheets = [p[0] for p in placed if p[0] is not None]
        notes = u" ".join(p[2] for p in placed if p[0] is None and p[2])
        new = sum(1 for p in placed if p[1])
        where = u""
        if sheets:
            where = u", {0} page{1} on sheet{1} {2}{3}.".format(len(placed), u"s" if len(placed) > 1 else u"",
                                                             u", ".join(s.SheetNumber for s in sheets),
                                                             u" ({0} new)".format(new) if new else u"")
        if any(u"no title block" in p[2] for p in placed):
            notes = (notes + u" The project has no title block: the sheets have none.").strip()
        if notes:
            where += u" " + notes
        sheet = sheets[0] if sheets else None
        self._say(u"{0}: {1}{2}".format(u"Calculation view updated" if redrawn else u"Calculation view made",
                                        B.get_element_name(view), where))
        HOST_APP.uidoc.RequestViewChange(sheet if sheet is not None else view)

    # -- Revit side -----------------------------------------------------------------------------------
    def run_in_revit(self, fn, done=None, status=None):
        """fn() in Revit's API context. True when Revit took the job. The jobs of this window end by themselves and
        count on a dispatch that waits, so this is not the Bridge's run_in_revit; what fails is said in the status bar
        (a ValueError is its own reason; anything else its last line, the whole trace in the bar's tooltip)."""
        def safe():
            try:
                fn()
            except ValueError as ex:
                self.say(u"{0}".format(ex), SV.FAIL)
            except Exception:
                trace = traceback.format_exc()
                self.say(u"It failed: {0}".format(trace.strip().split("\n")[-1]), SV.FAIL)
                self.dispatch(lambda: setattr(self.statusLabel, "ToolTip", trace))
        return bool(events.execute_in_revit_context(safe))

    def dispatch(self, fn, *args):
        """fn on the window's thread, and wait for it (the Bridge's does not wait)."""
        try:
            self.Dispatcher.Invoke(Action(lambda: fn(*args)))
        except Exception:
            fn(*args)

    @staticmethod
    def _doc_key(doc):
        return (doc.Title, doc.PathName) if doc is not None else None

    def route(self):
        """Open on the selected cooler (edit) or a new design (call in Revit API context)."""
        doc = B.bind(self.resources_dir)
        self.doc_key = self._doc_key(doc)
        ctx = None
        shared = self._offer_share(doc)
        try:
            ctx = B.detect_existing_cooler_selection()
        except Exception:
            ctx = None
        vm, _notes = B.new_viewmodel(ctx)
        edit_ids, name, room, note, bad = None, None, None, shared, None
        if ctx is not None:
            if vm.room_ref:
                try:
                    room = RR.find(vm.room_ref, [B.get_id_val(i) for i in list(ctx["delete_ids"]) + list(ctx["extra_ids"])])
                except ValueError as ex:
                    note = u"{0}".format(ex)
            grp = ctx.get("group")
            edit_ids = [grp.Id] if grp is not None else [ctx["door_wall"].Id]
            name = B.get_element_name(grp.GroupType) if grp is not None else (
                B.PM.get_text(ctx["door_wall"], B.PM.UNIT_NAME) or u"cooler")
            miss = B.missing_items(ctx)
            if miss:
                vm.StatusText = u"Missing in the model: {0}. Click Update to add {1} again.".format(
                    B.missing_text(miss), u"it" if len(miss) == 1 and miss[0][2] - miss[0][1] == 1 else u"them")
            if ctx.get("claimed"):
                note = u"This cooler was a copy: it is now a unit of its own. Click Update to give it its own planes."
        else:
            vm.Smallest = True
            try:
                room = RR.selected()
                if room is not None:
                    vm.room_ref = RR.reference(room)
                    note = u"The tool takes the wall that gives the largest cooler; pick another one below."
            except ValueError as ex:
                note = bad = u"{0}".format(ex)
        self.real = None
        if edit_ids:
            self.read_real(edit_ids)
        self.dispatch(lambda: self.set_vm(vm, edit_ids, name, room, note, bad))

    def _offer_share(self, doc):
        """Two panels of two units selected, standing against each other: offer to make them one. Returns what was
        done, as text, or None."""
        try:
            sel = [doc.GetElement(i) for i in HOST_APP.uidoc.Selection.GetElementIds()]
            if len(sel) != 2 or any(B._parse_cooler_tag(e)[1] not in B.SHARABLE for e in sel) \
                    or B._parse_cooler_tag(sel[0])[0] == B._parse_cooler_tag(sel[1])[0] or not B._beside(*sel):
                return None
            one, two = u"Share one panel", u"Share one panel and add a door between the units"
            pick = forms.alert(u"These two panels stand back to back between two units. One panel is enough: the "
                               u"thicker one stays. With a door, the freezer is entered through the cooler.",
                               title=u"Walk-In Cooler", options=[one, two, u"Leave both panels"])
            if pick not in (one, two):
                return None
            text = B.share_walls(sel[0], sel[1], pick == two)
            keep = [e.Id for e in sel if e.IsValidObject]
            HOST_APP.uidoc.Selection.SetElementIds(List[ElementId](keep))
            return text
        except ValueError as ex:
            return u"{0}".format(ex)
        except Exception:
            return None

    def _new_clicked(self, sender, args):
        def go():
            doc = B.bind(self.resources_dir)
            self.doc_key = self._doc_key(doc)
            vm, _n = B.new_viewmodel(None)
            settings = self.vm.settings() if self.vm is not None else None
            if settings:
                settings["Room"], settings["FixWall"], settings["FixEntry"] = None, False, False
                vm.apply_settings(settings)
            self.dispatch(lambda: self.set_vm(vm, None, None))
        self.run_in_revit(go)

    def _select_clicked(self, sender, args):
        ids = self.check_ids if self.checking else self.edit_ids

        def go():
            B.bind(self.resources_dir)
            live = [i for i in ids or () if B.doc.GetElement(i) is not None]
            ctx = B.detect_existing_cooler_selection(live) if live else None
            if ctx is None:
                self._say(u"The cooler is no longer in the model.")
                return
            self._say(u"Selected {0} parts of the cooler: move or copy them together.".format(B.select_unit(ctx)))
        self.run_in_revit(go)

    def _set_busy(self, busy, text=None):
        """The Bridge's busy state (its buttons are off while Revit works), and Place only with a valid design."""
        UW.Bridge._set_busy(self, busy, text)
        self.btnPlace.IsEnabled = not busy and self.vm is not None and not self.vm.ValidationMessage and self.nofit is None

    def _place_clicked(self, sender, args, live=False):
        if self.vm is None or self.vm.ValidationMessage or self._busy:
            return
        self._set_busy(True)
        vm = self.vm
        edit_ids = self.edit_ids

        def go():
            try:
                doc = B.bind(self.resources_dir)
                if self._doc_key(doc) != self.doc_key:
                    self.dispatch(lambda: setattr(vm, "StatusText",
                                                  u"The active model changed: reopening for it."))
                    self.route()
                    return
                ctx, notes = None, None
                if edit_ids:
                    there = [i for i in edit_ids if doc.GetElement(i) is not None]
                    if there:
                        ctx = B.detect_existing_cooler_selection(there)
                    if ctx is None:
                        self.dispatch(lambda: setattr(vm, "StatusText",
                                                      u"The cooler being edited is gone: placing a new one."))
                    else:
                        notes = B.describe_relocations(ctx)
                if live and (ctx is None or notes or self.room is not None):
                    self.dispatch(lambda: setattr(vm, "StatusText", u"Click Update to apply this change."))
                    return
                self._confirmed = False
                bad = [f for f in self.findings if f.status == R.FAIL]
                if bad and not live:
                    if not forms.alert(u"{0} to fix:\n\n{1}\n\n{2} it anyway?".format(
                            len(bad), u"\n".join(f.title for f in bad[:6]), u"Update" if ctx is not None else u"Place"),
                            yes=True, no=True):
                        self.say(u"Not placed." if ctx is None else u"Not updated.")
                        return
                    self._confirmed = True
                if not notes:
                    vm.keep_door_layout = None
                at = None
                if self.room is not None:
                    at = self._stand_in_room()
                    if at is None:
                        return
                elif ctx is None:
                    vm.room_ref = None
                base = self.line_base if (ctx is None and at is None) else None
                out = B.place(vm, ctx, notes, at, base=base)
                if out is None:
                    self.dispatch(lambda: setattr(vm, "StatusText", u"Cancelled."))
                    return
                result, summary = out
                ids, drawn = self._after_build(vm, result)
                self.read_real(ids)
                if drawn:
                    summary += u"\n" + u"\n".join(drawn)
                if ids and not live:
                    try:
                        HOST_APP.uidoc.Selection.SetElementIds(List[ElementId](ids))
                    except Exception:
                        pass
                self._end_undo(True)
                pushed = (self._live_key(), self._size_key())
                if result.get("unchanged"):
                    title = u"Unchanged"
                elif result.get("is_update"):
                    title = u"Updated"
                else:
                    title = u"Placed"
                name = result.get("group_name")

                def done():
                    self.line_base = None
                    if self.room is None:
                        self.txtRoom.Text = NO_ROOM
                    self._pushed = pushed
                    self.edit_ids, self.edit_name = ids, name
                    self.check_ids = ids
                    self.btnNew.Visibility = self.btnSelect.Visibility = Visibility.Visible if ids else Visibility.Collapsed
                    self.chkLive.Visibility = self.btnNew.Visibility
                    self._show_placed(title, summary, not live)
                    self.say(u"{0}: {1}. What was done is under Numbers. Change settings and click Update to rebuild "
                             u"it.".format(title, name), SV.OK)
                    self.render()
                self.dispatch(done)
            finally:
                self._end_undo(False)
                self.dispatch(lambda: self._set_busy(False))
                if self.room is not None:
                    self.request_room()

        if not self.run_in_revit(go):
            self._set_busy(False)

    def _show_placed(self, title, summary, bring=True):
        """What Place or Update did, in the Numbers tab (it was a dialog)."""
        sp = self.spPlaced
        sp.Children.Clear()
        sp.Children.Add(_tb(title, "KitText", True))
        for line in (summary or u"").replace("\r", "").split("\n"):
            if line.strip():
                sp.Children.Add(_tb(line, "KitText", margin=(0, 2, 0, 0)))
        self.expPlaced.Visibility = Visibility.Visible
        if bring:
            self.tabsRight.SelectedItem = self.tabNumbers

    def _stand_in_room(self):
        """Where the cooler goes in its room: (corner, right, back, level), after moving walls when allowed and agreed;
        None: not now, the window says why (Revit API context)."""
        was = self._fit_key()
        if not self.read_room_again():
            self._say(u"Not placed: pick the room again.")
            return None
        if self._fit_key() != was:
            self._say(u"The room changed: check the new fit, then click again.")
            return None
        fit, rd = self.fit, self.room
        if not fit.ok and not self._confirmed and forms.alert(u"The cooler does not fit the room with its clearances:\n\n{0}.".format(
                fit.why[:1].upper() + fit.why[1:]), options=[u"Place anyway", u"Cancel"]) != u"Place anyway":
            self._say(u"Not placed.")
            return None
        if fit.moves:
            inches = dict((i, int(round(d * 12.0))) for i, d in fit.moves.items())
            if forms.alert(u"Place moves {0} out.\n\n{1}Doors and anything hosted on it move along. One Undo takes it all "
                           u"back.".format(OF.walls_text(rd.space, inches), u"".join(
                               x + u"\n\n" for x in OF.effects(rd.space, inches))),
                           options=[u"Move and place", u"Cancel"]) != u"Move and place":
                self._say(u"Not placed.")
                return None
            self._undo = TransactionGroup(B.doc, "Walk-In Cooler: move walls and place")      # one undo; cancel restores
            self._undo.Start()
            try:
                rd = RR.move(rd, fit, self._own_ids())
            except ValueError as ex:
                self.say(u"Not placed: {0}".format(ex), SV.FAIL)
                return None
            vm, self._moves = self.vm, {}
            fit = RO.solve(rd.space.view(), RO.need_for(vm), fit.n, fit.depth, vm.SelectedKeepTo.key,
                           n2=fit.n2, depth2=fit.depth2)
            if not fit.ok:                                             # the wall goes back with the undo
                self.say(u"Not placed: {0} after the wall moved.".format(fit.why), SV.FAIL)
                return None
            self.room, self.fit = rd, fit
        self.vm.room_ref = RR.reference(rd)
        return rd.frame(fit) + (rd.level,)

    def _end_undo(self, keep):
        g, self._undo = self._undo, None
        if g is not None and g.HasStarted() and not g.HasEnded():
            if keep:
                g.Assimilate()
            else:
                g.RollBack()

    def _fit_key(self):
        f = self.fit
        return None if f is None else (f.view.k, f.n, round(f.depth, 3), f.n2, round(f.depth2 or 0.0, 3), f.ok, [round(x, 3) for x in f.box],
                                       sorted((i, round(d, 3)) for i, d in f.moves.items()))

    def _on_closed(self, sender, args):
        self._closing = True
        try:
            if self._exec_id is not None and hasattr(events, "delayed_unregister_exec_handlers"):
                events.delayed_unregister_exec_handlers(self._exec_id)
            else:
                events.stop_events()
        except Exception:
            pass
        try:
            self.timer.Stop()
        except Exception:
            pass
        try:
            script.set_envvar(ENVVAR_KEY, None)
        except Exception:
            pass


def launch(resources_dir):
    """Ribbon button entry: open the window (or bring it up, odishared.ui.window.launch), on the selected cooler or a
    new design."""
    made = []

    def make():
        win = CoolerWindow(resources_dir)
        events.handle("doc-changed")(win.on_doc_changed)
        events.handle("view-activated", "doc-closed")(win.on_context_changed)
        if not HOST_APP.is_older_than(2023):
            events.handle("selection-changed")(win.on_selection_changed)
        win.route()
        made.append(win)
        return win
    win = UW.launch(ENVVAR_KEY, make)
    if not made and win is not None:
        try:
            win.route()
        except Exception:
            pass
    return win
