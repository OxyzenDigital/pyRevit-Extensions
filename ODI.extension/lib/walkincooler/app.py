# -*- coding: utf-8 -*-
"""Walk-In Cooler: one modeless window (same concept as the ADA Restroom window).

  Chips      box type, display-door count, clear depth, product: one click re-plans the cooler.
  Plan       the box as it will be built, seen from the sales floor; click an item for its properties.
  Palette    Revit-style Properties: Box, Doors, Shelving, Lighting and power, Refrigeration, Load calculation,
             Electrical, Code checks. Every change re-runs the engine (loadcalc, electrical, rules) and the plan.
  Check      the placed cooler read back from the model (reader.py): its items where they stand, the equipment
             installed, code checks, pipes and clearances; it follows the selection and every change in Revit.
  Place      picks the front-left exterior corner and builds the group; with a placed cooler selected when the window
             opens (or right after placing), the button updates that cooler in place.

Revit work (picks, transactions, reading the selection) runs in Revit's API context (execute_in_revit_context).
The design settings are stored with the placed cooler and read back when it is edited. (Revit / IronPython.)"""

import io
import json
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
from System.Windows.Controls import Border, Button, Grid, ColumnDefinition, StackPanel, TextBlock
from System.Windows.Controls import Orientation
from System.Windows import GridLength, GridUnitType
from System.Windows.Media import SolidColorBrush
from System.Windows.Media import Color as WColor
from System.Windows.Threading import DispatcherTimer

from Autodesk.Revit.DB import ElementId
from Autodesk.Revit.UI import TaskDialog

from pyrevit import forms, script, HOST_APP
from pyrevit.revit import events
try:
    from pyrevit import EXEC_PARAMS
except Exception:
    EXEC_PARAMS = None

from walkincooler import builder as B
from walkincooler import calcsheet as CS
from walkincooler import calcview as CV
from walkincooler import catalog as C
from walkincooler import electrical as E
from walkincooler import layout as LY
from walkincooler import loadcalc as LC
from walkincooler import planview as PV
from walkincooler import reader as RD
from walkincooler import rules as R
from walkincooler.viewmodel import format_feet_inches

ENVVAR_KEY = "ODI_WALKIN_COOLER_WINDOW"
STATUS_COLORS = {R.FAIL: "#B91C1C", R.WARN: "#B45309", R.INFO: "#1F6FD1", R.PASS: "#15803D"}
STATUS_TEXT = {R.FAIL: u"Fix", R.WARN: u"Warning", R.INFO: u"Note", R.PASS: u"OK"}
SECTION_EXPANDER = {"box": "expBox", "doors": "expDoors", "shelving": "expShelving", "lighting": "expLighting",
                    "refrigeration": "expRefrig"}
DOOR_CHIPS = (3, 5, 8, 11, 15)
DEPTH_CHIPS = (8.0, 10.0, 12.0)
PRODUCT_CHIPS = ("general", "beverage", "dairy", "produce", "meat")
LEGEND = {False: u"Plan, seen from the sales floor. Click an item for its properties. Dashed blue: proposed unit cooler "
                 u"and its air throw.",
          True: u"The cooler as it stands in the model. Click an item to select it in Revit. Dashed purple: condensing "
                u"unit on the roof. Pipes: blue suction, brown liquid, green condensate."}
FIX_KEYS = ("panel_in", "refrigerant", "safety", "max_evaporators", "floor_insulated", "box_lights")


def brush(hexstr):
    h = hexstr.lstrip("#")
    return SolidColorBrush(WColor.FromArgb(255, int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)))


def _tb(text, color="#1E1E1E", bold=False, size=None, margin=None, wrap=True):
    t = TextBlock()
    t.Text = text
    t.Foreground = brush(color)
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
    a = _tb(label, "#3C3C3C", bold)
    b = _tb(value, "#1E1E1E", bold, wrap=False)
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


def _btuh(x):
    return u"{0:,.0f} Btu/h".format(x)


class CoolerWindow(forms.WPFWindow):
    def __init__(self, resources_dir):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "app.xaml"),
                                 handle_esc=False, set_owner=True)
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
        self._busy = False
        self.checking = False         # Check mode
        self.check_ids = None         # ids that find the cooler being checked
        self.reading = None           # reader.Reading
        self.check_key = None
        self._pending = self._closing = False
        self._exec_id = getattr(EXEC_PARAMS, "exec_id", None) if EXEC_PARAMS is not None else None

        self.planview = PV.PlanCanvas(self.cvPlan, self._plan_clicked)
        self.timer = DispatcherTimer()
        self.timer.Interval = TimeSpan.FromMilliseconds(150)
        self.timer.Tick += self._tick
        self.btnPlace.Click += self._place_clicked
        self.btnNew.Click += self._new_clicked
        self.btnSync.Click += self._sync_clicked
        self.btnCsv.Click += lambda s, e: self._calc_clicked(self._save_csv)
        self.btnCalc.Click += lambda s, e: self._calc_clicked(self._draw_calc)
        self.rbDesign.Checked += lambda s, e: self.set_mode(False)
        self.rbCheck.Checked += lambda s, e: self.set_mode(True)
        self.Closed += self._on_closed
        self._build_chips()

    # -- view model ---------------------------------------------------------------------------------
    def set_vm(self, vm, edit_ids=None, edit_name=None):
        self.vm = vm
        self.edit_ids = edit_ids
        self.edit_name = edit_name
        if edit_ids:
            self.check_ids = edit_ids
        self.DataContext = vm
        vm.add_PropertyChanged(self._vm_changed)
        self.btnNew.Visibility = Visibility.Visible if edit_ids else Visibility.Collapsed
        self.recompute()

    def _vm_changed(self, sender, args):
        self.timer.Stop()
        self.timer.Start()

    def _tick(self, sender, args):
        self.timer.Stop()
        self.recompute()

    # -- engine ---------------------------------------------------------------------------------------
    def recompute(self):
        vm = self.vm
        if vm is None:
            return
        try:
            plan = LY.plan_from(vm)
            self.sel = self.design = self.elec = None
            self.findings = []
            if plan.ok:
                self.design = LY.box_design(vm, plan)
                self.sel = LC.design(self.design)
                plan = LY.plan_from(vm, self.sel)
                self.elec = E.electrical(self.sel, self.design, vm.SelectedVoltage.key, **LY.counts(vm, plan))
                self.findings = R.check(self.design, self.sel, self.elec, LY.facts(vm, plan))
            self.plan = plan
            self.render()
        except Exception:
            self.txtChecks.Text = u"Could not compute the design:\n" + traceback.format_exc()
            self.txtChecks.Foreground = brush("#B91C1C")

    # -- rendering ------------------------------------------------------------------------------------
    def render(self):
        self.btnCsv.IsEnabled = self.btnCalc.IsEnabled = self._calc_source() is not None
        if self.checking:
            self.render_check()
            return
        vm, p, s = self.vm, self.plan, self.sel
        self.planview.set_plan(p, self.sel_key)
        self._render_chips()
        editing = bool(self.edit_ids)
        self.btnPlace.Content = u"Update" if editing else u"Place…"
        valid = vm.ValidationMessage
        self.btnPlace.IsEnabled = not valid and not self._busy
        if not p.ok or s is None:
            self.txtHeadline.Text = u"Walk-In Cooler"
            self.txtChecks.Text = valid or p.message
            self.txtChecks.Foreground = brush("#B91C1C")
            return
        head = u"{0} · {1} doors · {2} × {3} clear · {4}".format(
            vm.SelectedBoxType.Label, p.door_n, format_feet_inches(p.clear_w), format_feet_inches(p.clear_d),
            _btuh(s.load.required_btuh))
        if editing:
            head = u"Editing {0}: {1}".format(self.edit_name or u"cooler", head)
        self.txtHeadline.Text = head
        self._render_summary(self.findings, valid)
        self._render_refrigeration()
        self._render_load()
        self._render_electrical()
        self._render_checks()
        self._render_selection()

    def _render_summary(self, findings, valid=u""):
        n = R.summary(findings)
        parts = []
        if valid:
            parts.append(valid)
        if n[R.FAIL]:
            parts.append(u"{0} to fix".format(n[R.FAIL]))
        if n[R.WARN]:
            parts.append(u"{0} warning{1}".format(n[R.WARN], u"s" if n[R.WARN] != 1 else u""))
        parts.append(u"{0} checks pass".format(n[R.PASS]))
        if n[R.INFO]:
            parts.append(u"{0} notes".format(n[R.INFO]))
        self.txtChecks.Text = u"  ·  ".join(parts)
        self.txtChecks.Foreground = brush(STATUS_COLORS[R.FAIL] if (valid or n[R.FAIL]) else
                                          (STATUS_COLORS[R.WARN] if n[R.WARN] else STATUS_COLORS[R.PASS]))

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
                            "#6B6B6B", size=11, margin=(0, 4, 0, 0)))
        if not ok:
            sp.Children.Add(_tb(u" ".join(s.notes) or u"Equipment short of the load.", "#B91C1C",
                                margin=(0, 4, 0, 0)))

    def _render_load(self):
        sp, s = self.spLoad, self.sel
        sp.Children.Clear()
        groups = (("transmission", u"Transmission"), ("infiltration", u"Infiltration"), ("product", u"Product"),
                  ("misc", u"Lights, people, fans"))
        for g, title in groups:
            lines = [l for l in s.load.lines if l.group == g]
            if not lines:
                continue
            sp.Children.Add(_tb(title, "#3C3C3C", True, margin=(0, 6, 0, 1)))
            for l in lines:
                sp.Children.Add(_kv(u"{0}".format(l.label), u"{0:,.0f}".format(l.btu_day)))
                if l.note:
                    sp.Children.Add(_tb(u"   " + l.note, "#6B6B6B", size=11))
        ld = s.load
        sp.Children.Add(_tb(u"Btu per 24 h", "#6B6B6B", size=11, margin=(0, 6, 0, 0)))
        sp.Children.Add(_kv(u"Subtotal", u"{0:,.0f}".format(ld.subtotal)))
        sp.Children.Add(_kv(u"Safety {0:.0f} %".format(100.0 * self.design.safety), u"{0:,.0f}".format(ld.safety_btu)))
        sp.Children.Add(_kv(u"Total", u"{0:,.0f}".format(ld.total_day), True))
        sp.Children.Add(_kv(u"÷ {0:.0f} h run time".format(ld.run_hours), _btuh(ld.box_btuh)))
        sp.Children.Add(_kv(u"+ {0} display door{1}".format(self.design.display_doors,
                                                          u"s" if self.design.display_doors != 1 else u""),
                            _btuh(ld.doors_btuh)))
        sp.Children.Add(_kv(u"Required", _btuh(ld.required_btuh), True))
        sp.Children.Add(_tb(C.REFS["load_method"], "#6B6B6B", size=11, margin=(0, 4, 0, 0)))

    def _render_electrical(self):
        sp, el = self.spElec, self.elec
        sp.Children.Clear()
        for c in el.circuits:
            sp.Children.Add(_tb(c.label, "#1E1E1E", True, margin=(0, 5, 0, 0)))
            sp.Children.Add(_tb(u"{0:.0f} V {1}P · {2:,.0f} VA · {3:.1f} A · {4} A breaker · {5}".format(
                c.volts, c.poles, c.va, c.amps, c.breaker, C.fmt_awg(c.conductor)), "#3C3C3C"))
            for it in c.items:
                sp.Children.Add(_tb(u"   {0}{1}".format(it.label, (u" — " + it.note) if it.note else u""),
                                    "#6B6B6B", size=11))
            if c.note:
                sp.Children.Add(_tb(u"   " + c.note, "#6B6B6B", size=11))
        sp.Children.Add(_tb(u"Connected load", "#3C3C3C", True, margin=(0, 8, 0, 0)))
        for k, va in sorted(el.va_by_voltage().items()):
            sp.Children.Add(_kv(k, u"{0:,.0f} VA".format(va)))
        sp.Children.Add(_tb(u"Place / Update creates the circuits in the model.", "#6B6B6B", size=11,
                            margin=(0, 4, 0, 0)))

    def _finding_row(self, f, with_fix=True):
        b = Border()
        b.BorderBrush = brush("#E4E4E4")
        b.BorderThickness = Thickness(0, 0, 0, 1)
        b.Padding = Thickness(2, 4, 2, 4)
        st = StackPanel()
        head = StackPanel()
        head.Orientation = Orientation.Horizontal
        tag = _tb(STATUS_TEXT[f.status], "#FFFFFF", True, size=10, wrap=False)
        tagb = Border()
        tagb.Background = brush(STATUS_COLORS[f.status])
        tagb.Padding = Thickness(4, 0, 4, 0)
        tagb.Margin = Thickness(0, 1, 6, 0)
        tagb.Child = tag
        head.Children.Add(tagb)
        st.Children.Add(head)
        st.Children.Add(_tb(f.title, "#1E1E1E", f.status in (R.FAIL, R.WARN), margin=(0, 2, 0, 0)))
        if f.detail:
            st.Children.Add(_tb(f.detail, "#3C3C3C", size=11))
        if f.ref:
            st.Children.Add(_tb(f.ref, "#6B6B6B", size=10))
        if with_fix and f.fix is not None and any(k in FIX_KEYS for k in f.fix[1]):
            btn = Button()
            btn.Content = f.fix[0]
            btn.Margin = Thickness(0, 4, 0, 0)
            btn.HorizontalAlignment = System.Windows.HorizontalAlignment.Left
            fix = f.fix[1]
            btn.Click += lambda s, e, fx=fix: self.apply_fix(fx)
            st.Children.Add(btn)
        b.Child = st
        return b

    def _render_checks(self):
        sp = self.spChecks
        sp.Children.Clear()
        for f in self.findings:
            sp.Children.Add(self._finding_row(f))
        fails = [f for f in self.findings if f.status == R.FAIL]
        self.spFixes.Children.Clear()
        if fails:
            self.pnlFix.Visibility = Visibility.Visible
            self.txtFixHead.Text = u"{0} check{1} to fix".format(len(fails), u"s" if len(fails) != 1 else u"")
            for f in fails:
                self.spFixes.Children.Add(self._finding_row(f))
        else:
            self.pnlFix.Visibility = Visibility.Collapsed

    def _render_selection(self):
        p = self.plan
        it = p.item(self.sel_key) if (p is not None and self.sel_key) else None
        if it is None:
            self.txtSelName.Text = u"Walk-In Cooler"
            self.txtSelKind.Text = u"{0} × {1} × {2} exterior".format(
                format_feet_inches(p.ext_w), format_feet_inches(p.ext_d), format_feet_inches(p.height)) if p.ok \
                else u""
            return
        self.txtSelName.Text = it.label
        kinds = {"wall": u"Insulated panel", "door": u"Glass display door", "mullions": u"Door bank",
                 "entry": u"Walk-in entry door", "shelf": u"Shelving", "light": u"Light fixture",
                 "evap": u"Unit cooler (proposed)", "aisle": u"Aisle"}
        txt = kinds.get(it.kind, u"")
        if it.kind == "evap" and self.sel is not None and self.sel.evaporator is not None:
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

    def _render_chips(self):
        on, off = brush("#CCE8FF"), brush("#FFFFFF")
        for b, is_on in self._chips:
            try:
                b.Background = on if (self.vm is not None and is_on()) else off
            except Exception:
                b.Background = off

    # -- fixes ----------------------------------------------------------------------------------------
    def apply_fix(self, fix):
        vm = self.vm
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
            elif k == "box_lights":
                vm.AddLights = True
                opts = sorted(vm.LightSpacingOptions, key=lambda o: -o.spacing_ft)
                for o in opts:
                    vm.SelectedLightSpacing = o
                    if len(LY.plan_from(vm).lights) >= v:
                        break
        self.recompute()

    # -- plan -----------------------------------------------------------------------------------------
    def _plan_clicked(self, key):
        if self.checking:
            self._check_clicked(key)
            return
        self.sel_key = key
        self._render_selection()
        it = self.plan.item(key) if (self.plan is not None and key) else None
        if it is None:
            return
        name = SECTION_EXPANDER.get(it.section)
        exp = getattr(self, name, None) if name else None
        if exp is not None:
            exp.IsExpanded = True
            try:
                exp.BringIntoView()
            except Exception:
                pass

    # -- check mode -----------------------------------------------------------------------------------
    def set_mode(self, checking):
        if checking == self.checking:
            return
        self.checking = checking
        show, hide = Visibility.Visible, Visibility.Collapsed
        for el in (self.bdChips, self.svPalette, self.btnPlace):
            el.Visibility = hide if checking else show
        for el in (self.bdCheck, self.svCheck):
            el.Visibility = show if checking else hide
        self.btnNew.Visibility = show if (self.edit_ids and not checking) else hide
        self.txtLegend.Text = LEGEND[checking]
        self.render()
        if checking:
            self.request_refresh()

    def render_check(self):
        r = self.reading
        self.pnlFix.Visibility = Visibility.Collapsed
        self.spBuilt.Children.Clear()
        self.spBuiltChecks.Children.Clear()
        self.btnSync.Visibility = Visibility.Visible if r is not None else Visibility.Collapsed
        if r is None or not r.built.plan.ok:
            p = LY.Plan()
            p.message = r.built.plan.message if r is not None else u"Select a placed cooler, or anything in it."
            self.planview.set_plan(p)
            self.txtHeadline.Text = u"Walk-In Cooler check"
            self.txtChecks.Text = self.txtSelKind.Text = u""
            self.txtSelName.Text = p.message
            return
        b = r.built
        p, s = b.plan, b.sel
        self.planview.set_plan(p, self.check_key)
        self.txtHeadline.Text = u"In the model: {0} · {1} doors · {2} × {3} clear".format(
            r.vm.SelectedBoxType.Label, p.door_n, format_feet_inches(p.clear_w), format_feet_inches(p.clear_d))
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
            add(_tb(t[0].upper() + t[1:], "#3C3C3C"))
        due = r.due(RD.LINE_ROLE) or r.due(RD.ZONE_ROLE)
        self.btnSync.IsEnabled = bool(due) and not self._busy
        for f in b.findings:
            self.spBuiltChecks.Children.Add(self._finding_row(f, with_fix=False))

    def _check_clicked(self, key):
        self.check_key = key
        self.render_check()
        it = self.reading.built.plan.item(key) if (self.reading is not None and key) else None
        ids = it.extra.get("ids") if it is not None else None
        if ids:
            def go():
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
            lines = RD.sync(RD.read(ctx)) or [u"Pipes and clearances already match the cooler."]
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
            tabs = CS.tables(d, sel, elec, findings, vm.SelectedRefrigerant.key, nets)
            head = CS.heading(project, basis, System.DateTime.Now.ToString("yyyy-MM-dd"))
            label = u"{0} door {1}".format(d.display_doors, d.box_type)
            then(doc, ctx.get("cooler_id") if ctx is not None else None, label, tabs, head)
        self.run_in_revit(go)

    def _say(self, text):
        self.dispatch(lambda: setattr(self.vm, "StatusText", text))

    def _save_csv(self, doc, cooler_id, label, tabs, head):
        path = forms.save_file(file_ext="csv", default_name=u"Walk-In Cooler Calculations - " + label)
        if not path:
            return
        try:
            with io.open(path, "w", encoding="utf-8-sig", newline="") as f:       # the mark makes Excel read ft² and °F
                f.write(CS.to_csv(tabs, head))
        except (IOError, OSError) as ex:
            forms.alert(u"The file could not be saved. If it is open in Excel, close it and try again.\n\n{0}".format(ex))
            return
        self._say(u"Calculations saved: {0}".format(path))

    def _draw_calc(self, doc, cooler_id, label, tabs, head):
        view, redrawn = CV.draw(doc, cooler_id, label, tabs, head)
        self._say(u"{0}: {1}. Put it on a sheet like any drafting view.".format(
            u"Calculation view updated" if redrawn else u"Calculation view made", B.get_element_name(view)))
        HOST_APP.uidoc.RequestViewChange(view)

    # -- Revit side -----------------------------------------------------------------------------------
    def run_in_revit(self, fn):
        def safe():
            try:
                fn()
            except Exception:
                forms.alert(u"Walk-In Cooler:\n\n" + traceback.format_exc())
        return bool(events.execute_in_revit_context(safe))

    def dispatch(self, fn):
        try:
            self.Dispatcher.Invoke(Action(fn))
        except Exception:
            fn()

    @staticmethod
    def _doc_key(doc):
        return (doc.Title, doc.PathName) if doc is not None else None

    def route(self):
        """Open on the selected cooler (edit) or a new design (call in Revit API context)."""
        doc = B.bind(self.resources_dir)
        self.doc_key = self._doc_key(doc)
        ctx = None
        try:
            ctx = B.detect_existing_cooler_selection()
        except Exception:
            ctx = None
        vm, _notes = B.new_viewmodel(ctx)
        edit_ids, name = None, None
        if ctx is not None:
            grp = ctx.get("group")
            edit_ids = [grp.Id] if grp is not None else [ctx["door_wall"].Id]
            name = B.get_element_name(grp.GroupType) if grp is not None else u"ungrouped cooler"
        self.dispatch(lambda: self.set_vm(vm, edit_ids, name))

    def _new_clicked(self, sender, args):
        def go():
            doc = B.bind(self.resources_dir)
            self.doc_key = self._doc_key(doc)
            vm, _n = B.new_viewmodel(None)
            settings = self.vm.settings() if self.vm is not None else None
            if settings:
                vm.apply_settings(settings)
            self.dispatch(lambda: self.set_vm(vm, None, None))
        self.run_in_revit(go)

    def _set_busy(self, busy):
        self._busy = busy
        self.btnPlace.IsEnabled = not busy and not self.vm.ValidationMessage

    def _place_clicked(self, sender, args):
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
                    live = [i for i in edit_ids if doc.GetElement(i) is not None]
                    if live:
                        HOST_APP.uidoc.Selection.SetElementIds(List[ElementId](live))
                        ctx = B.detect_existing_cooler_selection()
                    if ctx is None:
                        self.dispatch(lambda: setattr(vm, "StatusText",
                                                      u"The cooler being edited is gone: placing a new one."))
                    else:
                        notes = B.describe_relocations(ctx)
                if not notes:
                    vm.keep_door_layout = None
                out = B.place(vm, ctx, notes)
                if out is None:
                    self.dispatch(lambda: setattr(vm, "StatusText", u"Cancelled."))
                    return
                result, summary = out
                gid = result.get("group_id")
                wall = B.door_wall_of(result.get("created_ids"))
                try:
                    B.store_design(json.dumps(vm.settings()), gid, wall)
                except Exception:
                    pass
                ids = [gid] if gid is not None else ([wall.Id] if wall is not None else None)
                if ids:
                    try:
                        drawn = RD.sync(RD.read(B.detect_existing_cooler_selection(ids)))
                        if drawn:
                            summary += u"\n" + u"\n".join(drawn)
                    except Exception as ex:
                        summary += u"\nPipes and clearances could not be drawn: {0}".format(ex)
                    try:
                        HOST_APP.uidoc.Selection.SetElementIds(List[ElementId](ids))
                    except Exception:
                        pass
                if result.get("unchanged"):
                    title = u"Walk-In Cooler Unchanged"
                elif result.get("is_update"):
                    title = u"Walk-In Cooler Updated"
                else:
                    title = u"Walk-In Cooler Created"
                TaskDialog.Show(title, summary)
                name = result.get("group_name")

                def done():
                    self.edit_ids, self.edit_name = ids, name
                    self.check_ids = ids
                    self.btnNew.Visibility = Visibility.Visible if ids else Visibility.Collapsed
                    vm.StatusText = u"{0}: {1}. Change settings and click Update to rebuild it.".format(title, name)
                    self.render()
                self.dispatch(done)
            finally:
                self.dispatch(lambda: self._set_busy(False))

        if not self.run_in_revit(go):
            self._set_busy(False)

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
    """Ribbon button entry: open the window (or bring it up), on the selected cooler or a new design."""
    if forms.activate_open_window(ENVVAR_KEY):
        win = script.get_envvar(ENVVAR_KEY)
        if win is not None:
            try:
                win.route()
            except Exception:
                pass
        return win
    win = CoolerWindow(resources_dir)
    script.set_envvar(ENVVAR_KEY, win)
    events.handle("doc-changed")(win.on_doc_changed)
    events.handle("view-activated", "doc-closed")(win.on_context_changed)
    if not HOST_APP.is_older_than(2023):
        events.handle("selection-changed")(win.on_selection_changed)
    win.route()
    win.show(modal=False)
    return win
