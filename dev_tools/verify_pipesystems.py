# -*- coding: utf-8 -*-
"""
Comprehensive CPython verification suite for Manage Pipe Systems v2.0.
"""

import ast
import os
import re
import sys
from types import SimpleNamespace
import xml.etree.ElementTree as ET


REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
PS_DIR = os.path.join(LIB_DIR, "pipesystems")
PB_DIR = os.path.join(
    REPO_ROOT,
    "ODI.extension",
    "ODI.tab",
    "01_MODELING.panel",
    "MEP.pulldown",
    "Manage Pipe Systems.pushbutton",
)
SCRIPT_PATH = os.path.join(PB_DIR, "script.py")

if LIB_DIR not in sys.path:
    sys.path.insert(0, LIB_DIR)


def assert_eq(actual, expected, msg=""):
    if actual != expected:
        raise AssertionError(
            "{}Expected {!r}, got {!r}".format((msg + ": ") if msg else "", expected, actual)
        )


def assert_true(cond, msg=""):
    if not cond:
        raise AssertionError(msg or "Expected condition to be True")


def assert_almost_eq(actual, expected, tol=1e-6, msg=""):
    if actual is None or abs(float(actual) - float(expected)) > tol:
        raise AssertionError(
            "{}Expected ~{!r}, got {!r}".format((msg + ": ") if msg else "", expected, actual)
        )


def _find_node(nodes, node_type, name):
    for n in nodes:
        if n.Type == node_type and n.Name == name:
            return n
        found = _find_node(n.Children, node_type, name)
        if found is not None:
            return found
    return None


def _sample_harvest():
    """Return a deterministic harvest covering a split system and an unsplit system."""
    return {
        "doc_title": u"Sample MEP.rvt",
        "doc_key": "sample_mep",
        "view_name": u"Plumbing Plan L1",
        "view_id_int": 5000,
        "source_mode": "view",
        "selected_ids_int": [],
        "elements": [
            # System 1: DCW-1 (Domestic Cold Water) - SPLIT into 2 islands
            # Island A: Pipe 101 (vol=3.0, len=10.0) <-> Fixture 102 (fu=2.5)
            {
                "id": 101,
                "name": u"Copper Type L 1\"",
                "family_name": u"Pipe Types",
                "category_name": u"Pipes",
                "category_key": "pipe",
                "is_terminal": False,
                "is_stray_noise_cat": True,
                "sys_class": u"Domestic Cold Water",
                "sys_type": u"Domestic Cold Water",
                "sys_name": u"DCW-1",
                "sys_abbr": u"DCW",
                "mep_system_id": 901,
                "sys_fu": 4.0,
                "fixture_units": 0.0,
                "length_ft": 10.0,
                "volume_cf": 3.0,
                "neighbors": [102],
                "color_rgb": None,
            },
            {
                "id": 102,
                "name": u"WC - Flush Valve",
                "family_name": u"Water Closet",
                "category_name": u"Plumbing Fixtures",
                "category_key": "fixture",
                "is_terminal": True,
                "is_stray_noise_cat": False,
                "sys_class": u"Domestic Cold Water",
                "sys_type": u"Domestic Cold Water",
                "sys_name": u"DCW-1",
                "sys_abbr": u"DCW",
                "mep_system_id": 901,
                "sys_fu": 4.0,
                "fixture_units": 2.5,
                "length_ft": 0.0,
                "volume_cf": 0.0,
                "neighbors": [101],
                "color_rgb": None,
            },
            # Island B (disconnected from Island A): Pipe 103 (vol=1.0, len=5.0) <-> Fixture 104 (fu=1.5)
            {
                "id": 103,
                "name": u"Copper Type L 3/4\"",
                "family_name": u"Pipe Types",
                "category_name": u"Pipes",
                "category_key": "pipe",
                "is_terminal": False,
                "is_stray_noise_cat": True,
                "sys_class": u"Domestic Cold Water",
                "sys_type": u"Domestic Cold Water",
                "sys_name": u"DCW-1",
                "sys_abbr": u"DCW",
                "mep_system_id": 901,
                "sys_fu": 4.0,
                "fixture_units": 0.0,
                "length_ft": 5.0,
                "volume_cf": 1.0,
                "neighbors": [104],
                "color_rgb": None,
            },
            {
                "id": 104,
                "name": u"Lavatory - Wall Hung",
                "family_name": u"Lavatory",
                "category_name": u"Plumbing Fixtures",
                "category_key": "fixture",
                "is_terminal": True,
                "is_stray_noise_cat": False,
                "sys_class": u"Domestic Cold Water",
                "sys_type": u"Domestic Cold Water",
                "sys_name": u"DCW-1",
                "sys_abbr": u"DCW",
                "mep_system_id": 901,
                "sys_fu": 4.0,
                "fixture_units": 1.5,
                "length_ft": 0.0,
                "volume_cf": 0.0,
                "neighbors": [103],
                "color_rgb": None,
            },
            # System 2: SAN-1 (Sanitary) - UNSPLIT single connected island
            # Pipe 201 (vol=2.0, len=8.0) <-> Fixture 202 (fu=3.0)
            {
                "id": 201,
                "name": u"PVC DWV 4\"",
                "family_name": u"Pipe Types",
                "category_name": u"Pipes",
                "category_key": "pipe",
                "is_terminal": False,
                "is_stray_noise_cat": True,
                "sys_class": u"Sanitary",
                "sys_type": u"Sanitary",
                "sys_name": u"SAN-1",
                "sys_abbr": u"SAN",
                "mep_system_id": 902,
                "sys_fu": 3.0,
                "fixture_units": 0.0,
                "length_ft": 8.0,
                "volume_cf": 2.0,
                "neighbors": [202],
                "color_rgb": None,
            },
            {
                "id": 202,
                "name": u"Floor Drain 3\"",
                "family_name": u"Floor Drain",
                "category_name": u"Plumbing Fixtures",
                "category_key": "fixture",
                "is_terminal": True,
                "is_stray_noise_cat": False,
                "sys_class": u"Sanitary",
                "sys_type": u"Sanitary",
                "sys_name": u"SAN-1",
                "sys_abbr": u"SAN",
                "mep_system_id": 902,
                "sys_fu": 3.0,
                "fixture_units": 3.0,
                "length_ft": 0.0,
                "volume_cf": 0.0,
                "neighbors": [201],
                "color_rgb": None,
            },
        ],
    }


def _many_systems_harvest(count):
    """Build a deterministic harvest with `count` distinct single-element systems."""
    elements = []
    for idx in range(count):
        eid = 1000 + idx
        elements.append(
            {
                "id": eid,
                "name": u"Fixture {}".format(idx),
                "family_name": u"Test Fixture",
                "category_name": u"Plumbing Fixtures",
                "category_key": "fixture",
                "is_terminal": True,
                "is_stray_noise_cat": False,
                "sys_class": u"Domestic Cold Water",
                "sys_type": u"Domestic Cold Water",
                "sys_name": u"SYS-{:02d}".format(idx),
                "sys_abbr": u"DCW",
                "mep_system_id": 2000 + idx,
                "sys_fu": 1.0,
                "fixture_units": 1.0,
                "length_ft": 0.0,
                "volume_cf": 0.0,
                "neighbors": [],
                "color_rgb": None,
            }
        )
    return {
        "doc_title": u"Palette Overflow.rvt",
        "doc_key": "palette_overflow",
        "view_name": u"Level 1",
        "view_id_int": 6000,
        "source_mode": "view",
        "selected_ids_int": [],
        "elements": elements,
    }


def test_revit_io_resilience(revit_io):
    """Verify highlight_and_dim_selection and select_elements resilience with mocked Revit API."""
    class _MockElementId(object):
        InvalidElementId = None

        def __init__(self, val):
            self.IntegerValue = int(val)
            self.Value = int(val)

        def __eq__(self, other):
            return isinstance(other, _MockElementId) and self.IntegerValue == other.IntegerValue

        def __ne__(self, other):
            return not self.__eq__(other)

        def __hash__(self):
            return hash(self.IntegerValue)

        def __repr__(self):
            return "_MockElementId({})".format(self.IntegerValue)

    _MockElementId.InvalidElementId = _MockElementId(-1)

    class _MockColor(object):
        def __init__(self, r, g, b):
            self.Red = int(r)
            self.Green = int(g)
            self.Blue = int(b)
            self.IsValid = True

    class _MockOverrideGraphicSettings(object):
        def __init__(self):
            self.calls = []

        def SetSurfaceForegroundPatternId(self, pid):
            self.calls.append(("SetSurfaceForegroundPatternId", pid))

        def SetSurfaceForegroundPatternColor(self, color):
            self.calls.append(("SetSurfaceForegroundPatternColor", color))

        def SetCutForegroundPatternId(self, pid):
            self.calls.append(("SetCutForegroundPatternId", pid))

        def SetCutForegroundPatternColor(self, color):
            self.calls.append(("SetCutForegroundPatternColor", color))

        def SetSurfaceTransparency(self, val):
            self.calls.append(("SetSurfaceTransparency", val))

        def SetHalftone(self, flag):
            self.calls.append(("SetHalftone", flag))

        def SetProjectionLineColor(self, color):
            self.calls.append(("SetProjectionLineColor", color))

        def SetProjectionLineWeight(self, weight):
            self.calls.append(("SetProjectionLineWeight", weight))

    class _MockCategory(object):
        def __init__(self, name):
            self.Name = name

    class _MockElement(object):
        def __init__(self, eid_int, category):
            self.Id = _MockElementId(eid_int)
            self.Category = category

    class _MockActiveView(object):
        def __init__(self, vid_int=100, overrides_allowed=True, fail_ids=None):
            self.Id = _MockElementId(vid_int)
            self._overrides_allowed = overrides_allowed
            self._fail_ids = set(fail_ids or [])
            self.override_calls = []
            self.override_ogs = {}

        def AreGraphicsOverridesAllowed(self):
            return self._overrides_allowed

        def SetElementOverrides(self, eid, ogs):
            eid_int = eid.IntegerValue if hasattr(eid, "IntegerValue") else int(eid)
            self.override_calls.append(eid_int)
            self.override_ogs[eid_int] = ogs
            if eid_int in self._fail_ids:
                raise RuntimeError("Element cannot be overridden")

    class _MockDoc(object):
        def __init__(self, active_view, elements):
            self.ActiveView = active_view
            self.elements = list(elements)
            self.tx_log = []

    class _MockCollector(object):
        def __init__(self, doc, view_id=None):
            self._doc = doc
            self._view_id = view_id

        def WhereElementIsNotElementType(self):
            return self

        def __iter__(self):
            return iter(self._doc.elements)

    class _MockTransaction(object):
        def __init__(self, doc, name):
            self._doc = doc
            self._name = name
            self._started = False

        def Start(self):
            self._started = True
            self._doc.tx_log.append(("Start", self._name))

        def HasStarted(self):
            return self._started

        def Commit(self):
            self._started = False
            self._doc.tx_log.append(("Commit", self._name))

        def RollBack(self):
            self._started = False
            self._doc.tx_log.append(("RollBack", self._name))

    class _MockSelection(object):
        def __init__(self, fail_message=None):
            self.selected_ids = None
            self._fail_message = fail_message

        def SetElementIds(self, elem_list):
            if self._fail_message:
                raise RuntimeError(self._fail_message)
            self.selected_ids = list(elem_list)

    class _MockUIDoc(object):
        def __init__(self, active_view=None, selection=None, show_fail_message=None):
            self.ActiveView = active_view
            self.Selection = selection or _MockSelection()
            self._show_fail_message = show_fail_message
            self.shown_ids = None
            self.refresh_count = 0

        def ShowElements(self, elem_list):
            self.shown_ids = list(elem_list)
            if self._show_fail_message:
                raise RuntimeError(self._show_fail_message)

        def RefreshActiveView(self):
            self.refresh_count += 1

    orig_refresh_views = revit_io._refresh_views
    refresh_calls = []

    def _spy_refresh_views(uidoc, update_all=False):
        refresh_calls.append(update_all)
        return orig_refresh_views(uidoc, update_all=update_all)

    saved_attrs = {
        "Transaction": revit_io.Transaction,
        "OverrideGraphicSettings": revit_io.OverrideGraphicSettings,
        "Color": revit_io.Color,
        "ElementId": revit_io.ElementId,
        "FilteredElementCollector": revit_io.FilteredElementCollector,
        "get_solid_pattern_id": revit_io.get_solid_pattern_id,
        "_refresh_views": revit_io._refresh_views,
    }

    try:
        revit_io.Transaction = _MockTransaction
        revit_io.OverrideGraphicSettings = _MockOverrideGraphicSettings
        revit_io.Color = _MockColor
        revit_io.ElementId = _MockElementId
        revit_io.FilteredElementCollector = _MockCollector
        revit_io.get_solid_pattern_id = lambda _doc: _MockElementId(999)
        revit_io._refresh_views = _spy_refresh_views

        # 1. highlight_and_dim_selection resilience
        valid_cat = _MockCategory("Pipes")
        elements = [
            _MockElement(10, valid_cat),  # focus element
            _MockElement(20, valid_cat),  # normal background element
            _MockElement(30, None),       # internal element (Category=None)
            _MockElement(40, valid_cat),  # failing background element
        ]
        active_view = _MockActiveView(vid_int=100, overrides_allowed=True, fail_ids=[40])
        doc = _MockDoc(active_view, elements)
        uidoc = _MockUIDoc(active_view=active_view)

        overridden_ids = revit_io.highlight_and_dim_selection(
            doc, uidoc, [10], [], {10: (255, 0, 0), 20: (0, 255, 0)}
        )
        assert_eq(
            [op for op, _ in doc.tx_log],
            ["Start", "Commit"],
            "highlight_and_dim_selection must Start and Commit Transaction cleanly",
        )
        assert_true(
            30 not in active_view.override_calls,
            "SetElementOverrides must never be called for Category=None element (id=30)",
        )
        assert_true(
            40 in active_view.override_calls,
            "SetElementOverrides should attempt failing element (id=40) and ignore error",
        )
        assert_true(10 in overridden_ids, "Focus element id=10 should be in returned overridden IDs")
        assert_true(20 in overridden_ids, "Background element id=20 should be in returned overridden IDs")
        assert_true(30 not in overridden_ids, "Category=None element id=30 must not be in returned IDs")
        assert_true(40 not in overridden_ids, "Failing element id=40 must not be in returned IDs")
        assert_true(
            ("SetSurfaceTransparency", 90) in active_view.override_ogs[20].calls,
            "highlight_and_dim_selection must default background transparency to 90",
        )
        assert_true(
            ("SetSurfaceTransparency", 0) in active_view.override_ogs[10].calls,
            "highlight_and_dim_selection must set focus element transparency to 0",
        )
        default_dim_ogs = revit_io._build_color_ogs(None, None, transparent_dim=True)
        assert_true(
            ("SetSurfaceTransparency", 90) in default_dim_ogs.calls,
            "_build_color_ogs must default transparency to 90",
        )
        dim_view = _MockActiveView(vid_int=102, overrides_allowed=True)
        dim_doc = _MockDoc(dim_view, elements)
        dim_uidoc = _MockUIDoc(active_view=dim_view)
        dimmed_only = revit_io.apply_dim_background(dim_doc, dim_uidoc, [10], {})
        assert_true(20 in dimmed_only, "apply_dim_background should dim background element id=20")
        assert_true(
            ("SetSurfaceTransparency", 90) in dim_view.override_ogs[20].calls,
            "apply_dim_background must default transparency to 90",
        )

        # Disallowed view overrides must return [] without starting a Transaction
        disallowed_view = _MockActiveView(vid_int=101, overrides_allowed=False)
        disallowed_doc = _MockDoc(disallowed_view, elements)
        disallowed_uidoc = _MockUIDoc(active_view=disallowed_view)
        assert_eq(
            revit_io.highlight_and_dim_selection(disallowed_doc, disallowed_uidoc, [10], [], {}),
            [],
            "AreGraphicsOverridesAllowed()==False must return []",
        )
        assert_eq(
            disallowed_doc.tx_log,
            [],
            "AreGraphicsOverridesAllowed()==False must not start a Transaction",
        )

        # 2. select_elements resilience
        refresh_calls[:] = []
        uidoc_ok = _MockUIDoc()
        err_ok = revit_io.select_elements(uidoc_ok, [10, 20], auto_zoom=True)
        assert_eq(err_ok, None, "Normal select_elements with auto_zoom=True must return None")
        assert_eq(
            uidoc_ok.Selection.selected_ids,
            [_MockElementId(10), _MockElementId(20)],
            "Normal select_elements must set selection",
        )
        assert_eq(
            uidoc_ok.shown_ids,
            [_MockElementId(10), _MockElementId(20)],
            "Normal select_elements must call ShowElements",
        )
        assert_eq(len(refresh_calls), 1, "Normal select_elements must call _refresh_views")
        assert_eq(uidoc_ok.refresh_count, 1, "Normal select_elements must refresh active view")

        uidoc_zoom_fail = _MockUIDoc(show_fail_message="Zoom failed")
        err_zoom = revit_io.select_elements(uidoc_zoom_fail, [10, 20], auto_zoom=True)
        assert_eq(
            uidoc_zoom_fail.Selection.selected_ids,
            [_MockElementId(10), _MockElementId(20)],
            "SetElementIds must still run when ShowElements raises",
        )
        assert_true(
            bool(err_zoom) and "Zoom failed" in err_zoom,
            "select_elements must return error string containing 'Zoom failed', got {!r}".format(err_zoom),
        )

        uidoc_sel_fail = _MockUIDoc(selection=_MockSelection(fail_message="Select failed"))
        err_sel = revit_io.select_elements(uidoc_sel_fail, [10, 20], auto_zoom=True)
        assert_eq(
            uidoc_sel_fail.shown_ids,
            [_MockElementId(10), _MockElementId(20)],
            "ShowElements must still run when SetElementIds raises and auto_zoom=True",
        )
        assert_true(
            bool(err_sel) and "Select failed" in err_sel,
            "select_elements must return error string containing 'Select failed', got {!r}".format(err_sel),
        )
    finally:
        for attr_name, orig_val in saved_attrs.items():
            setattr(revit_io, attr_name, orig_val)


def test_run_in_revit_routing(panel_mod, panel_inst):
    """Verify _run_in_revit routes via ExternalEvent even when has_api_context=True, with headless fallback."""
    orig_host_app = panel_mod.HOST_APP
    orig_events = panel_mod.events
    try:
        scheduled = []
        called = []

        def _worker():
            called.append("ran")

        def _execute_in_revit_context(fn):
            scheduled.append(fn)
            return True

        panel_mod.HOST_APP = SimpleNamespace(has_api_context=True)
        panel_mod.events = SimpleNamespace(execute_in_revit_context=_execute_in_revit_context)

        res = panel_inst._run_in_revit(_worker)
        assert_eq(res, True, "_run_in_revit must return True when scheduled via ExternalEvent")
        assert_eq(called, [], "_run_in_revit must not execute worker synchronously when ExternalEvent is available")
        assert_eq(len(scheduled), 1, "_run_in_revit must schedule worker once via execute_in_revit_context")
        assert_true(scheduled[0] is _worker, "_run_in_revit must pass original worker to execute_in_revit_context")

        panel_mod.events = None
        called_fallback = []

        def _worker2():
            called_fallback.append("ran")

        res_fallback = panel_inst._run_in_revit(_worker2)
        assert_eq(res_fallback, True, "_run_in_revit fallback must return True")
        assert_eq(called_fallback, ["ran"], "_run_in_revit must execute worker2 synchronously when events is None")

        panel_mod.HOST_APP = None
        called_headless = []

        def _worker3():
            called_headless.append("ran")

        res_headless = panel_inst._run_in_revit(_worker3)
        assert_eq(res_headless, True, "_run_in_revit headless fallback must return True")
        assert_eq(called_headless, ["ran"], "_run_in_revit must execute worker3 synchronously when HOST_APP and events are None")
    finally:
        panel_mod.HOST_APP = orig_host_app
        panel_mod.events = orig_events


def test_commit_dim_transparency(panel_mod):
    """Verify _commit_dim_transparency guards, Revit call arguments, and duplicate-call suppression."""
    ctrl = panel_mod.ManagePipeSystemsPanel(attach_revit=False)
    ctrl.vm.load_harvest(_sample_harvest(), preserve_checks=False)
    ctrl.vm.set_selected_tree_node(ctrl.vm.TreeNodes[0])
    expected_focus_ids = ctrl.vm.get_target_element_ids()
    assert_true(len(expected_focus_ids) > 0, "Expected non-empty focus elements for _commit_dim_transparency test")

    orig_host_app = panel_mod.HOST_APP
    orig_events = panel_mod.events
    orig_highlight = panel_mod.revit_io.highlight_and_dim_selection
    calls = []

    def _spy_highlight(
        doc, uidoc, focus_ids, prev_dimmed_ids, rgb_map, dim_background=True, transparency=90
    ):
        calls.append(
            {
                "doc": doc,
                "uidoc": uidoc,
                "focus_ids": list(focus_ids),
                "prev_dimmed_ids": list(prev_dimmed_ids),
                "rgb_map": dict(rgb_map),
                "dim_background": dim_background,
                "transparency": transparency,
            }
        )
        return [999]

    try:
        mock_doc = object()
        mock_uidoc = object()
        panel_mod.HOST_APP = SimpleNamespace(doc=mock_doc, uidoc=mock_uidoc)
        panel_mod.events = None
        panel_mod.revit_io.highlight_and_dim_selection = _spy_highlight

        # 1. DimBackgroundEnabled=False must not invoke highlight_and_dim_selection
        ctrl.vm.DimBackgroundEnabled = False
        ctrl._commit_dim_transparency()
        assert_eq(len(calls), 0, "_commit_dim_transparency must skip Revit call when DimBackgroundEnabled=False")

        # 2. DimBackgroundEnabled=True with focus elements invokes highlight_and_dim_selection
        ctrl.vm.DimBackgroundEnabled = True
        ctrl._commit_dim_transparency()
        assert_eq(len(calls), 1, "_commit_dim_transparency must call highlight_and_dim_selection once")
        assert_true(calls[0]["doc"] is mock_doc)
        assert_true(calls[0]["uidoc"] is mock_uidoc)
        assert_eq(calls[0]["focus_ids"], expected_focus_ids)
        assert_eq(calls[0]["dim_background"], True)
        assert_eq(calls[0]["transparency"], 90)
        assert_eq(ctrl._last_applied_dim_transparency, 90)
        assert_eq(ctrl.vm.dimmed_ids, [999])

        # 3. Calling again with unchanged DimTransparency skips duplicate Revit call
        ctrl._commit_dim_transparency()
        assert_eq(len(calls), 1, "_commit_dim_transparency must skip duplicate call when transparency is unchanged")

        # 4. Changing DimTransparency triggers a new highlight_and_dim_selection call
        ctrl.vm.DimTransparency = 30
        ctrl._commit_dim_transparency()
        assert_eq(len(calls), 2, "_commit_dim_transparency must re-run when DimTransparency changes")
        assert_eq(calls[1]["dim_background"], True)
        assert_eq(calls[1]["transparency"], 30)
        assert_eq(ctrl._last_applied_dim_transparency, 30)
    finally:
        panel_mod.HOST_APP = orig_host_app
        panel_mod.events = orig_events
        panel_mod.revit_io.highlight_and_dim_selection = orig_highlight


def main():
    print("=== STARTING MANAGE PIPE SYSTEMS v2.0 VERIFICATION ===")

    # ------------------------------------------------------------------
    # 1. XML Parsing & Layout Consistency
    # ------------------------------------------------------------------
    ui_path = os.path.join(PS_DIR, "ui.xaml")
    qm_ui_path = os.path.join(LIB_DIR, "quantifymeasure", "ui.xaml")
    assert_true(os.path.exists(ui_path), "Missing XAML file: {}".format(ui_path))
    assert_true(os.path.exists(qm_ui_path), "Missing XAML file: {}".format(qm_ui_path))
    ET.parse(ui_path)
    ET.parse(qm_ui_path)
    for xaml_path in (ui_path, qm_ui_path):
        with open(xaml_path, "r", encoding="utf-8") as xf:
            xaml_text = xf.read()
        for token in ('Width="1140"', 'Height="680"', "RightAlignedCellTextStyle", 'Text="Search..."'):
            assert_true(
                token in xaml_text,
                "Expected '{}' in {}".format(token, os.path.relpath(xaml_path, REPO_ROOT)),
            )
    print("[XML OK] ui.xaml and quantifymeasure/ui.xaml layout consistency verified")

    # ------------------------------------------------------------------
    # 2. AST + IronPython 2.7 Safety Check
    # ------------------------------------------------------------------
    py_files = [
        os.path.join(LIB_DIR, "odi_theme.py"),
        os.path.join(PS_DIR, "__init__.py"),
        os.path.join(PS_DIR, "revit_io.py"),
        os.path.join(PS_DIR, "data_model.py"),
        os.path.join(PS_DIR, "panel.py"),
        SCRIPT_PATH,
    ]
    joined_str_cls = getattr(ast, "JoinedStr", None)
    ann_assign_cls = getattr(ast, "AnnAssign", None)
    async_func_cls = getattr(ast, "AsyncFunctionDef", None)

    panel_ast = None
    for p in py_files:
        assert_true(os.path.exists(p), "Missing Python file: {}".format(p))
        with open(p, "r", encoding="utf-8") as f:
            src = f.read()
        tree = ast.parse(src, filename=p)
        if p.endswith("panel.py"):
            panel_ast = tree
        for node in ast.walk(tree):
            if joined_str_cls is not None and isinstance(node, joined_str_cls):
                raise AssertionError(
                    "IronPython 2.7 violation (f-string JoinedStr) in {} line {}".format(p, node.lineno)
                )
            if ann_assign_cls is not None and isinstance(node, ann_assign_cls):
                raise AssertionError(
                    "IronPython 2.7 violation (AnnAssign) in {} line {}".format(p, node.lineno)
                )
            if isinstance(node, ast.FunctionDef) or (
                async_func_cls is not None and isinstance(node, async_func_cls)
            ):
                if getattr(node, "returns", None) is not None:
                    raise AssertionError(
                        "IronPython 2.7 violation (return annotation) in {} line {}".format(p, node.lineno)
                    )
                all_args = list(node.args.args) + list(getattr(node.args, "kwonlyargs", []))
                if getattr(node.args, "vararg", None) is not None:
                    all_args.append(node.args.vararg)
                if getattr(node.args, "kwarg", None) is not None:
                    all_args.append(node.args.kwarg)
                for a in all_args:
                    if getattr(a, "annotation", None) is not None:
                        raise AssertionError(
                            "IronPython 2.7 violation (arg annotation) in {} line {}".format(p, node.lineno)
                        )
        print("[AST + IPY27 OK] {}".format(os.path.relpath(p, REPO_ROOT)))

    # ------------------------------------------------------------------
    # 3. Obsolete Pushbutton Cleanup Check
    # ------------------------------------------------------------------
    assert_true(
        not os.path.exists(os.path.join(PB_DIR, "ui.xaml")),
        "Obsolete ui.xaml must be absent from Manage Pipe Systems.pushbutton/",
    )
    for required_pb in ("script.py", "bundle.yaml", "CHANGELOG.md"):
        fpath = os.path.join(PB_DIR, required_pb)
        assert_true(
            os.path.exists(fpath),
            "Required pushbutton file missing: {}".format(fpath),
        )
    print("[OBSOLETE CLEANUP OK] Pushbutton ui.xaml absent; script.py, bundle.yaml, CHANGELOG.md present")

    # ------------------------------------------------------------------
    # 4. Control Name Parity Check
    # ------------------------------------------------------------------
    panel_path = os.path.join(PS_DIR, "panel.py")
    with open(ui_path, "r", encoding="utf-8") as f:
        ui_content = f.read()
    with open(panel_path, "r", encoding="utf-8") as f:
        panel_content = f.read()

    ui_names = set(re.findall(r'(?:Name|x:Name)=["\']([a-zA-Z0-9_]+)["\']', ui_content))
    panel_wired = set(
        re.findall(
            r'self\.((?:Btn|Chk|Cmb|Rb|Sld|Txt|SystemsTree|ItemsGrid|RootBorder)[a-zA-Z0-9_]*)',
            panel_content,
        )
    )
    assert_true(len(panel_wired) > 0, "Expected wired controls in panel.py")
    for ctrl in sorted(panel_wired):
        assert_true(ctrl in ui_names, "Control '{}' wired in panel.py missing in ui.xaml".format(ctrl))
    assert_true("Sld_DimTransparency" in panel_wired, "Sld_DimTransparency must be wired in panel.py")
    assert_true("Sld_DimTransparency" in ui_names, "Sld_DimTransparency missing in ui.xaml")
    assert_true("Txt_DimTransparency" in ui_names, "Txt_DimTransparency missing in ui.xaml")
    print("[CONTROLS OK] ui.xaml ({} wired) parity verified".format(len(panel_wired)))

    # ------------------------------------------------------------------
    # 5. Color Hygiene Check
    # ------------------------------------------------------------------
    assert_true("</Window.Resources>" in ui_content, "ui.xaml missing </Window.Resources>")
    after_res = ui_content.split("</Window.Resources>", 1)[1]
    hex_in_xaml = re.findall(r'#[0-9a-fA-F]{3,8}', after_res)
    white_in_xaml = re.findall(r'Foreground=["\']White["\']', after_res)
    assert_true(
        not hex_in_xaml,
        "Hex colors found in ui.xaml after </Window.Resources>: {}".format(hex_in_xaml),
    )
    assert_true(
        not white_in_xaml,
        "Hardcoded Foreground=\"White\" found in ui.xaml after </Window.Resources>",
    )

    dm_path = os.path.join(PS_DIR, "data_model.py")
    with open(dm_path, "r", encoding="utf-8") as f:
        dm_content = f.read()
    hex_in_dm = re.findall(r'#[0-9a-fA-F]{3,8}', dm_content)
    assert_true(not hex_in_dm, "Hex colors found in data_model.py: {}".format(hex_in_dm))
    for forbidden_color in ("Colors.White", "Colors.Black", "Colors.Red", "Colors.Gray"):
        assert_true(
            forbidden_color not in dm_content,
            "Hardcoded {} found in data_model.py".format(forbidden_color),
        )
    print("[COLOR HYGIENE OK] Zero hex/White/Black/Red/Gray violations in XAML and data_model.py")

    # ------------------------------------------------------------------
    # 6. WPFWindow Non-Shadowing Regression Check
    # ------------------------------------------------------------------
    from pipesystems import data_model, panel, revit_io

    forbidden_hooks = ("_subscribe_theme_changed", "_unsubscribe_theme_changed")
    for cls_node in ast.walk(panel_ast):
        if isinstance(cls_node, ast.ClassDef) and cls_node.name == "ManagePipeSystemsPanel":
            method_names = set(
                n.name for n in cls_node.body if isinstance(n, ast.FunctionDef)
            )
            for forbidden in forbidden_hooks:
                assert_true(
                    forbidden not in method_names,
                    "ManagePipeSystemsPanel AST must not define {}".format(forbidden),
                )

    for forbidden in forbidden_hooks:
        assert_true(
            (forbidden not in panel.ManagePipeSystemsPanel.__dict__)
            and (not hasattr(panel.ManagePipeSystemsPanel, forbidden)),
            "ManagePipeSystemsPanel must not define {} (shadows pyrevit.forms.WPFWindow hook)".format(
                forbidden
            ),
        )

    ctrl_close = panel.ManagePipeSystemsPanel(attach_revit=False)
    ctrl_close._theme_handler = lambda _s, _a: None
    ctrl_close.on_window_closed(None, None)
    assert_true(ctrl_close._closing, "on_window_closed should set _closing=True")
    assert_eq(ctrl_close._theme_handler, None, "on_window_closed should clear _theme_handler")
    print("[NON-SHADOWING OK] ManagePipeSystemsPanel does not shadow WPFWindow hooks; safe close verified")

    # ------------------------------------------------------------------
    # 7. Deep Unit Tests
    # ------------------------------------------------------------------

    # 7a. find_connected_islands BFS
    # Multi-island split system + stray single-fitting noise + 1-element terminal fixture
    bfs_elements = {
        # Island 1 (small volume 1.0): 10 <-> 11
        10: {"neighbors": [11], "is_stray_noise_cat": True, "volume_cf": 1.0},
        11: {"neighbors": [10], "is_stray_noise_cat": False, "volume_cf": 0.0},
        # Island 2 (large volume 5.0): 20 <-> 21 <-> 22
        20: {"neighbors": [21], "is_stray_noise_cat": True, "volume_cf": 2.0},
        21: {"neighbors": [20, 22], "is_stray_noise_cat": True, "volume_cf": 3.0},
        22: {"neighbors": [21], "is_stray_noise_cat": False, "volume_cf": 0.0},
        # Stray single fitting noise (must be filtered out)
        30: {"neighbors": [], "is_stray_noise_cat": True, "volume_cf": 0.1},
        # 1-element terminal fixture (must be preserved)
        40: {"neighbors": [], "is_stray_noise_cat": False, "volume_cf": 0.0},
    }
    islands_multi = data_model.find_connected_islands(bfs_elements)
    assert_eq(
        islands_multi,
        [[20, 21, 22], [10, 11], [40]],
        "Multi-island BFS sorted largest-first, stray noise filtered, 1-elem terminal preserved",
    )

    # Single connected system
    bfs_single = {
        1: {"neighbors": [2], "is_stray_noise_cat": True, "volume_cf": 2.0},
        2: {"neighbors": [1, 3], "is_stray_noise_cat": True, "volume_cf": 1.0},
        3: {"neighbors": [2], "is_stray_noise_cat": False, "volume_cf": 0.0},
    }
    assert_eq(
        data_model.find_connected_islands(bfs_single),
        [[1, 2, 3]],
        "Single connected system BFS",
    )

    # Stray single-fitting noise only -> empty
    bfs_stray_only = {
        99: {"neighbors": [], "is_stray_noise_cat": True, "volume_cf": 0.05},
    }
    assert_eq(
        data_model.find_connected_islands(bfs_stray_only),
        [],
        "Stray single-fitting noise must be filtered out",
    )

    # 1-element terminal fixture preservation
    bfs_term_only = {
        77: {"neighbors": [], "is_stray_noise_cat": False, "volume_cf": 0.0},
    }
    assert_eq(
        data_model.find_connected_islands(bfs_term_only),
        [[77]],
        "1-element terminal fixture must be preserved",
    )
    print("[BFS OK] Multi-island, single system, stray noise, and terminal fixture verified")

    # 7b. ManagePipeSystemsViewModel
    vm = data_model.ManagePipeSystemsViewModel()
    assert_eq(vm.DimBackgroundEnabled, True, "Default DimBackgroundEnabled is True")
    assert_eq(vm.AutoZoomEnabled, True, "Default AutoZoomEnabled is True")
    vm.load_harvest(_sample_harvest(), preserve_checks=False)

    # Tree hierarchy: Classification -> Type -> System -> Network/Element
    assert_eq(len(vm.TreeNodes), 2, "2 top-level ClassificationNodes")
    dcw_cls = _find_node(vm.TreeNodes, u"Classification", u"Domestic Cold Water")
    san_cls = _find_node(vm.TreeNodes, u"Classification", u"Sanitary")
    assert_true(isinstance(dcw_cls, data_model.ClassificationNode), "DCW ClassificationNode")
    assert_true(isinstance(san_cls, data_model.ClassificationNode), "SAN ClassificationNode")

    dcw_type = dcw_cls.Children[0]
    assert_true(isinstance(dcw_type, data_model.TypeNode), "DCW TypeNode")
    dcw_sys = dcw_type.Children[0]
    assert_true(isinstance(dcw_sys, data_model.SystemNode), "DCW-1 SystemNode")
    assert_eq(dcw_sys.Name, u"DCW-1")

    san_type = san_cls.Children[0]
    san_sys = san_type.Children[0]
    assert_true(isinstance(san_sys, data_model.SystemNode), "SAN-1 SystemNode")
    assert_eq(san_sys.Name, u"SAN-1")

    # Split detection & stat aggregation
    assert_true(dcw_sys.IsSplit, "DCW-1 must be detected as split")
    assert_eq(dcw_sys.StatusCode, u"SPLIT", "DCW-1 StatusCode must be SPLIT")
    assert_eq(dcw_sys.Count, u"2 Networks")
    assert_eq(dcw_sys.Length, u"15.00")
    assert_eq(dcw_sys.Volume, u"4.00")
    assert_eq(dcw_sys.FixtureUnits, u"4.0 (Split)")
    assert_eq(len(dcw_sys.Children), 2, "Split SystemNode has 2 NetworkNodes")
    assert_true(all(isinstance(c, data_model.NetworkNode) for c in dcw_sys.Children))
    assert_eq(dcw_sys.Children[0].Name, u"Network 1 (Island)")
    assert_eq(dcw_sys.Children[1].Name, u"Network 2 (Island)")
    assert_true(isinstance(dcw_sys.Children[0].Children[0], data_model.ElementNode))

    assert_true(not san_sys.IsSplit, "SAN-1 must not be split")
    assert_eq(san_sys.StatusCode, u"OK", "SAN-1 StatusCode must be OK")
    assert_eq(san_sys.Count, u"1 Network")
    assert_eq(san_sys.Length, u"8.00")
    assert_eq(san_sys.Volume, u"2.00")
    assert_eq(san_sys.FixtureUnits, u"3.0")
    assert_eq(len(san_sys.Children), 1, "Unsplit SystemNode has terminal ElementNode directly")
    assert_true(isinstance(san_sys.Children[0], data_model.ElementNode))

    assert_eq(dcw_cls.StatusCode, u"SPLIT")
    assert_eq(dcw_cls.Length, u"15.00")
    assert_eq(dcw_cls.Volume, u"4.00")
    assert_eq(dcw_cls.FixtureUnits, u"4.0")
    assert_eq(dcw_cls.Count, u"1 Types")

    # ShowSplitOnly filtering
    vm.ShowSplitOnly = True
    assert_eq([n.Name for n in vm.TreeNodes], [u"Domestic Cold Water"], "ShowSplitOnly hides SAN-1")
    vm.ShowSplitOnly = False
    assert_eq(len(vm.TreeNodes), 2, "Disabling ShowSplitOnly restores all systems")

    # Real-time SearchText filtering & clearing
    vm.SearchText = u"Floor Drain"
    assert_eq([n.Name for n in vm.TreeNodes], [u"Sanitary"], "SearchText='Floor Drain' filters to Sanitary")
    vm.SearchText = u""
    assert_eq(len(vm.TreeNodes), 2, "Clearing SearchText restores full tree")

    # Recursive CheckBox cascading & CheckAllButtonText toggling
    assert_eq(vm.CheckAllButtonText, u"Check All")
    dcw_cls = _find_node(vm.TreeNodes, u"Classification", u"Domestic Cold Water")
    san_cls = _find_node(vm.TreeNodes, u"Classification", u"Sanitary")
    dcw_sys = dcw_cls.Children[0].Children[0]
    san_sys = san_cls.Children[0].Children[0]

    dcw_cls.IsChecked = True
    assert_true(dcw_sys.IsChecked, "SystemNode cascades IsChecked=True")
    for net in dcw_sys.Children:
        assert_true(net.IsChecked, "NetworkNode cascades IsChecked=True")
        for el in net.Children:
            assert_true(el.IsChecked, "ElementNode cascades IsChecked=True")
    dcw_cls.IsChecked = False
    assert_true(not dcw_sys.IsChecked, "SystemNode cascades IsChecked=False")
    for net in dcw_sys.Children:
        assert_true(not net.IsChecked, "NetworkNode cascades IsChecked=False")

    vm.toggle_check_all()
    assert_eq(vm.CheckAllButtonText, u"Uncheck All")
    assert_true(all(n.IsChecked for n in vm.TreeNodes), "toggle_check_all checks all top nodes")
    vm.toggle_check_all()
    assert_eq(vm.CheckAllButtonText, u"Check All")
    assert_true(all(not n.IsChecked for n in vm.TreeNodes), "toggle_check_all unchecks all top nodes")

    # get_checked_systems(): split SystemNode yields checked NetworkNodes; unsplit yields SystemNode
    dcw_sys.Children[0].IsChecked = True  # Network 1 (Island) of split DCW-1
    san_sys.IsChecked = True              # Unsplit SAN-1
    checked_targets = vm.get_checked_systems()
    assert_eq(len(checked_targets), 2)
    assert_true(isinstance(checked_targets[0], data_model.NetworkNode))
    assert_eq(checked_targets[0].Name, u"Network 1 (Island)")
    assert_true(isinstance(checked_targets[1], data_model.SystemNode))
    assert_eq(checked_targets[1].Name, u"SAN-1")

    # build_write_param_map(): NetworkNode -> "{SystemName} : {Name}", SystemNode -> "{Name}"
    param_map = vm.build_write_param_map()
    assert_eq(param_map.get(101), u"DCW-1 : Network 1 (Island)")
    assert_eq(param_map.get(102), u"DCW-1 : Network 1 (Island)")
    assert_true(103 not in param_map, "Unchecked Network 2 must not appear in write param map")
    assert_eq(param_map.get(201), u"SAN-1")
    assert_eq(param_map.get(202), u"SAN-1")

    # build_color_assignments(): multi-system cycling & single target selected color
    rgb_multi = vm.build_color_assignments(start_color_index=0)
    c0 = vm.ColorOptions[0].RgbTuple
    c1 = vm.ColorOptions[1].RgbTuple
    assert_eq(rgb_multi.get(101), c0)
    assert_eq(rgb_multi.get(102), c0)
    assert_eq(rgb_multi.get(201), c1)
    assert_eq(rgb_multi.get(202), c1)

    # Single target uses selected color
    dcw_sys.Children[0].IsChecked = False
    vm.SelectedColorOption = vm.ColorOptions[2]  # Blue
    rgb_single = vm.build_color_assignments()
    c2 = vm.ColorOptions[2].RgbTuple
    assert_eq(rgb_single.get(201), c2)
    assert_eq(rgb_single.get(202), c2)

    # Golden-ratio overflow when > 27 targets
    vm_many = data_model.ManagePipeSystemsViewModel()
    vm_many.load_harvest(_many_systems_harvest(30), preserve_checks=False)
    vm_many.toggle_check_all()
    rgb_overflow = vm_many.build_color_assignments(start_color_index=0)
    assert_eq(len(rgb_overflow), 30, "All 30 systems must receive colors")
    assert_eq(rgb_overflow[1000], vm_many.ColorOptions[0].RgbTuple)
    assert_eq(rgb_overflow[1026], vm_many.ColorOptions[26].RgbTuple)
    assert_eq(rgb_overflow[1027], data_model.generate_distinct_rgb(27))
    assert_eq(rgb_overflow[1028], data_model.generate_distinct_rgb(28))
    assert_eq(rgb_overflow[1029], data_model.generate_distinct_rgb(29))
    assert_eq(len(set(rgb_overflow.values())), 30, "All 30 assigned RGB tuples must be distinct")

    # CanRename: True iff SystemNode selected and NewSystemName.strip() non-empty
    vm.set_selected_tree_node(None)
    assert_true(not vm.CanRename, "CanRename False when nothing selected")
    assert_eq(vm.HeaderAbbreviationSub, u"System load", "HeaderAbbreviationSub empty fallback")
    assert_eq(vm.HeaderVolumeSub, u"Pipe internal volume", "HeaderVolumeSub label")
    vm._header_abbreviation = u"CW"
    assert_eq(vm.HeaderAbbreviationSub, u"Abbr: CW", "HeaderAbbreviationSub when CW is set")
    vm.set_selected_tree_node(dcw_cls)
    vm.NewSystemName = u"New Name"
    assert_true(not vm.CanRename, "CanRename False when non-SystemNode selected")
    vm.set_selected_tree_node(san_sys)
    assert_eq(vm.NewSystemName, u"SAN-1")
    assert_true(vm.CanRename, "CanRename True when SystemNode selected and name non-empty")
    vm.NewSystemName = u"   "
    assert_true(not vm.CanRename, "CanRename False when NewSystemName.strip() is empty")
    vm.NewSystemName = u"SAN-MAIN"
    assert_true(vm.CanRename, "CanRename True when NewSystemName.strip() is non-empty")

    # cycle_theme_mode(): Auto -> Light -> Dark -> Auto
    assert_eq(vm.ThemeMode, u"Auto")
    assert_eq(vm.cycle_theme_mode(), u"Light")
    assert_eq(vm.cycle_theme_mode(), u"Dark")
    assert_eq(vm.cycle_theme_mode(), u"Auto")

    # DimTransparency & DimTransparencyText: defaults, snapping/clamping, invalid inputs, PropertyChanged, prefs
    vm_dt = data_model.ManagePipeSystemsViewModel()
    assert_eq(vm_dt.DimTransparency, 90, "Default DimTransparency is 90")
    assert_eq(vm_dt.DimTransparencyText, u"90%", "Default DimTransparencyText is 90%")

    vm_dt.DimTransparency = 23
    assert_eq(vm_dt.DimTransparency, 20)
    assert_eq(vm_dt.DimTransparencyText, u"20%")
    vm_dt.DimTransparency = 90
    vm_dt.DimTransparency = 23.0
    assert_eq(vm_dt.DimTransparency, 20)
    assert_eq(vm_dt.DimTransparencyText, u"20%")

    vm_dt.DimTransparency = 27
    assert_eq(vm_dt.DimTransparency, 30)
    assert_eq(vm_dt.DimTransparencyText, u"30%")
    vm_dt.DimTransparency = 90
    vm_dt.DimTransparency = 27.0
    assert_eq(vm_dt.DimTransparency, 30)
    assert_eq(vm_dt.DimTransparencyText, u"30%")

    vm_dt.DimTransparency = 0
    assert_eq(vm_dt.DimTransparency, 10)
    assert_eq(vm_dt.DimTransparencyText, u"10%")
    vm_dt.DimTransparency = 50
    vm_dt.DimTransparency = -5
    assert_eq(vm_dt.DimTransparency, 10)
    assert_eq(vm_dt.DimTransparencyText, u"10%")

    vm_dt.DimTransparency = 150
    assert_eq(vm_dt.DimTransparency, 100)
    assert_eq(vm_dt.DimTransparencyText, u"100%")

    for invalid_val in ("bad", None, True, float("nan")):
        vm_dt.DimTransparency = 30
        vm_dt.DimTransparency = invalid_val
        assert_eq(vm_dt.DimTransparency, 90, "Invalid DimTransparency {!r} must normalize to 90".format(invalid_val))
        assert_eq(vm_dt.DimTransparencyText, u"90%")

    prop_events = []

    def _on_dt_prop_changed(_sender, args):
        prop_events.append(args.PropertyName)

    vm_dt.add_PropertyChanged(_on_dt_prop_changed)
    try:
        prop_events[:] = []
        vm_dt.DimTransparency = 23
        assert_eq(
            prop_events,
            ["DimTransparency", "DimTransparencyText"],
            "PropertyChanged must fire for DimTransparency and DimTransparencyText when changed",
        )
        prop_events[:] = []
        vm_dt.DimTransparency = 23.0
        assert_eq(prop_events, [], "PropertyChanged must not fire when float normalizes to same value")
        vm_dt.DimTransparency = 20
        assert_eq(prop_events, [], "PropertyChanged must not fire when integer value is unchanged")
        vm_dt.DimTransparency = 27.0
        assert_eq(
            prop_events,
            ["DimTransparency", "DimTransparencyText"],
            "PropertyChanged must fire when float normalizes to new value",
        )
    finally:
        vm_dt.remove_PropertyChanged(_on_dt_prop_changed)

    vm_dt.apply_preferences({"dim_transparency": 40})
    assert_eq(vm_dt.DimTransparency, 40)
    assert_eq(vm_dt.DimTransparencyText, u"40%")
    assert_eq(vm_dt.export_preferences()["dim_transparency"], 40)

    # IronPython 2.7 float formatting / empty aggregation regression
    empty_vm = data_model.ManagePipeSystemsViewModel()
    empty_vm.apply_preferences({"scope": "selection"})
    empty_vm._update_header_and_kpis()
    assert_eq(empty_vm.HeaderFixtureUnits, u"0.0", "Empty VM HeaderFixtureUnits")
    assert_eq(empty_vm.HeaderLengthText, u"0.00", "Empty VM HeaderLengthText")
    assert_eq(empty_vm.HeaderVolumeText, u"0.00", "Empty VM HeaderVolumeText")

    empty_type = data_model.TypeNode("Empty")
    empty_type.aggregate_stats()
    assert_true(isinstance(empty_type._raw_fu, float), "Empty TypeNode _raw_fu must be float")
    assert_true(isinstance(empty_type._raw_length, float), "Empty TypeNode _raw_length must be float")
    assert_true(isinstance(empty_type._raw_volume, float), "Empty TypeNode _raw_volume must be float")
    assert_eq(empty_type.FixtureUnits, u"0.0")
    assert_eq(empty_type.Length, u"0.00")
    assert_eq(empty_type.Volume, u"0.00")

    empty_cls = data_model.ClassificationNode("Empty")
    empty_cls.aggregate_stats()
    assert_true(isinstance(empty_cls._raw_fu, float), "Empty ClassificationNode _raw_fu must be float")
    assert_true(isinstance(empty_cls._raw_length, float), "Empty ClassificationNode _raw_length must be float")
    assert_true(isinstance(empty_cls._raw_volume, float), "Empty ClassificationNode _raw_volume must be float")
    assert_eq(empty_cls.FixtureUnits, u"0.0")
    assert_eq(empty_cls.Length, u"0.00")
    assert_eq(empty_cls.Volume, u"0.00")

    print("[DATA MODEL OK] Tree, splits, search, checks, color overflow, param map, rename, theme verified")

    # 7c. ManagePipeSystemsPanel(attach_revit=False)
    ctrl = panel.ManagePipeSystemsPanel(attach_revit=False)
    assert_true(ctrl.vm.DimBackgroundEnabled, "Default panel DimBackgroundEnabled is True")
    assert_true(ctrl.vm.AutoZoomEnabled, "Default panel AutoZoomEnabled is True")
    ctrl.vm.ScopeIsSelection = True
    ctrl.vm.IsSelectionLocked = False
    assert_true(not ctrl._closing)

    ctrl._last_programmatic_sel_ids = frozenset([101, 102])
    assert_true(
        not ctrl.should_process_revit_selection([101, 102]),
        "Programmatic selection should be suppressed once",
    )
    assert_true(
        ctrl.should_process_revit_selection([101, 102]),
        "Subsequent identical external selection should be accepted",
    )
    assert_true(
        ctrl.should_process_revit_selection([201]),
        "External selection should be accepted",
    )

    ctrl.vm.IsSelectionLocked = True
    assert_true(
        not ctrl.should_process_revit_selection([201]),
        "Selection must be ignored when IsSelectionLocked=True",
    )
    ctrl.vm.IsSelectionLocked = False

    ctrl.vm.ScopeIsView = True
    assert_true(
        not ctrl.should_process_revit_selection([201]),
        "Selection must be ignored when ScopeIsView=True",
    )
    ctrl.vm.ScopeIsSelection = True

    ctrl._closing = True
    assert_true(
        not ctrl.should_process_revit_selection([201]),
        "Selection must be ignored when _closing=True",
    )
    ctrl._closing = False

    ctrl.vm.ThemeMode = u"Dark"
    ctrl.apply_theme()
    assert_eq(ctrl._resolved_is_dark, True, "apply_theme() Dark sets _resolved_is_dark=True")
    ctrl.vm.ThemeMode = u"Light"
    ctrl.apply_theme()
    assert_eq(ctrl._resolved_is_dark, False, "apply_theme() Light sets _resolved_is_dark=False")
    ctrl.vm.ThemeMode = u"Auto"
    ctrl.apply_theme()
    assert_eq(ctrl._resolved_is_dark, False, "apply_theme() Auto outside Revit resolves False")

    test_run_in_revit_routing(panel, ctrl)
    test_commit_dim_transparency(panel)

    print("[PANEL OK] Selection loop guard, mode guards, apply_theme(), _run_in_revit, and _commit_dim_transparency verified")

    # 7d. odi_theme unit tests
    import odi_theme

    dark_keys = set(odi_theme.DARK_PALETTE.keys())
    light_keys = set(odi_theme.LIGHT_PALETTE.keys())
    assert_eq(dark_keys, light_keys, "DARK_PALETTE and LIGHT_PALETTE keys must match")
    assert_eq(len(dark_keys), 29, "Semantic palette must define 29 brush keys")
    assert_true(odi_theme.resolve_is_dark("Dark") is True, "resolve_is_dark('Dark') must be True")
    assert_true(odi_theme.resolve_is_dark("Light") is False, "resolve_is_dark('Light') must be False")
    auto_theme = odi_theme.resolve_is_dark("Auto")
    assert_true(isinstance(auto_theme, bool), "resolve_is_dark('Auto') must return a bool")
    assert_eq(
        odi_theme.apply_window_theme(None, True),
        True,
        "apply_window_theme(None, True) must handle non-WPF objects safely",
    )
    print("[THEME OK] odi_theme palettes (29 keys), resolve_is_dark, and apply_window_theme verified")

    # 7e. revit_io.py
    assert_true(
        hasattr(revit_io, "highlight_and_dim_selection"),
        "revit_io must define highlight_and_dim_selection",
    )
    assert_eq(
        revit_io.highlight_and_dim_selection(None, None, [1], [], {}),
        [],
        "highlight_and_dim_selection returns [] outside Revit",
    )
    print("[REVIT IO OK] highlight_and_dim_selection headless guard verified")

    test_revit_io_resilience(revit_io)
    print("[REVIT IO MOCK OK] highlight_and_dim_selection and select_elements resilience verified")
    print("=== MANAGE PIPE SYSTEMS v2.0 VERIFICATION PASSED ===")


if __name__ == "__main__":
    main()
