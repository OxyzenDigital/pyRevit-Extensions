# -*- coding: utf-8 -*-
"""
Comprehensive CPython verification suite for Quantify & Measure v2.0.
"""

import ast
import os
import re
import sys
from types import SimpleNamespace
import xml.etree.ElementTree as ET


REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
QM_DIR = os.path.join(LIB_DIR, "quantifymeasure")
PB_DIR = os.path.join(
    REPO_ROOT,
    "ODI.extension",
    "ODI.tab",
    "02_ANALYSIS.panel",
    "Quantify & Measure.pushbutton",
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


def _sample_harvest():
    """Return a deterministic harvest_elements-shaped dict covering Walls, Floors, Pipes."""
    return {
        "doc_title": u"Sample Project.rvt",
        "doc_key": "sample_project",
        "view_name": u"Level 1",
        "view_id_int": 1000,
        "source_mode": "selection",
        "selected_ids_int": [101, 102, 201, 301],
        "elements": [
            {
                "id": 101,
                "category_name": u"Walls",
                "family_name": u"Basic Wall",
                "name": u"CMU 8in",
                "level_name": u"Level 1",
                "color_rgb": None,
                "measurements": {
                    u"Area": {"value": 100.0, "unit": u"SF"},
                    u"Length": {"value": 10.0, "unit": u"ft"},
                    u"Volume": {"value": 50.0, "unit": u"CF"},
                },
                "raw_metrics": {
                    "area_sf": 100.0,
                    "length_ft": 10.0,
                    "perimeter_ft": 0.0,
                    "volume_cf": 50.0,
                },
            },
            {
                "id": 102,
                "category_name": u"Walls",
                "family_name": u"Basic Wall",
                "name": u"CMU 8in",
                "level_name": u"Level 2",
                "color_rgb": None,
                "measurements": {
                    u"Area": {"value": 200.0, "unit": u"SF"},
                    u"Length": {"value": 20.0, "unit": u"ft"},
                    u"Volume": {"value": 100.0, "unit": u"CF"},
                },
                "raw_metrics": {
                    "area_sf": 200.0,
                    "length_ft": 20.0,
                    "perimeter_ft": 0.0,
                    "volume_cf": 100.0,
                },
            },
            {
                "id": 201,
                "category_name": u"Floors",
                "family_name": u"Floor",
                "name": u"Tile 12x12",
                "level_name": u"Level 1",
                "color_rgb": None,
                "measurements": {
                    u"Area": {"value": 150.0, "unit": u"SF"},
                    u"Volume": {"value": 75.0, "unit": u"CF"},
                },
                "raw_metrics": {
                    "area_sf": 150.0,
                    "length_ft": 0.0,
                    "perimeter_ft": 50.0,
                    "volume_cf": 75.0,
                },
            },
            {
                "id": 301,
                "category_name": u"Pipes",
                "family_name": u"Pipe Types",
                "name": u"Copper 2in",
                "level_name": u"Level 1",
                "color_rgb": None,
                "measurements": {
                    u"Length": {"value": 40.0, "unit": u"ft"},
                },
                "raw_metrics": {
                    "area_sf": 0.0,
                    "length_ft": 40.0,
                    "perimeter_ft": 0.0,
                    "volume_cf": 0.0,
                },
            },
        ],
    }


def _find_node(nodes, node_type, name):
    for n in nodes:
        if n.Type == node_type and n.Name == name:
            return n
        found = _find_node(n.Children, node_type, name)
        if found is not None:
            return found
    return None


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

        def SetSurfaceBackgroundPatternId(self, pid):
            self.calls.append(("SetSurfaceBackgroundPatternId", pid))

        def SetSurfaceBackgroundPatternColor(self, color):
            self.calls.append(("SetSurfaceBackgroundPatternColor", color))

        def SetCutBackgroundPatternId(self, pid):
            self.calls.append(("SetCutBackgroundPatternId", pid))

        def SetCutBackgroundPatternColor(self, color):
            self.calls.append(("SetCutBackgroundPatternColor", color))

        def SetSurfaceTransparency(self, val):
            self.calls.append(("SetSurfaceTransparency", val))

        def SetHalftone(self, flag):
            self.calls.append(("SetHalftone", flag))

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

        def AreGraphicsOverridesAllowed(self):
            return self._overrides_allowed

        def SetElementOverrides(self, eid, ogs):
            eid_int = eid.IntegerValue if hasattr(eid, "IntegerValue") else int(eid)
            self.override_calls.append(eid_int)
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
        valid_cat = _MockCategory("Walls")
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
        assert_eq(
            overridden_ids,
            [20],
            "highlight_and_dim_selection must return only succeeded dimmed IDs ([20])",
        )
        assert_true(20 in overridden_ids, "Background element id=20 should be in returned overridden IDs")
        assert_true(30 not in overridden_ids, "Category=None element id=30 must not be in returned IDs")
        assert_true(40 not in overridden_ids, "Failing element id=40 must not be in returned IDs")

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
    ctrl = panel_mod.QuantifyMeasurePanel(attach_revit=False)
    ctrl.vm.load_harvest(_sample_harvest())
    ctrl.vm.set_selected_tree_node(ctrl.vm.TreeNodes[0])
    expected_focus_ids = ctrl.vm.get_target_element_ids()
    assert_true(len(expected_focus_ids) > 0, "Expected non-empty focus elements for _commit_dim_transparency test")

    orig_host_app = panel_mod.HOST_APP
    orig_events = panel_mod.events
    orig_highlight = panel_mod.revit_io.highlight_and_dim_selection
    calls = []

    def _spy_highlight(
        doc, uidoc, focus_ids, prev_overridden_ids, persistent_rgb_map, dim_background=True, transparency=60
    ):
        calls.append(
            {
                "doc": doc,
                "uidoc": uidoc,
                "focus_ids": list(focus_ids),
                "prev_overridden_ids": list(prev_overridden_ids),
                "rgb_map": dict(persistent_rgb_map),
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
        assert_eq(calls[0]["transparency"], 60)
        assert_eq(ctrl._last_applied_dim_transparency, 60)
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
    print("=== STARTING QUANTIFY & MEASURE v2.0 VERIFICATION ===")

    # ------------------------------------------------------------------
    # 1. XML Parsing
    # ------------------------------------------------------------------
    for fname in ("ui.xaml", "settings_ui.xaml"):
        fpath = os.path.join(QM_DIR, fname)
        assert_true(os.path.exists(fpath), "Missing XAML file: {}".format(fpath))
        ET.parse(fpath)
        print("[XML OK] {}".format(fname))

    # ------------------------------------------------------------------
    # 2. AST + IronPython 2.7 Safety Check
    # ------------------------------------------------------------------
    py_files = [
        os.path.join(QM_DIR, "__init__.py"),
        os.path.join(QM_DIR, "calculators.py"),
        os.path.join(QM_DIR, "revit_io.py"),
        os.path.join(QM_DIR, "data_model.py"),
        os.path.join(QM_DIR, "settings_logic.py"),
        os.path.join(QM_DIR, "panel.py"),
        SCRIPT_PATH,
    ]
    joined_str_cls = getattr(ast, "JoinedStr", None)
    ann_assign_cls = getattr(ast, "AnnAssign", None)
    async_func_cls = getattr(ast, "AsyncFunctionDef", None)

    for p in py_files:
        assert_true(os.path.exists(p), "Missing Python file: {}".format(p))
        with open(p, "r", encoding="utf-8") as f:
            src = f.read()
        tree = ast.parse(src, filename=p)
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
    obsolete_pb_files = [
        "UI.xaml",
        "data_model.py",
        "revit_utils.py",
        "calculators_walls.py",
        "settings_logic.py",
        "settings_ui.xaml",
        "calculation_settings.json",
    ]
    for fname in obsolete_pb_files:
        fpath = os.path.join(PB_DIR, fname)
        assert_true(
            not os.path.exists(fpath),
            "Obsolete pushbutton file still exists: {}".format(fpath),
        )
    print("[OBSOLETE CLEANUP OK] All 7 legacy pushbutton files absent")

    # ------------------------------------------------------------------
    # 4. Control Name Parity Check
    # ------------------------------------------------------------------
    ui_path = os.path.join(QM_DIR, "ui.xaml")
    settings_ui_path = os.path.join(QM_DIR, "settings_ui.xaml")
    panel_path = os.path.join(QM_DIR, "panel.py")
    settings_logic_path = os.path.join(QM_DIR, "settings_logic.py")

    with open(ui_path, "r", encoding="utf-8") as f:
        ui_content = f.read()
    with open(settings_ui_path, "r", encoding="utf-8") as f:
        settings_ui_content = f.read()
    with open(panel_path, "r", encoding="utf-8") as f:
        panel_content = f.read()
    with open(settings_logic_path, "r", encoding="utf-8") as f:
        settings_logic_content = f.read()

    ui_names = set(re.findall(r'(?:Name|x:Name)=["\']([a-zA-Z0-9_]+)["\']', ui_content))
    panel_wired = set(
        re.findall(
            r'self\.((?:Btn|Chk|Cmb|Rb|Sld|Txt|QuantitiesTree|ItemsGrid|RootBorder)[a-zA-Z0-9_]*)',
            panel_content,
        )
    )
    assert_true(len(panel_wired) > 0, "Expected wired controls in panel.py")
    for ctrl in sorted(panel_wired):
        assert_true(ctrl in ui_names, "Control '{}' wired in panel.py missing in ui.xaml".format(ctrl))
    assert_true("Sld_DimTransparency" in panel_wired, "Sld_DimTransparency must be wired in panel.py")
    assert_true("Sld_DimTransparency" in ui_names, "Sld_DimTransparency missing in ui.xaml")
    assert_true("Txt_DimTransparency" in ui_names, "Txt_DimTransparency missing in ui.xaml")

    settings_ui_names = set(
        re.findall(r'(?:Name|x:Name)=["\']([a-zA-Z0-9_]+)["\']', settings_ui_content)
    )
    settings_wired = set(
        re.findall(r'self\.((?:Btn|tvCategories|RootBorder)[a-zA-Z0-9_]*)', settings_logic_content)
    )
    assert_true(len(settings_wired) > 0, "Expected wired controls in settings_logic.py")
    for ctrl in sorted(settings_wired):
        assert_true(
            ctrl in settings_ui_names,
            "Control '{}' wired in settings_logic.py missing in settings_ui.xaml".format(ctrl),
        )
    print("[CONTROLS OK] ui.xaml ({} wired) and settings_ui.xaml ({} wired) parity verified".format(
        len(panel_wired), len(settings_wired)
    ))

    # ------------------------------------------------------------------
    # 5. Color Hygiene Check
    # ------------------------------------------------------------------
    for fname, xaml_text in (("ui.xaml", ui_content), ("settings_ui.xaml", settings_ui_content)):
        assert_true("</Window.Resources>" in xaml_text, "{} missing </Window.Resources>".format(fname))
        after_res = xaml_text.split("</Window.Resources>", 1)[1]
        hex_in_xaml = re.findall(r'#[0-9a-fA-F]{3,8}', after_res)
        white_in_xaml = re.findall(r'Foreground=["\']White["\']', after_res)
        assert_true(
            not hex_in_xaml,
            "Hex colors found in {} after </Window.Resources>: {}".format(fname, hex_in_xaml),
        )
        assert_true(
            not white_in_xaml,
            "Hardcoded Foreground=\"White\" found in {} after </Window.Resources>".format(fname),
        )

    dm_path = os.path.join(QM_DIR, "data_model.py")
    with open(dm_path, "r", encoding="utf-8") as f:
        dm_content = f.read()
    hex_in_dm = re.findall(r'#[0-9a-fA-F]{3,8}', dm_content)
    assert_true(not hex_in_dm, "Hex colors found in data_model.py: {}".format(hex_in_dm))
    assert_true("Colors.White" not in dm_content, "Hardcoded Colors.White found in data_model.py")
    assert_true("Colors.Black" not in dm_content, "Hardcoded Colors.Black found in data_model.py")
    print("[COLOR HYGIENE OK] Zero hex/White/Black violations in XAML and data_model.py")

    # ------------------------------------------------------------------
    # 6. Deep Unit Tests
    # ------------------------------------------------------------------
    from quantifymeasure import calculators, data_model, panel, revit_io, settings_logic

    # 6a. calculators.py
    legacy_raw = {
        "categories": [
            {
                "categoryId": "OST_Walls",
                "name": "Walls",
                "materials": [
                    {
                        "materialId": "legacy_wall",
                        "name": "Legacy Plaster",
                        "units": "SF",
                        "calculationItems": [
                            {"itemId": "factor", "label": "Factor", "type": "input", "value": 1.5}
                        ],
                    }
                ],
            }
        ]
    }
    norm_legacy = calculators.normalize_settings_data(legacy_raw)
    assert_eq(len(norm_legacy["categories"]), 1, "Normalized legacy categories count")
    assert_eq(len(norm_legacy["categories"][0]["groups"]), 1, "Legacy materials -> General group")
    assert_eq(norm_legacy["categories"][0]["groups"][0]["name"], "General")
    assert_eq(norm_legacy["categories"][0]["groups"][0]["types"][0]["name"], "Legacy Plaster")

    legacy_calc = calculators.MaterialCalculator(settings_data=legacy_raw)
    l_qty, l_unit, l_str = legacy_calc.calculate("Walls", "General - Legacy Plaster", {"area_sf": 10.0})
    assert_almost_eq(l_qty, 15.0, msg="Legacy schema calculation")
    assert_eq(l_unit, "SF")
    assert_eq(l_str, "15.0 SF")

    canonical_raw = calculators.load_settings_dict()
    norm_canon = calculators.normalize_settings_data(canonical_raw)
    assert_true(len(norm_canon["categories"]) >= 7, "Canonical settings must contain >=7 categories")

    calc = calculators.MaterialCalculator(settings_data=canonical_raw)

    # Wall CMU: 100 SF * 1.125 * 1.10 = 123.75 Block
    qty, unit, txt = calc.calculate("Walls", "Masonry - CMU - Standard (8x8x16)", {"area_sf": 100.0})
    assert_almost_eq(qty, 123.75, msg="Wall CMU")
    assert_eq(unit, "Block")
    assert_eq(txt, "124 Block")

    # Wall Brick: 100 SF * 6.75 * 1.05 = 708.75 Brick
    qty, unit, txt = calc.calculate("Walls", "Masonry - Brick - Modular", {"area_sf": 100.0})
    assert_almost_eq(qty, 708.75, msg="Wall Brick")
    assert_eq(unit, "Brick")
    assert_eq(txt, "709 Brick")

    # Wall Paint: (350 * 2 / 350) * 1.10 = 2.2 Gal
    qty, unit, txt = calc.calculate("Walls", "Finishes - Paint - Acrylic Latex", {"area_sf": 350.0})
    assert_almost_eq(qty, 2.2, msg="Wall Paint")
    assert_eq(unit, "Gal")
    assert_eq(txt, "2.20 Gal")

    # Wall Drywall: (320 / 32) * 1.10 = 11.0 Sheet
    qty, unit, txt = calc.calculate("Walls", 'Finishes - Drywall - 5/8" Fire Rated', {"area_sf": 320.0})
    assert_almost_eq(qty, 11.0, msg="Wall Drywall")
    assert_eq(unit, "Sheet")
    assert_eq(txt, "11 Sheet")

    # Wall Metal Studs: ((20 * 12 / 16) + 1) * 1.10 = 17.6 Stud
    qty, unit, txt = calc.calculate("Walls", "Framing - Metal Studs 16in OC", {"length_ft": 20.0})
    assert_almost_eq(qty, 17.6, msg="Wall Metal Studs")
    assert_eq(unit, "Stud")
    assert_eq(txt, "18 Stud")

    # Floor Ceramic Tile: 100 * 1.0 * 1.10 = 110.0 Tile
    qty, unit, txt = calc.calculate("Floors", "Tiling - Ceramic Tile 12x12", {"area_sf": 100.0})
    assert_almost_eq(qty, 110.0, msg="Floor Ceramic Tile")
    assert_eq(unit, "Tile")
    assert_eq(txt, "110 Tile")

    # Floor Broadloom Carpet: (90 / 9) * 1.15 = 11.5 SY
    qty, unit, txt = calc.calculate("Floors", "Carpet - Broadloom Carpet", {"area_sf": 90.0})
    assert_almost_eq(qty, 11.5, msg="Floor Broadloom Carpet")
    assert_eq(unit, "SY")
    assert_eq(txt, "11.50 SY")

    # Ceiling ACT 2x2: ((640 / 4) * 1.05) / 16 = 10.5 Ctn
    qty, unit, txt = calc.calculate("Ceilings", "ACT - ACT 2x2 Tiles", {"area_sf": 640.0})
    assert_almost_eq(qty, 10.5, msg="Ceiling ACT 2x2")
    assert_eq(unit, "Ctn")
    assert_true(txt.endswith(" Ctn"), "Ceiling ACT formatted unit")

    # Roof Shingles: (1000 / 100) * 3 * 1.10 = 33.0 Bundle
    qty, unit, txt = calc.calculate("Roofs", "Roofing - Asphalt Shingles", {"area_sf": 1000.0})
    assert_almost_eq(qty, 33.0, msg="Roof Shingles")
    assert_eq(unit, "Bundle")
    assert_eq(txt, "33 Bundle")

    # Roof EPDM: (1000 / 1000) * 1.1 = 1.1 Roll
    qty, unit, txt = calc.calculate("Roofs", "Roofing - EPDM Membrane", {"area_sf": 1000.0})
    assert_almost_eq(qty, 1.1, msg="Roof EPDM")
    assert_eq(unit, "Roll")
    assert_eq(txt, "1 Roll")

    # Room Rubber Base: (120 / 120) * 1.05 = 1.05 Roll
    qty, unit, txt = calc.calculate("Rooms", "Trim - Rubber Base", {"perimeter_ft": 120.0})
    assert_almost_eq(qty, 1.05, msg="Room Rubber Base")
    assert_eq(unit, "Roll")
    assert_eq(txt, "1 Roll")

    # Pipe Fiberglass Insulation: 100 * 1.05 = 105.0 LF
    qty, unit, txt = calc.calculate("Pipes", "Insulation - Fiberglass Insulation", {"length_ft": 100.0})
    assert_almost_eq(qty, 105.0, msg="Pipe Fiberglass Insulation")
    assert_eq(unit, "LF")
    assert_eq(txt, "105.00 LF")

    # Duct Wrap: (200 / 100) * 1.10 = 2.2 Roll
    qty, unit, txt = calc.calculate("Ducts", "Insulation - Duct Wrap", {"area_sf": 200.0})
    assert_almost_eq(qty, 2.2, msg="Duct Wrap")
    assert_eq(unit, "Roll")
    assert_eq(txt, "2 Roll")

    # "(None)" and zero-measurement edge cases
    assert_eq(calc.calculate("Walls", "(None)", {"area_sf": 100.0}), (None, "", "-"), "(None) preset")
    assert_eq(
        calc.calculate("Walls", "Masonry - CMU - Standard (8x8x16)", {"area_sf": 0.0}),
        (None, "", "-"),
        "Zero area",
    )
    assert_eq(
        calc.calculate("Walls", "Masonry - CMU - Standard (8x8x16)", {}),
        (None, "", "-"),
        "Empty measurements",
    )
    assert_eq(
        calc.calculate("Walls", "Framing - Metal Studs 16in OC", {"length_ft": 0.0}),
        (None, "", "-"),
        "Zero length",
    )
    print("[CALCULATORS OK] All schemas, presets, and edge cases verified")

    # 6b. data_model.py
    vm = data_model.QuantifyMeasureViewModel(calculator=calc)
    assert_eq(vm.DimBackgroundEnabled, True, "Default DimBackgroundEnabled is True")
    assert_eq(vm.AutoZoomEnabled, True, "Default AutoZoomEnabled is True")
    harvest = _sample_harvest()
    vm.load_harvest(harvest)

    # By Measurement tree
    assert_eq(vm.SelectedGroupBy, u"By Measurement")
    top_meas_names = [n.Name for n in vm.TreeNodes]
    assert_eq(top_meas_names, [u"Area", u"Length", u"Volume"], "By Measurement top nodes")
    assert_true(all(isinstance(n, data_model.MeasurementNode) for n in vm.TreeNodes))

    area_node = _find_node(vm.TreeNodes, u"Measurement", u"Area")
    assert_true(area_node is not None, "Area MeasurementNode missing")
    assert_eq([c.Name for c in area_node.Children], [u"Floors", u"Walls"])
    walls_in_area = _find_node(area_node.Children, u"Category", u"Walls")
    assert_true(walls_in_area is not None)
    assert_eq(walls_in_area.Count, 2)
    assert_almost_eq(walls_in_area.Value, 300.0, msg="Walls Area sum")

    # Overall KPI cards
    assert_eq(vm.SummaryElementsCount, u"4", "Overall element count")
    assert_eq(vm.SummaryCategoriesSubtitle, u"3 categories")
    assert_eq(vm.SummaryLengthText, u"70", "Overall Length KPI (10+20+40)")
    assert_eq(vm.SummaryAreaText, u"450", "Overall Area KPI (100+200+150)")
    assert_eq(vm.SummaryVolumeText, u"225", "Overall Volume KPI (50+100+75)")
    assert_eq(vm.SummaryEstimateText, u"3 items", "Overall Estimate KPI across 3 categories")
    assert_eq(vm.SummaryEstimateSub, u"Mixed units")

    # Scoped KPI cards when selecting Walls node
    vm.set_selected_tree_node(walls_in_area)
    assert_eq(vm.SummaryElementsCount, u"2", "Scoped Walls element count")
    assert_eq(vm.SummaryCategoriesSubtitle, u"1 category")
    assert_eq(vm.SummaryLengthText, u"30", "Scoped Walls Length KPI")
    assert_eq(vm.SummaryAreaText, u"300", "Scoped Walls Area KPI")
    assert_eq(vm.SummaryVolumeText, u"150", "Scoped Walls Volume KPI")
    # Default Walls preset is Finishes - Drywall (sorted first): (300/32)*1.10 = 10.3125 -> "10.31"
    assert_eq(vm.SummaryEstimateText, u"10.31", "Scoped Walls Estimate KPI")
    vm.set_selected_tree_node(None)

    # By Category tree
    vm.SelectedGroupBy = u"By Category"
    assert_eq([n.Name for n in vm.TreeNodes], [u"Floors", u"Pipes", u"Walls"], "By Category top nodes")
    assert_true(all(isinstance(n, data_model.CategoryNode) for n in vm.TreeNodes))

    # DataGrid row schema completeness across every node type
    vm.SelectedGroupBy = u"By Measurement"
    sample_meas = vm.TreeNodes[0]
    sample_cat = sample_meas.Children[0]
    sample_type = sample_cat.Children[0]
    sample_inst = sample_type.Instances[0]
    required_row_props = (
        "Id",
        "CategoryName",
        "Name",
        "LevelName",
        "CountText",
        "DisplayValue",
        "CalculatedValue",
        "HasAssignedColor",
        "AssignedColorBrush",
    )
    for row_obj in (sample_meas, sample_cat, sample_type, sample_inst):
        for prop_name in required_row_props:
            assert_true(
                hasattr(row_obj, prop_name),
                "{} missing DataGrid property '{}'".format(type(row_obj).__name__, prop_name),
            )
            _ = getattr(row_obj, prop_name)

    # Real-time SearchText filtering & clearing
    vm.SearchText = u"Pipe"
    assert_eq(vm.SummaryElementsCount, u"1", "Filtered SearchText='Pipe' count")
    assert_eq([n.Name for n in vm.TreeNodes], [u"Length"], "Filtered SearchText='Pipe' tree")
    vm.SearchText = u""
    assert_eq(vm.SummaryElementsCount, u"4", "Cleared SearchText restores count")
    assert_eq([n.Name for n in vm.TreeNodes], [u"Area", u"Length", u"Volume"])

    # Recursive CheckBox cascading & CheckAllButtonText toggling
    area_node = _find_node(vm.TreeNodes, u"Measurement", u"Area")
    assert_eq(vm.CheckAllButtonText, u"Check All")
    area_node.IsChecked = True
    for c_node in area_node.Children:
        assert_true(c_node.IsChecked, "CategoryNode must cascade IsChecked=True")
        for t_node in c_node.Children:
            assert_true(t_node.IsChecked, "FamilyTypeNode must cascade IsChecked=True")
    area_node.IsChecked = False
    for c_node in area_node.Children:
        assert_true(not c_node.IsChecked, "CategoryNode must cascade IsChecked=False")
        for t_node in c_node.Children:
            assert_true(not t_node.IsChecked, "FamilyTypeNode must cascade IsChecked=False")

    vm.toggle_check_all()
    assert_eq(vm.CheckAllButtonText, u"Uncheck All")
    assert_true(all(n.IsChecked for n in vm.TreeNodes), "toggle_check_all checks all top nodes")
    vm.toggle_check_all()
    assert_eq(vm.CheckAllButtonText, u"Check All")
    assert_true(all(not n.IsChecked for n in vm.TreeNodes), "toggle_check_all unchecks all top nodes")

    # aggregate_rgb_colors
    assert_eq(data_model.aggregate_rgb_colors([]), None, "Empty RGB list")
    assert_eq(data_model.aggregate_rgb_colors([None, None]), None, "All-None RGB list")
    assert_eq(
        data_model.aggregate_rgb_colors([(220, 38, 38), (220, 38, 38)]),
        (220, 38, 38),
        "Uniform RGB list",
    )
    assert_eq(
        data_model.aggregate_rgb_colors([(220, 38, 38), (22, 163, 74)]),
        (0, 0, 0),
        "Mixed RGB list",
    )
    assert_eq(
        data_model.aggregate_rgb_colors([(220, 38, 38), None]),
        (0, 0, 0),
        "Mixed RGB and None list",
    )

    # generate_distinct_rgb
    generated_rgbs = [data_model.generate_distinct_rgb(i) for i in range(16)]
    assert_eq(len(set(generated_rgbs)), 16, "generate_distinct_rgb must produce distinct tuples")
    for rgb in generated_rgbs:
        assert_eq(len(rgb), 3)
        assert_true(all(isinstance(ch, int) and 0 <= ch <= 255 for ch in rgb), "Valid RGB range")

    # Multi-row DataGrid subtotal & get_target_element_ids priority (Grid > Tree > Checked)
    area_node = _find_node(vm.TreeNodes, u"Measurement", u"Area")
    walls_cat = _find_node(area_node.Children, u"Category", u"Walls")
    walls_type = walls_cat.Children[0]
    pipes_cat = _find_node(vm.TreeNodes, u"Category", u"Pipes")
    pipes_type = pipes_cat.Children[0]

    pipes_type.IsChecked = True  # Checked = [301]
    vm.set_selected_tree_node(walls_type)  # Tree = [101, 102]
    grid_insts = [walls_type.Instances[0], pipes_type.Instances[0]]
    vm.set_selected_grid_items(grid_insts)

    assert_true(vm.HasSelectedGridSubtotal, "Multi-row grid subtotal active")
    assert_almost_eq(vm.SelectedGridTotalValue, 140.0, msg="Multi-row subtotal sum (100 + 40)")
    assert_true(u"2 selected" in vm.SelectedGridSubtotalText)
    assert_eq(vm.get_target_element_ids(), [101, 301], "Priority 1: Grid selection")

    vm.set_selected_grid_items([])
    assert_true(not vm.HasSelectedGridSubtotal)
    assert_eq(vm.get_target_element_ids(), [101, 102], "Priority 2: Tree selection")

    vm.set_selected_tree_node(None)
    assert_eq(vm.get_target_element_ids(), [301], "Priority 3: Checked type nodes")

    # build_csv_rows and build_clipboard_summary
    csv_rows = vm.build_csv_rows()
    assert_eq(
        csv_rows[0],
        [u"Measurement", u"Category", u"Type", u"Count", u"Value", u"Unit", u"Calculated Qty"],
    )
    assert_eq(len(csv_rows), 2, "CSV exports checked type nodes (1 row + header)")
    assert_eq(csv_rows[1][1], u"Pipes")

    pipes_type.IsChecked = False
    summary_text = vm.build_clipboard_summary()
    assert_true(u"Quantify & Measure Summary" in summary_text)
    assert_true(u"Walls" in summary_text and u"Pipes" in summary_text)

    # cycle_theme_mode: Auto -> Light -> Dark -> Auto
    assert_eq(vm.ThemeMode, u"Auto")
    assert_eq(vm.cycle_theme_mode(), u"Light")
    assert_eq(vm.cycle_theme_mode(), u"Dark")
    assert_eq(vm.cycle_theme_mode(), u"Auto")

    # DimTransparency & DimTransparencyText: defaults, snapping/clamping, invalid inputs, PropertyChanged, prefs
    vm_dt = data_model.QuantifyMeasureViewModel(calculator=calc)
    assert_eq(vm_dt.DimTransparency, 60, "Default DimTransparency is 60")
    assert_eq(vm_dt.DimTransparencyText, u"60%", "Default DimTransparencyText is 60%")

    vm_dt.DimTransparency = 23
    assert_eq(vm_dt.DimTransparency, 20)
    assert_eq(vm_dt.DimTransparencyText, u"20%")
    vm_dt.DimTransparency = 60
    vm_dt.DimTransparency = 23.0
    assert_eq(vm_dt.DimTransparency, 20)
    assert_eq(vm_dt.DimTransparencyText, u"20%")

    vm_dt.DimTransparency = 27
    assert_eq(vm_dt.DimTransparency, 30)
    assert_eq(vm_dt.DimTransparencyText, u"30%")
    vm_dt.DimTransparency = 60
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
        assert_eq(vm_dt.DimTransparency, 60, "Invalid DimTransparency {!r} must normalize to 60".format(invalid_val))
        assert_eq(vm_dt.DimTransparencyText, u"60%")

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
    print("[DATA MODEL OK] Trees, KPIs, search, check cascade, RGB, priority, export, theme verified")

    # 6c. settings_logic.py
    svm = settings_logic.SettingsViewModel(
        raw_dict=canonical_raw,
        prompt_func=lambda: "Custom Factor",
        confirm_func=lambda _m: True,
    )
    assert_true(svm.Categories.Count >= 7, "SettingsViewModel loaded categories")
    assert_eq(svm.SelectedType, None)

    first_cat = svm.Categories[0]
    svm.SelectedItem = first_cat
    assert_eq(svm.SelectedType, None, "SelectedType is None when CategoryVM selected")

    new_grp = svm.add_group()
    assert_true(new_grp is not None and new_grp in first_cat.Groups, "add_group added MaterialGroupVM")
    assert_eq(svm.SelectedItem, new_grp)
    assert_eq(svm.SelectedType, None, "SelectedType is None when MaterialGroupVM selected")

    new_type = svm.add_type()
    assert_true(new_type is not None and new_type in new_grp.Types, "add_type added MaterialTypeVM")
    assert_eq(svm.SelectedType, new_type, "SelectedType returns active MaterialTypeVM")
    assert_eq(new_type.CalculationItems.Count, 1)

    added_item = svm.add_calculation_item()
    assert_true(added_item is not None)
    assert_eq(added_item.ItemId, "custom_factor")
    assert_eq(new_type.CalculationItems.Count, 2)

    assert_true(svm.remove_calculation_item(added_item), "remove_calculation_item removes field")
    assert_eq(new_type.CalculationItems.Count, 1)

    assert_true(svm.delete_item(), "delete_item removes selected type")
    assert_eq(new_grp.Types.Count, 0)
    print("[SETTINGS LOGIC OK] SettingsViewModel loading, add_group, add_type, fields, delete verified")

    # 6d. panel.py
    ctrl = panel.QuantifyMeasurePanel(attach_revit=False)
    assert_true(ctrl.vm.ScopeIsSelection, "Default scope is selection")
    assert_true(not ctrl.vm.IsSelectionLocked, "Default selection lock is False")
    assert_true(ctrl.vm.DimBackgroundEnabled, "Default panel DimBackgroundEnabled is True")
    assert_true(ctrl.vm.AutoZoomEnabled, "Default panel AutoZoomEnabled is True")
    assert_true(not ctrl._closing, "Default _closing is False")

    # Programmatic selection IDs are suppressed once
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

    # Locked selection ignores Revit selection
    ctrl.vm.IsSelectionLocked = True
    assert_true(
        not ctrl.should_process_revit_selection([201]),
        "Selection must be ignored when IsSelectionLocked=True",
    )
    ctrl.vm.IsSelectionLocked = False

    # Active View scope ignores Revit selection
    ctrl.vm.ScopeIsView = True
    assert_true(
        not ctrl.should_process_revit_selection([201]),
        "Selection must be ignored when ScopeIsView=True",
    )
    ctrl.vm.ScopeIsSelection = True

    # Closing panel ignores Revit selection
    ctrl._closing = True
    assert_true(
        not ctrl.should_process_revit_selection([201]),
        "Selection must be ignored when _closing=True",
    )

    # Regression: neither QuantifyMeasurePanel nor SettingsWindow may shadow
    # pyrevit.forms.WPFWindow's internal theme subscription hooks.
    for cls_obj, cls_name in (
        (panel.QuantifyMeasurePanel, "QuantifyMeasurePanel"),
        (settings_logic.SettingsWindow, "SettingsWindow"),
    ):
        for forbidden in ("_subscribe_theme_changed", "_unsubscribe_theme_changed"):
            assert_true(
                (forbidden not in cls_obj.__dict__) and (not hasattr(cls_obj, forbidden)),
                "{} must not define {} (shadows pyrevit.forms.WPFWindow hook)".format(
                    cls_name, forbidden
                ),
            )

    # SettingsWindow.apply_theme preserves explicit _resolved_is_dark on no-arg re-calls
    sw = settings_logic.SettingsWindow(is_dark=True)
    assert_eq(sw._resolved_is_dark, True, "SettingsWindow should store _resolved_is_dark")
    sw.apply_theme()
    assert_eq(sw._resolved_is_dark, True, "SettingsWindow.apply_theme() should preserve _resolved_is_dark")

    # on_window_closed(None, None) must execute cleanly in CPython 3 without raising
    ctrl_close = panel.QuantifyMeasurePanel(attach_revit=False)
    ctrl_close._theme_handler = lambda _s, _a: None
    ctrl_close.on_window_closed(None, None)
    assert_true(ctrl_close._closing, "on_window_closed should set _closing=True")
    assert_eq(ctrl_close._theme_handler, None, "on_window_closed should clear _theme_handler")

    test_run_in_revit_routing(panel, ctrl)
    test_commit_dim_transparency(panel)

    print("[PANEL OK] Selection feedback loop suppression, mode guards, safe close, _run_in_revit, and _commit_dim_transparency verified")

    # 6e. revit_io.py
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

    print("=== QUANTIFY & MEASURE v2.0 VERIFICATION PASSED ===")


if __name__ == "__main__":
    main()
