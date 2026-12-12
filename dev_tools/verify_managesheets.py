# -*- coding: utf-8 -*-
"""
Comprehensive CPython verification suite for Manage Sheets v5.0.
"""

import ast
import os
import re
import sys
from types import SimpleNamespace
import xml.etree.ElementTree as ET


REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
MS_DIR = os.path.join(LIB_DIR, "managesheets")
SCRIPT_PATH = os.path.join(
    REPO_ROOT,
    "ODI.extension",
    "ODI.tab",
    "03_DOCUMENTATION.panel",
    "Sheets.stack",
    "Manage Sheets.pushbutton",
    "script.py",
)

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


def main():
    print("=== STARTING MANAGE SHEETS v5.0 VERIFICATION ===")

    # ------------------------------------------------------------------
    # 1. XML Parsing of all .xaml files in ODI.extension/lib/managesheets
    # ------------------------------------------------------------------
    xaml_files = sorted(f for f in os.listdir(MS_DIR) if f.lower().endswith(".xaml"))
    assert_true("ui.xaml" in xaml_files, "ui.xaml must exist in managesheets directory")
    for fname in xaml_files:
        fpath = os.path.join(MS_DIR, fname)
        ET.parse(fpath)
        print("[XML OK] {}".format(fname))

    # ------------------------------------------------------------------
    # 2. AST Parsing + IronPython 2.7 safety check
    # ------------------------------------------------------------------
    py_files = [
        os.path.join(MS_DIR, "__init__.py"),
        os.path.join(MS_DIR, "classification.py"),
        os.path.join(MS_DIR, "ncs_engine.py"),
        os.path.join(MS_DIR, "revit_io.py"),
        os.path.join(MS_DIR, "data_model.py"),
        os.path.join(MS_DIR, "panel.py"),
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
                raise AssertionError("IronPython 2.7 violation (f-string JoinedStr) in {} line {}".format(p, node.lineno))
            if ann_assign_cls is not None and isinstance(node, ann_assign_cls):
                raise AssertionError("IronPython 2.7 violation (AnnAssign) in {} line {}".format(p, node.lineno))
            if isinstance(node, ast.FunctionDef) or (async_func_cls is not None and isinstance(node, async_func_cls)):
                if getattr(node, "returns", None) is not None:
                    raise AssertionError("IronPython 2.7 violation (return annotation) in {} line {}".format(p, node.lineno))
                all_args = list(node.args.args) + list(getattr(node.args, "kwonlyargs", []))
                if getattr(node.args, "vararg", None) is not None:
                    all_args.append(node.args.vararg)
                if getattr(node.args, "kwarg", None) is not None:
                    all_args.append(node.args.kwarg)
                for a in all_args:
                    if getattr(a, "annotation", None) is not None:
                        raise AssertionError("IronPython 2.7 violation (arg annotation) in {} line {}".format(p, node.lineno))
        print("[AST + IPY27 OK] {}".format(os.path.relpath(p, REPO_ROOT)))

    # ------------------------------------------------------------------
    # 3. Confirm obsolete v4.x files do not exist
    # ------------------------------------------------------------------
    obsolete_files = [
        "grid_override.xaml",
        "modifier_settings.xaml",
        "naming_settings.xaml",
        "temp_target.txt",
        "reconciliation.py",
        "project_settings.py",
    ]
    for fname in obsolete_files:
        fpath = os.path.join(MS_DIR, fname)
        assert_true(not os.path.exists(fpath), "Obsolete v4.x file still exists: {}".format(fpath))
    print("[OBSOLETE CLEANUP OK] All 6 v4.x obsolete files absent")

    # ------------------------------------------------------------------
    # 4. Control Name Check
    # ------------------------------------------------------------------
    ui_path = os.path.join(MS_DIR, "ui.xaml")
    panel_path = os.path.join(MS_DIR, "panel.py")
    with open(ui_path, "r", encoding="utf-8") as f:
        ui_content = f.read()
    with open(panel_path, "r", encoding="utf-8") as f:
        panel_content = f.read()

    xaml_names = set(re.findall(r'(?:Name|x:Name)=["\']([a-zA-Z0-9_]+)["\']', ui_content))
    required_controls = [
        "Btn_Close",
        "Txt_Status",
        "CollectionsTree",
        "SheetsGrid",
        "ViewsGrid",
    ]
    for ctrl in required_controls:
        assert_true(ctrl in xaml_names, "Missing required control '{}' in ui.xaml".format(ctrl))

    wired_controls = set(
        re.findall(r'self\.((?:Btn|Chk|Cmb|Txt|List|Tree|Sld|Resize|MainTab|CollectionsTree|SheetsGrid|ViewsGrid|RootBorder)[a-zA-Z0-9_]*)', panel_content)
    )
    for ctrl in sorted(wired_controls):
        assert_true(ctrl in xaml_names, "Control '{}' wired in panel.py missing in ui.xaml".format(ctrl))

    assert_true(
        'VirtualizingPanel.VirtualizationMode="Standard"' in ui_content,
        "SheetsGrid must use VirtualizingPanel.VirtualizationMode=\"Standard\"",
    )
    assert_true(
        "NoSelectionHintStyle" not in ui_content,
        "Unused NoSelectionHintStyle must be removed from ui.xaml",
    )
    assert_true(
        'Text="{Binding NoViewsHintText}"' in ui_content and "ShowNoViewsHint" in ui_content,
        "Bottom-pane hint TextBlock must bind to NoViewsHintText and ShowNoViewsHint",
    )
    # The look is the shared UI kit's (docs/UI_STANDARD.md section 9): theme.apply, no styles of its own.
    assert_true(
        '<Expander Style="{DynamicResource Cat}">' in ui_content and "Expander.Header>" in ui_content,
        "SheetsGrid groups must use the kit's Cat expander with a collection header",
    )
    assert_true("WindowStyle" not in ui_content and "WindowChrome" not in ui_content,
                "ui.xaml must use the normal window frame (no WindowStyle / WindowChrome)")
    assert_true("StaticResource" not in ui_content.replace("{StaticResource BoolToVis}", ""),
                "ui.xaml may use StaticResource only for the BoolToVis converter (kit styles are DynamicResource)")
    old_keys = re.findall(r'\{DynamicResource (?!Kit)[A-Za-z]*Brush\}', ui_content)
    assert_true(not old_keys, "Old brush keys left in ui.xaml: {}".format(old_keys))
    assert_true('Style="{DynamicResource Primary}"' in ui_content and 'Style="{DynamicResource StatusBar}"' in ui_content,
                "ui.xaml must have the kit's Primary button and status bar")
    for grid_name in ("SheetsGrid", "ViewsGrid"):
        g_idx = ui_content.find('x:Name="{}"'.format(grid_name))
        g_tag = ui_content[g_idx:ui_content.find(">", g_idx)]
        for attr in ('AutoGenerateColumns="False"', 'CanUserAddRows="False"', 'CanUserDeleteRows="False"',
                     'SelectionMode="Single"', 'SelectionUnit="FullRow"'):
            assert_true(attr in g_tag, "{} must set {}".format(grid_name, attr))
    assert_true("theme.apply(self)" in panel_content and "UIThemeManager" not in panel_content,
                "panel.py must take its look from odishared.ui.theme")
    print("[CONTROLS OK] Required and wired controls verified")

    # ------------------------------------------------------------------
    # 5. Color Hygiene Check
    # ------------------------------------------------------------------
    assert_true("</Window.Resources>" in ui_content, "ui.xaml missing </Window.Resources>")
    after_res = ui_content.split("</Window.Resources>", 1)[1]
    hex_in_xaml = re.findall(r'#[0-9a-fA-F]{3,8}', after_res)
    white_in_xaml = re.findall(r'Foreground=["\']White["\']', after_res)
    assert_true(not hex_in_xaml, "Hex colors found in ui.xaml after </Window.Resources>: {}".format(hex_in_xaml))
    assert_true(not white_in_xaml, "Hardcoded Foreground=\"White\" found in ui.xaml after </Window.Resources>")

    dm_path = os.path.join(MS_DIR, "data_model.py")
    with open(dm_path, "r", encoding="utf-8") as f:
        dm_content = f.read()
    hex_in_dm = re.findall(r'#[0-9a-fA-F]{3,8}', dm_content)
    assert_true(not hex_in_dm, "Hex colors found in data_model.py: {}".format(hex_in_dm))
    print("[COLOR HYGIENE OK] 0 hex colors and 0 Foreground=\"White\" violations")

    # ------------------------------------------------------------------
    # 6. Deep Unit Tests for ncs_engine.py
    # ------------------------------------------------------------------
    from managesheets import ncs_engine

    # 6a. format_sheet_number
    assert_eq(ncs_engine.format_sheet_number("A", "1", 1, "", u"NCS (A-101 / AD101)"), u"A-101")
    assert_eq(ncs_engine.format_sheet_number("AD", "1", 7, "", u"NCS (A-101 / AD101)"), u"AD107")
    assert_eq(ncs_engine.format_sheet_number("CS", "0", 1, "", u"NCS (A-101 / AD101)"), u"CS001")
    assert_eq(ncs_engine.format_sheet_number("A", "1", 1, "A", u"NCS (A-101 / AD101)"), u"A-101A")

    assert_eq(ncs_engine.format_sheet_number("A", "1", 1, "", u"Compact (A101 / AD101)"), u"A101")
    assert_eq(ncs_engine.format_sheet_number("AD", "1", 7, "", u"Compact (A101 / AD101)"), u"AD107")
    assert_eq(ncs_engine.format_sheet_number("CS", "0", 1, "", u"Compact (A101 / AD101)"), u"CS001")
    assert_eq(ncs_engine.format_sheet_number("A", "1", 1, "A", u"Compact (A101 / AD101)"), u"A101A")

    assert_eq(ncs_engine.format_sheet_number("A", "1", 1, "", u"Type-Dash (A1-01)"), u"A1-01")
    assert_eq(ncs_engine.format_sheet_number("AD", "1", 7, "", u"Type-Dash (A1-01)"), u"AD1-07")

    assert_eq(ncs_engine.format_sheet_number("A", "1", 1, "", u"Hyphen All (A-101 / AD-101)"), u"A-101")
    assert_eq(ncs_engine.format_sheet_number("AD", "1", 7, "", u"Hyphen All (A-101 / AD-101)"), u"AD-107")
    assert_eq(ncs_engine.format_sheet_number("CS", "0", 1, "", u"Hyphen All (A-101 / AD-101)"), u"CS-001")

    # 6b. parse_sheet_number & clean_view_title
    assert_eq(ncs_engine.parse_sheet_number("A-101"), ("A", "1", 1, ""))
    assert_eq(ncs_engine.parse_sheet_number("AD107"), ("AD", "1", 7, ""))
    assert_eq(ncs_engine.parse_sheet_number("CS001"), ("CS", "0", 1, ""))
    assert_eq(ncs_engine.parse_sheet_number("A-101A"), ("A", "1", 1, "A"))
    assert_eq(ncs_engine.parse_sheet_number("A1-01"), ("A", "1", 1, ""))
    assert_eq(ncs_engine.parse_sheet_number("SK-1"), ("SK", "", 1, ""))

    assert_eq(ncs_engine.clean_view_title("A-101-1 FLOOR PLAN - PS - 1 - A-101"), u"FLOOR PLAN")
    assert_eq(ncs_engine.clean_view_title("AD107-2 - DEMO PLAN"), u"DEMO PLAN")

    # 6c. detect_discipline, detect_sheet_type, detect_level
    assert_eq(ncs_engine.detect_discipline("AD107", "Demo Plan", []), "AD")
    assert_eq(ncs_engine.detect_discipline("CS001", "Cover Sheet", []), "CS")
    assert_eq(ncs_engine.detect_discipline("Sheet 1", "Mechanical HVAC Plan", []), "M")
    assert_eq(ncs_engine.detect_discipline("Admin 01", "Project Information", []), "G")
    assert_eq(ncs_engine.detect_discipline("ELEC-101", "Power Plan", []), "E")
    assert_eq(ncs_engine.detect_discipline("COVER-1", "Cover Sheet", []), "CS")
    assert_eq(ncs_engine.detect_discipline("PLAN-1", "Level 1 Floor Plan", []), "A")

    assert_eq(ncs_engine.detect_sheet_type("A-001", "Cover Sheet", []), "0")
    assert_eq(ncs_engine.detect_sheet_type("A-101", "Enlarged Restroom Plan", [{"view_type": "FloorPlan"}]), "4")
    assert_eq(ncs_engine.detect_sheet_type("A-101", "Level 1", [{"view_type": "CeilingPlan"}]), "1")
    assert_eq(ncs_engine.detect_sheet_type("A-201", "Exterior", [{"view_type": "Elevation"}]), "2")
    assert_eq(ncs_engine.detect_sheet_type("A-301", "Building", [{"view_type": "Section"}]), "3")
    assert_eq(ncs_engine.detect_sheet_type("A-501", "Wall", [{"view_type": "Detail"}]), "5")
    assert_eq(ncs_engine.detect_sheet_type("A-601", "Door", [{"view_type": "Schedule"}]), "6")
    assert_eq(ncs_engine.detect_sheet_type("A-901", "Perspective", [{"view_type": "ThreeD"}]), "9")

    ordered_lvls = [
        {"name": "Ground", "elevation": 0.0},
        {"name": "Mezzanine", "elevation": 12.0},
        {"name": "Roof", "elevation": 24.0},
    ]
    assert_eq(ncs_engine.detect_level("Mezzanine Plan", [], ordered_lvls), ("Mezzanine", 1))
    assert_eq(
        ncs_engine.detect_level("Some Sheet", [{"level_name": "Roof", "title": "Plan"}], ordered_lvls),
        ("Roof", 2),
    )

    # 6d. build_name_candidates permutations & combinations
    best_mod_lvl, cands_mod_lvl = ncs_engine.build_name_candidates(
        "A", "1", "Level 1", "A-101 Plan",
        [{"view_type": "FloorPlan", "title": "Level 1 Floor Plan"}],
        u"Modifier - Level", u"UPPER",
    )
    assert_eq(best_mod_lvl, u"FLOOR PLAN - LEVEL 1")
    assert_true(u"LEVEL 1 - FLOOR PLAN" in cands_mod_lvl, "Opposite permutation should be in candidates")

    best_lvl_mod, _ = ncs_engine.build_name_candidates(
        "A", "1", "Level 1", "A-101 Plan",
        [{"view_type": "FloorPlan", "title": "Level 1 Floor Plan"}],
        u"Level - Modifier", u"Title",
    )
    assert_eq(best_lvl_mod, u"Level 1 - Floor Plan")

    # CeilingPlan boosts RCP
    best_rcp, _ = ncs_engine.build_name_candidates(
        "A", "1", "Level 1", "Level 1",
        [{"view_type": "CeilingPlan", "title": "Level 1 Ceiling"}],
        u"Modifier - Level", u"UPPER",
    )
    assert_true("CEILING" in best_rcp or "RCP" in best_rcp, "CeilingPlan should rank ceiling/RCP first, got {!r}".format(best_rcp))

    # No "ROOF PLAN - ROOF" redundancy
    best_roof, cands_roof = ncs_engine.build_name_candidates(
        "A", "1", "Roof", "Roof Plan",
        [{"view_type": "FloorPlan", "title": "Roof Plan"}],
        u"Modifier - Level", u"UPPER",
    )
    assert_eq(best_roof, u"ROOF PLAN")
    assert_true(all("ROOF PLAN - ROOF" not in c and "ROOF - ROOF PLAN" not in c for c in cands_roof), "Redundant Roof name generated")

    # Acronym preservation in Title case vs UPPER
    assert_eq(ncs_engine.apply_casing(u"hvac rcp ada mep plan", u"Title"), u"HVAC RCP ADA MEP Plan")
    assert_eq(ncs_engine.apply_casing(u"hvac rcp ada mep plan", u"UPPER"), u"HVAC RCP ADA MEP PLAN")

    # 6e. resequence_sheets: scoped by (SheetCollection, DisciplineCode, SheetTypeCode)
    #     + IsNumberManual respected + elevation order (Ground -> Mezzanine -> Roof)
    seq_items = [
        {
            "SheetCollection": "Building A",
            "DisciplineCode": "A",
            "SheetTypeCode": "1",
            "ProposedName": "Roof Plan",
            "LevelRank": 2,  # Roof (highest elevation, though 'R' > 'M')
            "OriginalNumber": "A-199",
            "ProposedNumber": "A-199",
            "IsChecked": True,
            "IsNumberManual": False,
            "ElementIdInt": 101,
        },
        {
            "SheetCollection": "Building A",
            "DisciplineCode": "A",
            "SheetTypeCode": "1",
            "ProposedName": "Floor Plan - Mezzanine",
            "LevelRank": 1,  # Mezzanine
            "OriginalNumber": "A-198",
            "ProposedNumber": "A-198",
            "IsChecked": True,
            "IsNumberManual": False,
            "ElementIdInt": 102,
        },
        {
            "SheetCollection": "Building A",
            "DisciplineCode": "A",
            "SheetTypeCode": "1",
            "ProposedName": "Floor Plan - Ground",
            "LevelRank": 0,  # Ground
            "OriginalNumber": "A-197",
            "ProposedNumber": "A-197",
            "IsChecked": True,
            "IsNumberManual": False,
            "ElementIdInt": 103,
        },
        {
            "SheetCollection": "Building A",
            "DisciplineCode": "A",
            "SheetTypeCode": "1",
            "ProposedName": "Floor Plan - Locked",
            "LevelRank": 3,
            "OriginalNumber": "A-102",
            "ProposedNumber": "A-102",
            "IsChecked": True,
            "IsNumberManual": True,
            "ElementIdInt": 104,
        },
        {
            "SheetCollection": "Building B",
            "DisciplineCode": "A",
            "SheetTypeCode": "1",
            "ProposedName": "Floor Plan - Ground",
            "LevelRank": 0,
            "OriginalNumber": "A-150",
            "ProposedNumber": "A-150",
            "IsChecked": True,
            "IsNumberManual": False,
            "ElementIdInt": 201,
        },
    ]
    ncs_engine.resequence_sheets(seq_items, u"NCS (A-101 / AD101)", auto_sequence=True)
    # Building A: Ground->A-101, A-102 is manual locked, Mezzanine->A-103, Roof->A-104
    assert_eq(seq_items[2]["ProposedNumber"], u"A-101", "Ground (LevelRank 0) should be A-101")
    assert_eq(seq_items[3]["ProposedNumber"], u"A-102", "Manual locked A-102 must be preserved")
    assert_eq(seq_items[1]["ProposedNumber"], u"A-103", "Mezzanine (LevelRank 1) should skip locked A-102 -> A-103")
    assert_eq(seq_items[0]["ProposedNumber"], u"A-104", "Roof (LevelRank 2) should be A-104")
    assert_eq(seq_items[4]["ProposedNumber"], u"A-101", "Building B collection must independently start at A-101")

    # 6f. compute_view_proposals multi-view safety & shared view locking
    multi_sheet = {
        "SheetCollection": "Default",
        "ProposedNumber": "A-501",
        "ProposedName": "EXTERIOR DETAILS",
        "Views": [
            {"OriginalTitle": "Detail 1", "OriginalViewName": "Det 1", "ViewType": "Detail", "DetailNumber": "1", "IsSharedView": False},
            {"OriginalTitle": "Detail 2", "OriginalViewName": "Det 2", "ViewType": "Detail", "DetailNumber": "2", "IsSharedView": False},
            {"OriginalTitle": "Detail 3", "OriginalViewName": "Det 3", "ViewType": "Detail", "DetailNumber": "3", "IsSharedView": False},
            {"OriginalTitle": "Detail 4", "OriginalViewName": "Det 4", "ViewType": "Detail", "DetailNumber": "4", "IsSharedView": False},
        ],
    }
    ncs_engine.compute_view_proposals(multi_sheet, ncs_engine.VIEW_SYNC_OPTIONS[0], u"UPPER")
    for idx, v in enumerate(multi_sheet["Views"], 1):
        assert_eq(v["ProposedTitle"], "Detail {}".format(idx), "4-view detail titles must be preserved")

    single_with_legend = {
        "SheetCollection": "Default",
        "ProposedNumber": "A-101",
        "ProposedName": "FLOOR PLAN - LEVEL 1",
        "Views": [
            {"OriginalTitle": "Level 1", "OriginalViewName": "Level 1", "ViewType": "FloorPlan", "DetailNumber": "1", "IsSharedView": False},
            {"OriginalTitle": "Wall Legend", "OriginalViewName": "Wall Legend", "ViewType": "Legend", "DetailNumber": "2", "IsSharedView": True},
            {"OriginalTitle": "Door Schedule", "OriginalViewName": "Door Schedule", "ViewType": "Schedule", "DetailNumber": "3", "IsSharedView": True},
        ],
    }
    ncs_engine.compute_view_proposals(single_with_legend, ncs_engine.VIEW_SYNC_OPTIONS[1], u"UPPER")
    assert_eq(single_with_legend["Views"][0]["ProposedTitle"], u"FLOOR PLAN - LEVEL 1")
    assert_eq(single_with_legend["Views"][0]["ProposedViewName"], u"A-101-1 FLOOR PLAN - LEVEL 1")
    assert_eq(single_with_legend["Views"][1]["ProposedTitle"], u"Wall Legend")
    assert_eq(single_with_legend["Views"][1]["ProposedViewName"], u"Wall Legend")
    assert_eq(single_with_legend["Views"][2]["ProposedTitle"], u"Door Schedule")
    assert_eq(single_with_legend["Views"][2]["ProposedViewName"], u"Door Schedule")

    # 6g. validate_batch
    # Same A-101 across two collections -> OK
    batch_ok = [
        {"SheetCollection": "Bldg A", "OriginalNumber": "A-101", "ProposedNumber": "A-101", "OriginalName": "P1", "ProposedName": "P1", "IsChecked": True, "Views": []},
        {"SheetCollection": "Bldg B", "OriginalNumber": "A-101", "ProposedNumber": "A-101", "OriginalName": "P1", "ProposedName": "P1", "IsChecked": True, "Views": []},
    ]
    has_conf, _ss, _sv = ncs_engine.validate_batch(batch_ok, [])
    assert_true(not has_conf, "Same number across different collections must be valid")

    # Duplicate within same collection -> CONFLICT
    batch_dup = [
        {"SheetCollection": "Bldg A", "OriginalNumber": "A-101", "ProposedNumber": "A-101", "OriginalName": "P1", "ProposedName": "P1", "IsChecked": True, "Views": []},
        {"SheetCollection": "Bldg A", "OriginalNumber": "A-102", "ProposedNumber": "A-101", "OriginalName": "P2", "ProposedName": "P2", "IsChecked": True, "Views": []},
    ]
    has_conf, _, _ = ncs_engine.validate_batch(batch_dup, [])
    assert_true(has_conf, "Duplicate number in same collection must conflict")

    # Illegal chars -> CONFLICT
    batch_illegal = [
        {"SheetCollection": "Default", "OriginalNumber": "A-101", "ProposedNumber": "A:101", "OriginalName": "P1", "ProposedName": "P1", "IsChecked": True, "Views": []},
    ]
    has_conf, _, _ = ncs_engine.validate_batch(batch_illegal, [])
    assert_true(has_conf, "Illegal characters must conflict")

    # Duplicate global View.Name -> CONFLICT
    batch_vdup = [
        {
            "SheetCollection": "Default", "OriginalNumber": "A-101", "ProposedNumber": "A-101", "OriginalName": "P1", "ProposedName": "P1", "IsChecked": True,
            "Views": [{"OriginalViewName": "V1", "ProposedViewName": "Existing View", "OriginalTitle": "T1", "ProposedTitle": "T1", "IsSharedView": False}],
        },
    ]
    has_conf, _, _ = ncs_engine.validate_batch(batch_vdup, ["V1", "Existing View"])
    assert_true(has_conf, "Colliding with existing project View.Name must conflict")

    # Case-only self-rename allowed
    batch_case_self = [
        {
            "SheetCollection": "Default", "OriginalNumber": "A-101", "ProposedNumber": "A-101", "OriginalName": "P1", "ProposedName": "P1", "IsChecked": True,
            "Views": [{"OriginalViewName": "floor plan", "ProposedViewName": "FLOOR PLAN", "OriginalTitle": "T1", "ProposedTitle": "T1", "IsSharedView": False}],
        },
    ]
    has_conf, _ss, sv = ncs_engine.validate_batch(batch_case_self, ["floor plan"])
    assert_true(not has_conf, "Case-only view self-rename must be allowed")
    assert_eq(sv, 1)

    print("[NCS ENGINE OK] All formatting, detection, sequencing, view proposal, and validation tests passed")

    # ------------------------------------------------------------------
    # 7. ViewModel Tests (ManageSheetsViewModel, SheetAlignItem, PlacedViewItem, CollectionFilterNode)
    # ------------------------------------------------------------------
    from managesheets import data_model

    harvest = {
        "doc_title": "TestProject.rvt",
        "doc_key": "abc123",
        "levels": ordered_lvls,
        "all_view_names": ["Level 1 Floor", "Roof Floor", "Wall Legend"],
        "selected_sheet_ids": [10],
        "sheets": [
            {
                "sheet_id_int": 10,
                "sheet_number": "A101",
                "sheet_name": "ground floor",
                "sheet_collection": "Phase 1",
                "views": [
                    {
                        "view_id_int": 1001,
                        "detail_number": "1",
                        "name": "Level 1 Floor",
                        "title": "Level 1 Floor",
                        "view_type": "FloorPlan",
                        "level_name": "Ground",
                        "scale": "1/8\" = 1'-0\"",
                        "is_shared": False,
                    }
                ],
            },
            {
                "sheet_id_int": 11,
                "sheet_number": "A-199",
                "sheet_name": "Empty Sheet",
                "sheet_collection": "Phase 2",
                "views": [],
            },
        ],
    }

    vm = data_model.ManageSheetsViewModel()
    vm.load_harvest_data(harvest, preserve_scope=False)

    assert_eq(len(vm.Sheets), 2)
    assert_true(vm.ScopeIsSelection, "ScopeIsSelection should auto-enable when Revit selection is non-empty")
    assert_eq(len(vm.CollectionTree), 1, "CollectionTree should have 1 root node (All Sheets)")
    root_node = vm.CollectionTree[0]
    assert_eq(root_node.NodeType, u"All")
    assert_eq(len(root_node.Children), 2, "CollectionTree should have 2 SheetCollection child nodes")
    assert_eq(root_node.Children[0].Children[0].NodeType, u"Discipline")

    # ShowNoViewsHint & NoViewsHintText checks + PropertyChanged notifications
    vm_props = []
    vm.add_PropertyChanged(lambda _s, args: vm_props.append(args.PropertyName))

    s_with_views = [s for s in vm.Sheets if s.ElementIdInt == 10][0]
    s_no_views = [s for s in vm.Sheets if s.ElementIdInt == 11][0]

    vm.SelectedSheet = None
    assert_true(vm.ShowNoViewsHint, "ShowNoViewsHint must be True when SelectedSheet is None")
    assert_eq(vm.NoViewsHintText, u"Select a sheet above to inspect or rename placed views.")
    assert_true("ShowNoViewsHint" in vm_props and "NoViewsHintText" in vm_props,
                "SelectedSheet setter must notify ShowNoViewsHint and NoViewsHintText")

    vm.SelectedSheet = s_no_views
    assert_true(vm.ShowNoViewsHint, "ShowNoViewsHint must be True when SelectedSheet has 0 views")
    assert_eq(vm.NoViewsHintText, u"No placed views on the selected sheet.")

    vm.SelectedSheet = s_with_views
    assert_true(not vm.ShowNoViewsHint, "ShowNoViewsHint must be False when SelectedSheet has placed views")

    # Check ProposedName notification on refresh_name_candidates
    notified_props = []
    s_with_views.add_PropertyChanged(lambda _s, args: notified_props.append(args.PropertyName))
    s_with_views.refresh_name_candidates(u"Modifier - Level", u"UPPER", preserve_manual=True)
    assert_true("NameCandidates" in notified_props and "ProposedName" in notified_props,
                "refresh_name_candidates must notify both NameCandidates and ProposedName")

    # Manual lock preservation on rule change
    s_with_views.ProposedNumber = u"A-188"
    s_with_views.ProposedName = u"CUSTOM SHEET NAME"
    s_with_views.Views[0].ProposedTitle = u"CUSTOM VIEW TITLE"
    s_with_views.Views[0].ProposedViewName = u"CUSTOM VIEW BROWSER"
    assert_true(s_with_views.IsNumberManual)
    assert_true(s_with_views.IsNameManual)
    assert_true(s_with_views.Views[0].IsTitleManual)
    assert_true(s_with_views.Views[0].IsViewNameManual)

    vm.SelectedCaseMode = u"Title"
    vm.SelectedNumberFormat = u"Compact (A101 / AD101)"
    assert_eq(s_with_views.ProposedNumber, u"A-188", "Manual sheet number must survive rule change")
    assert_eq(s_with_views.ProposedName, u"CUSTOM SHEET NAME", "Manual sheet name must survive rule change")
    assert_eq(s_with_views.Views[0].ProposedTitle, u"CUSTOM VIEW TITLE", "Manual view title must survive rule change")
    assert_eq(s_with_views.Views[0].ProposedViewName, u"CUSTOM VIEW BROWSER", "Manual view name must survive rule change")

    # to_apply_op payload structure
    op = s_with_views.to_apply_op()
    assert_eq(op["sheet_id_int"], 10)
    assert_eq(op["sheet_collection"], u"Phase 1")
    assert_eq(op["target_number"], u"A-188")
    assert_eq(op["target_name"], u"CUSTOM SHEET NAME")
    assert_eq(op["view_ops"][0]["target_view_name"], u"CUSTOM VIEW BROWSER")

    # auto_align_all clears manual locks and aligns
    vm.auto_align_all()
    assert_true(not s_with_views.IsNumberManual)
    assert_true(not s_with_views.IsNameManual)
    assert_eq(s_with_views.ProposedNumber, u"A101")

    # revert single sheet & revert_all
    s_with_views.ProposedName = u"TEMP"
    s_with_views.revert()
    assert_eq(s_with_views.ProposedName, u"ground floor")
    assert_true(not s_with_views.IsChecked)

    vm.auto_align_all()
    vm.revert_all()
    assert_eq(s_with_views.ProposedName, u"ground floor")
    assert_eq(s_no_views.ProposedNumber, u"A-199")
    assert_true(not s_with_views.HasAnyChange)

    # PlacedViewItem & CollectionFilterNode direct checks
    assert_true(isinstance(root_node, data_model.CollectionFilterNode))
    assert_true(isinstance(s_with_views.Views[0], data_model.PlacedViewItem))

    # Non-plan sheet ordering regression: CS0-01 (no level) must precede CS0-02 (even with Ground floor plan view)
    cs_order_harvest = {
        "doc_title": "OrderTest.rvt",
        "doc_key": "order1",
        "levels": ordered_lvls,
        "all_view_names": ["Life Safety Plan"],
        "selected_sheet_ids": [],
        "sheets": [
            {
                "sheet_id_int": 202,
                "sheet_number": "CS0-02",
                "sheet_name": "LIFE SAFETY AND DRAWING INDEX",
                "sheet_collection": "Default",
                "views": [
                    {
                        "view_id_int": 2002,
                        "detail_number": "1",
                        "name": "Life Safety Plan",
                        "title": "Life Safety Plan",
                        "view_type": "FloorPlan",
                        "level_name": "Ground",
                        "scale": "1/8\" = 1'-0\"",
                        "is_shared": False,
                    }
                ],
            },
            {
                "sheet_id_int": 201,
                "sheet_number": "CS0-01",
                "sheet_name": "COVER SHEET",
                "sheet_collection": "Default",
                "views": [],
            },
        ],
    }
    vm_cs = data_model.ManageSheetsViewModel()
    vm_cs.load_harvest_data(cs_order_harvest, preserve_scope=False)
    assert_eq([s.OriginalNumber for s in vm_cs.Sheets], [u"CS0-01", u"CS0-02"],
              "Non-plan CS0-01 must remain ordered before CS0-02 regardless of placed view level")

    print("[VIEWMODEL OK] ManageSheetsViewModel, SheetAlignItem, PlacedViewItem, CollectionFilterNode verified")

    # ------------------------------------------------------------------
    # 8. revit_io.apply_changes Mock Tests
    # ------------------------------------------------------------------
    from managesheets import revit_io

    class _MockParam(object):
        def __init__(self, val="", storage_type="String", read_only=False):
            self._val = val
            self.StorageType = storage_type
            self.IsReadOnly = read_only
            self.HasValue = val is not None

        def AsString(self):
            return self._val

        def AsElementId(self):
            return self._val

        def Set(self, v):
            self._val = v

    class _MockViewSheet(object):
        def __init__(self, doc, sid, number, name, collection="Default"):
            self._doc = doc
            self.Id = sid
            self._number = number
            self.Name = name
            self._collection = collection
            self._params = {
                "Sheet Collection": _MockParam(collection, storage_type="String"),
            }

        @property
        def SheetNumber(self):
            return self._number

        @SheetNumber.setter
        def SheetNumber(self, value):
            # Enforce Revit uniqueness per Sheet Collection!
            for other in self._doc.sheets:
                if other is not self and other._collection == self._collection and other._number.lower() == value.lower():
                    raise RuntimeError("Duplicate SheetNumber '{}' in '{}'".format(value, self._collection))
            self._number = value

        def LookupParameter(self, name):
            return self._params.get(name)

    class _MockView(object):
        def __init__(self, doc, vid, name, title="", view_type="FloorPlan"):
            self._doc = doc
            self.Id = vid
            self._name = name
            self.ViewType = view_type
            self.IsTemplate = False
            self._title_param = _MockParam(title, storage_type="String")

        @property
        def Name(self):
            return self._name

        @Name.setter
        def Name(self, value):
            # Enforce global View.Name uniqueness!
            for other in self._doc.views:
                if other is not self and other._name.lower() == value.lower():
                    raise RuntimeError("Duplicate View.Name '{}'".format(value))
            self._name = value

        def get_Parameter(self, _bip):
            return self._title_param

    class _MockDoc(object):
        def __init__(self):
            self.sheets = []
            self.views = []
            self.tx_log = []
            self.tg_rolled_back = False
            self.t2_rolled_back = False
            self.fail_on_phase2_sheet_id = None

        def snapshot(self):
            return (
                [(s.Id, s._number, s.Name) for s in self.sheets],
                [(v.Id, v._name, v._title_param.AsString()) for v in self.views],
            )

        def restore(self, snap):
            s_snap, v_snap = snap
            for (sid, num, nm), s in zip(s_snap, self.sheets):
                s._number = num
                s.Name = nm
            for (vid, nm, ttl), v in zip(v_snap, self.views):
                v._name = nm
                v._title_param.Set(ttl)

    class _MockCollector(object):
        def __init__(self, doc):
            self._doc = doc
            self._items = []

        def OfClass(self, cls):
            if cls is _MockViewSheet:
                self._items = list(self._doc.sheets)
            elif cls is _MockView:
                self._items = list(self._doc.views)
            return self

        def __iter__(self):
            return iter(self._items)

    class _MockTransaction(object):
        def __init__(self, doc, name):
            self._doc = doc
            self._name = name
            self._started = False

        def Start(self):
            self._started = True
            self._snap = self._doc.snapshot()
            self._doc.tx_log.append(("Start", self._name))

        def HasStarted(self):
            return self._started

        def Commit(self):
            self._started = False
            self._doc.tx_log.append(("Commit", self._name))

        def RollBack(self):
            self._started = False
            self._doc.restore(self._snap)
            if "Apply" in self._name:
                self._doc.t2_rolled_back = True
            self._doc.tx_log.append(("RollBack", self._name))

    class _MockTransactionGroup(object):
        def __init__(self, doc, name):
            self._doc = doc
            self._name = name

        def Start(self):
            self._snap = self._doc.snapshot()
            self._doc.tx_log.append(("TGStart", self._name))

        def Assimilate(self):
            self._doc.tx_log.append(("TGAssimilate", self._name))

        def RollBack(self):
            self._doc.restore(self._snap)
            self._doc.tg_rolled_back = True
            self._doc.tx_log.append(("TGRollBack", self._name))

    class _MockViewType(object):
        DrawingSheet = "DrawingSheet"

    class _MockBuiltInParameter(object):
        VIEW_DESCRIPTION = "VIEW_DESCRIPTION"

    class _MockStorageType(object):
        String = "String"
        ElementId = "ElementId"

    saved_attrs = {
        "FilteredElementCollector": revit_io.FilteredElementCollector,
        "ViewSheet": revit_io.ViewSheet,
        "View": revit_io.View,
        "ViewType": revit_io.ViewType,
        "BuiltInParameter": revit_io.BuiltInParameter,
        "StorageType": revit_io.StorageType,
        "Transaction": revit_io.Transaction,
        "TransactionGroup": revit_io.TransactionGroup,
        "ParameterTypeId": revit_io.ParameterTypeId,
        "ElementId": revit_io.ElementId,
    }

    try:
        revit_io.FilteredElementCollector = _MockCollector
        revit_io.ViewSheet = _MockViewSheet
        revit_io.View = _MockView
        revit_io.ViewType = _MockViewType
        revit_io.BuiltInParameter = _MockBuiltInParameter
        revit_io.StorageType = _MockStorageType
        revit_io.Transaction = _MockTransaction
        revit_io.TransactionGroup = _MockTransactionGroup
        revit_io.ParameterTypeId = None
        revit_io.ElementId = None

        # 8a. Sheet swap (A-101 <-> A-102), auto-park blocking unselected A-103, and View swap (View 1 <-> View 2)
        doc = _MockDoc()
        s1 = _MockViewSheet(doc, 1, "A-101", "Sheet 1", "Core")
        s2 = _MockViewSheet(doc, 2, "A-102", "Sheet 2", "Core")
        s3_blocker = _MockViewSheet(doc, 3, "A-103", "Native Unselected", "Core")
        s4_swap_target = _MockViewSheet(doc, 4, "A-104", "Sheet 4", "Core")
        doc.sheets = [s1, s2, s3_blocker, s4_swap_target]

        v1 = _MockView(doc, 101, "View 1", "Title 1")
        v2 = _MockView(doc, 102, "View 2", "Title 2")
        doc.views = [v1, v2]

        ops = [
            {
                "sheet_id_int": 1,
                "sheet_collection": "Core",
                "target_number": "A-102",
                "target_name": "FLOOR PLAN - L2",
                "view_ops": [
                    {
                        "view_id_int": 101,
                        "is_shared": False,
                        "original_title": "Title 1",
                        "target_title": "FLOOR PLAN - L2",
                        "original_view_name": "View 1",
                        "target_view_name": "View 2",
                    }
                ],
            },
            {
                "sheet_id_int": 2,
                "sheet_collection": "Core",
                "target_number": "A-101",
                "target_name": "FLOOR PLAN - L1",
                "view_ops": [
                    {
                        "view_id_int": 102,
                        "is_shared": False,
                        "original_title": "Title 2",
                        "target_title": "FLOOR PLAN - L1",
                        "original_view_name": "View 2",
                        "target_view_name": "View 1",
                    }
                ],
            },
            {
                "sheet_id_int": 4,
                "sheet_collection": "Core",
                "target_number": "A-103",
                "target_name": "FLOOR PLAN - L3",
                "view_ops": [],
            },
        ]

        res = revit_io.apply_changes(doc, ops)
        assert_eq(res["errors"], [], "apply_changes should succeed with 0 errors")
        assert_eq(s1.SheetNumber, "A-102")
        assert_eq(s2.SheetNumber, "A-101")
        assert_eq(s4_swap_target.SheetNumber, "A-103")
        assert_true(s3_blocker.SheetNumber.startswith("A-103_OLD_"), "Unselected blocker must be auto-parked")
        assert_eq(len(res["auto_parked"]), 1)
        assert_eq(v1.Name, "View 2")
        assert_eq(v2.Name, "View 1")
        assert_eq(v1.get_Parameter(None).AsString(), "FLOOR PLAN - L2")
        assert_eq(res["sheets_updated"], 3)
        assert_eq(res["views_updated"], 2)

        # 8b. Rollback when exception occurs mid-apply (e.g. Phase 2 failure)
        doc_err = _MockDoc()
        es1 = _MockViewSheet(doc_err, 11, "A-101", "Orig 1", "Core")
        es2 = _MockViewSheet(doc_err, 12, "A-102", "Orig 2", "Core")
        doc_err.sheets = [es1, es2]

        class _BoomSheet(_MockViewSheet):
            @property
            def Name(self):
                return self._boom_name

            @Name.setter
            def Name(self, value):
                if value == "BOOM":
                    raise RuntimeError("Simulated Revit write failure")
                self._boom_name = value

        es2.__class__ = _BoomSheet
        es2._boom_name = "Orig 2"

        err_ops = [
            {"sheet_id_int": 11, "sheet_collection": "Core", "target_number": "A-102", "target_name": "Updated 1", "view_ops": []},
            {"sheet_id_int": 12, "sheet_collection": "Core", "target_number": "A-101", "target_name": "BOOM", "view_ops": []},
        ]
        err_res = revit_io.apply_changes(doc_err, err_ops)
        assert_true(len(err_res["errors"]) == 1, "Simulated exception must be captured in errors")
        assert_true(doc_err.t2_rolled_back, "Phase 2 Transaction must roll back on exception")
        assert_true(doc_err.tg_rolled_back, "TransactionGroup must roll back on exception")
        assert_eq(es1.SheetNumber, "A-101", "Sheet 1 must be restored to A-101 after rollback")
        assert_eq(es2.SheetNumber, "A-102", "Sheet 2 must be restored to A-102 after rollback")

    finally:
        for k, v in saved_attrs.items():
            setattr(revit_io, k, v)

    print("[REVIT_IO OK] Sheet swap, auto-parking, view swap, and mid-apply rollback verified")

    # ------------------------------------------------------------------
    # 9. Panel _run_in_revit ExternalEvent Routing & Headless Fallback
    # ------------------------------------------------------------------
    from managesheets import panel

    ctrl = panel.ManageSheetsPanel()
    test_run_in_revit_routing(panel, ctrl)
    print("[PANEL OK] _run_in_revit ExternalEvent routing and headless fallback verified")

    print("=== ALL VERIFICATION CHECKS PASSED SUCCESSFULLY! ===")


if __name__ == "__main__":
    main()
