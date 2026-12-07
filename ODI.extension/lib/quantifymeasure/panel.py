# -*- coding: utf-8 -*-
"""
Modeless WPF Controller / Window for Quantify & Measure v2.0.

IronPython 2.7 + CPython 3 compatible (with graceful guards for non-Revit tests).
"""

import csv
import json
import os
import sys

try:
    _STR_TYPES = (basestring,)
except NameError:
    _STR_TYPES = (str,)

try:
    import clr
    clr.AddReference("System")
    clr.AddReference("PresentationCore")
    clr.AddReference("PresentationFramework")
    clr.AddReference("WindowsBase")
    import System
    from System.Windows import Clipboard, Thickness, WindowState
    from System.Windows.Controls import ContextMenu, MenuItem, Separator
    _HAS_WPF = True
except Exception:
    System = None
    Clipboard = None
    Thickness = None
    WindowState = None
    ContextMenu = None
    MenuItem = None
    Separator = None
    _HAS_WPF = False

try:
    from Autodesk.Revit.UI import (
        TaskDialog,
        TaskDialogCommonButtons,
        TaskDialogResult,
    )
except Exception:
    TaskDialog = None
    TaskDialogCommonButtons = None
    TaskDialogResult = None

try:
    from pyrevit import forms, script, HOST_APP
    from pyrevit.revit import events
    try:
        from pyrevit import EXEC_PARAMS
    except Exception:
        EXEC_PARAMS = None
    _HAS_PYREVIT = True
except Exception:
    forms = None
    script = None
    HOST_APP = None
    EXEC_PARAMS = None
    events = None
    _HAS_PYREVIT = False

try:
    from . import data_model
    from . import revit_io
    from . import settings_logic
except Exception:
    try:
        from quantifymeasure import data_model
        from quantifymeasure import revit_io
        from quantifymeasure import settings_logic
    except Exception:
        import data_model
        import revit_io
        import settings_logic

try:
    import odi_theme
except Exception:
    try:
        from .. import odi_theme
    except Exception:
        odi_theme = None


ENVVAR_WINDOW_KEY = "ODI_QUANTIFYMEASURE_WINDOW"
CONFIG_SECTION = "ODI_QuantifyMeasure"
WINDOW_POS_KEY = "ODI_QuantifyMeasure"

_WPFWindowBase = (
    forms.WPFWindow
    if (forms is not None and hasattr(forms, "WPFWindow"))
    else object
)


def _to_str(val):
    if val is None:
        return u""
    if isinstance(val, _STR_TYPES):
        return val
    try:
        return unicode(val)
    except NameError:
        return str(val)


def _parse_bool_pref(val, default):
    if isinstance(val, bool):
        return val
    if isinstance(val, _STR_TYPES):
        low = val.strip().lower()
        if low in ("true", "1", "yes"):
            return True
        if low in ("false", "0", "no"):
            return False
    return default


def _parse_int_pref(val, default):
    if isinstance(val, bool) or val is None:
        return default
    try:
        return int(round(float(val)))
    except (TypeError, ValueError):
        return default


class QuantifyMeasurePanel(_WPFWindowBase):
    """Modeless WPF controller for Quantify & Measure v2.0."""

    def apply_contrast_foregrounds(self):
        """Off: pyRevit would fix black text on our brushes before the dark theme is applied."""

    def __init__(self, attach_revit=True):
        xaml_path = os.path.join(os.path.dirname(__file__), "ui.xaml")
        if _WPFWindowBase is not object and attach_revit:
            forms.WPFWindow.__init__(self, xaml_path, handle_esc=False, set_owner=True)

        self._closing = False
        self._resolved_is_dark = False
        self._theme_handler = None
        self._exec_id = getattr(EXEC_PARAMS, "exec_id", None) if EXEC_PARAMS is not None else None
        self._last_programmatic_sel_ids = None
        self._last_harvested_sig = None
        self._current_doc_key = ""
        self._current_view_id = -1
        self._syncing_ui_selection = False
        self._dragging_transparency_slider = False
        self._last_applied_dim_transparency = None

        self.vm = data_model.QuantifyMeasureViewModel()
        self.vm.apply_preferences(self._load_preferences())

        if attach_revit and _WPFWindowBase is not object:
            self.apply_theme()
            self.DataContext = self.vm
            self._wire_ui_events()
            self._setup_context_menus()
            self._restore_window_bounds()
            self._attach_revit_theme_listener()
            self.load_initial_from_revit()

    # ------------------------------------------------------------------
    # Initialization, Theming & Preferences
    # ------------------------------------------------------------------

    def _wire_ui_events(self):
        try:
            if hasattr(self, "Btn_Theme") and self.Btn_Theme is not None:
                self.Btn_Theme.Click += self.on_theme_clicked
            if hasattr(self, "Btn_Minimize") and self.Btn_Minimize is not None:
                self.Btn_Minimize.Click += self.on_minimize_clicked
            if hasattr(self, "Btn_Maximize") and self.Btn_Maximize is not None:
                self.Btn_Maximize.Click += self.on_maximize_clicked
            if hasattr(self, "Btn_Close") and self.Btn_Close is not None:
                self.Btn_Close.Click += self.on_close_clicked

            if hasattr(self, "Rb_ScopeSelection") and self.Rb_ScopeSelection is not None:
                self.Rb_ScopeSelection.Click += self.on_scope_changed
            if hasattr(self, "Rb_ScopeView") and self.Rb_ScopeView is not None:
                self.Rb_ScopeView.Click += self.on_scope_changed
            if hasattr(self, "Btn_Refresh") and self.Btn_Refresh is not None:
                self.Btn_Refresh.Click += self.on_refresh_clicked
            if hasattr(self, "Btn_Clear") and self.Btn_Clear is not None:
                self.Btn_Clear.Click += self.on_clear_clicked
            if hasattr(self, "Btn_ClearSearch") and self.Btn_ClearSearch is not None:
                self.Btn_ClearSearch.Click += self.on_clear_search_clicked

            if hasattr(self, "Chk_DimOthers") and self.Chk_DimOthers is not None:
                self.Chk_DimOthers.Click += self.on_dim_others_clicked
            if hasattr(self, "Sld_DimTransparency") and self.Sld_DimTransparency is not None:
                self.Sld_DimTransparency.PreviewMouseLeftButtonDown += self.on_dim_transparency_drag_start
                self.Sld_DimTransparency.PreviewMouseLeftButtonUp += self.on_dim_transparency_drag_end
                self.Sld_DimTransparency.LostMouseCapture += self.on_dim_transparency_lost_capture
                self.Sld_DimTransparency.KeyUp += self.on_dim_transparency_key_up
            if hasattr(self, "Btn_Isolate") and self.Btn_Isolate is not None:
                self.Btn_Isolate.Click += self.on_isolate_clicked
            if hasattr(self, "Btn_Export") and self.Btn_Export is not None:
                self.Btn_Export.Click += self.on_export_csv_clicked
            if hasattr(self, "Btn_Settings") and self.Btn_Settings is not None:
                self.Btn_Settings.Click += self.on_settings_clicked

            if hasattr(self, "QuantitiesTree") and self.QuantitiesTree is not None:
                self.QuantitiesTree.SelectedItemChanged += self.on_tree_selection_changed
                self.QuantitiesTree.MouseDoubleClick += self.on_tree_double_click
            if hasattr(self, "Btn_CheckAll") and self.Btn_CheckAll is not None:
                self.Btn_CheckAll.Click += self.on_check_all_clicked
            if hasattr(self, "Btn_ExpandAll") and self.Btn_ExpandAll is not None:
                self.Btn_ExpandAll.Click += self.on_expand_all_clicked
            if hasattr(self, "Btn_CollapseAll") and self.Btn_CollapseAll is not None:
                self.Btn_CollapseAll.Click += self.on_collapse_all_clicked

            if hasattr(self, "ItemsGrid") and self.ItemsGrid is not None:
                self.ItemsGrid.SelectionChanged += self.on_grid_selection_changed
                self.ItemsGrid.MouseDoubleClick += self.on_grid_double_click

            if hasattr(self, "Btn_Colorize") and self.Btn_Colorize is not None:
                self.Btn_Colorize.Click += self.on_colorize_clicked
            if hasattr(self, "Btn_AutoColor") and self.Btn_AutoColor is not None:
                self.Btn_AutoColor.Click += self.on_auto_color_clicked
            if hasattr(self, "Btn_ResetColors") and self.Btn_ResetColors is not None:
                self.Btn_ResetColors.Click += self.on_reset_colors_clicked
            if hasattr(self, "Btn_CopyValue") and self.Btn_CopyValue is not None:
                self.Btn_CopyValue.Click += self.on_copy_value_clicked
            if hasattr(self, "Btn_CopySummary") and self.Btn_CopySummary is not None:
                self.Btn_CopySummary.Click += self.on_copy_summary_clicked

            if hasattr(self, "StateChanged"):
                self.StateChanged += self.on_window_state_changed
            if hasattr(self, "Closed"):
                self.Closed += self.on_window_closed
        except Exception:
            pass

    def _setup_context_menus(self):
        if ContextMenu is None or MenuItem is None:
            return
        try:
            def _make_item(header, handler):
                mi = MenuItem()
                mi.Header = header
                mi.Click += handler
                return mi

            if hasattr(self, "QuantitiesTree") and self.QuantitiesTree is not None:
                tree_menu = ContextMenu()
                tree_menu.Items.Add(_make_item(u"Zoom to Elements", self.on_tree_double_click))
                tree_menu.Items.Add(_make_item(u"Isolate / Unisolate", self.on_isolate_clicked))
                if Separator is not None:
                    tree_menu.Items.Add(Separator())
                tree_menu.Items.Add(_make_item(u"Colorize Selection", self.on_colorize_clicked))
                tree_menu.Items.Add(_make_item(u"Reset Colors", self.on_reset_colors_clicked))
                if Separator is not None:
                    tree_menu.Items.Add(Separator())
                tree_menu.Items.Add(_make_item(u"Copy Value", self.on_copy_value_clicked))
                self.QuantitiesTree.ContextMenu = tree_menu

            if hasattr(self, "ItemsGrid") and self.ItemsGrid is not None:
                grid_menu = ContextMenu()
                grid_menu.Items.Add(_make_item(u"Zoom to Selected", self.on_grid_double_click))
                grid_menu.Items.Add(_make_item(u"Isolate / Unisolate", self.on_isolate_clicked))
                if Separator is not None:
                    grid_menu.Items.Add(Separator())
                grid_menu.Items.Add(_make_item(u"Colorize Selection", self.on_colorize_clicked))
                grid_menu.Items.Add(_make_item(u"Reset Colors", self.on_reset_colors_clicked))
                if Separator is not None:
                    grid_menu.Items.Add(Separator())
                grid_menu.Items.Add(_make_item(u"Copy Value", self.on_copy_value_clicked))
                self.ItemsGrid.ContextMenu = grid_menu
        except Exception:
            pass

    def apply_theme(self):
        """Resolve Auto/Light/Dark theme and apply AGENTS.md Semantic Brush Dictionary."""
        mode = getattr(self.vm, "ThemeMode", u"Auto")
        if odi_theme is not None:
            is_dark = bool(odi_theme.resolve_is_dark(mode))
            self._resolved_is_dark = is_dark
            odi_theme.apply_window_theme(self, is_dark)
        else:
            mode_str = _to_str(mode)
            if mode_str == u"Dark":
                is_dark = True
            elif mode_str == u"Light":
                is_dark = False
            else:
                is_dark = bool(revit_io.is_dark_theme())
            self._resolved_is_dark = is_dark

    def _attach_revit_theme_listener(self):
        if odi_theme is not None:
            self._theme_handler = odi_theme.attach_revit_theme_listener(
                HOST_APP, self._dispatch_ui, self._on_revit_theme_changed
            )
        else:
            self._theme_handler = None

    def _detach_revit_theme_listener(self):
        handler = getattr(self, "_theme_handler", None)
        self._theme_handler = None
        if odi_theme is not None:
            odi_theme.detach_revit_theme_listener(HOST_APP, events, handler)

    def _safe_set_status(self, msg):
        try:
            if getattr(self, "vm", None) is not None:
                self.vm.StatusMessage = _to_str(msg)
        except Exception:
            pass

    def _on_revit_theme_changed(self):
        if not self._closing and self.vm.ThemeMode == u"Auto":
            self.apply_theme()

    def _restore_window_bounds(self):
        if script is not None and hasattr(script, "restore_window_position"):
            try:
                script.restore_window_position(self, WINDOW_POS_KEY)
            except Exception:
                pass

    def _save_window_bounds(self):
        if script is not None and hasattr(script, "save_window_position"):
            try:
                script.save_window_position(self, WINDOW_POS_KEY)
            except Exception:
                pass

    def _load_preferences(self):
        if script is None:
            return {}
        try:
            cfg = script.get_config(CONFIG_SECTION)
            prefs = {}
            theme_mode = cfg.get_option("theme_mode", None)
            if theme_mode:
                prefs["theme_mode"] = theme_mode
            group_by = cfg.get_option("group_by", None)
            if group_by:
                prefs["group_by"] = group_by
            prefs["auto_zoom"] = _parse_bool_pref(cfg.get_option("auto_zoom", True), True)
            prefs["dim_others"] = _parse_bool_pref(cfg.get_option("dim_others_v2", True), True)
            prefs["dim_transparency"] = _parse_int_pref(cfg.get_option("dim_transparency", 60), 60)
            raw_presets = cfg.get_option("category_presets", None)
            if isinstance(raw_presets, dict):
                prefs["category_presets"] = raw_presets
            elif isinstance(raw_presets, _STR_TYPES) and raw_presets.strip():
                try:
                    parsed = json.loads(raw_presets)
                    if isinstance(parsed, dict):
                        prefs["category_presets"] = parsed
                except Exception:
                    pass
            return prefs
        except Exception:
            return {}

    def _save_preferences(self, prefs):
        if script is None or not prefs:
            return
        try:
            cfg = script.get_config(CONFIG_SECTION)
            for k, v in prefs.items():
                opt_key = "dim_others_v2" if k == "dim_others" else k
                val = json.dumps(v) if isinstance(v, dict) else v
                if hasattr(cfg, "set_option"):
                    cfg.set_option(opt_key, val)
                else:
                    setattr(cfg, opt_key, val)
            script.save_config()
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Revit Context & Thread Dispatch Helpers
    # ------------------------------------------------------------------

    def _dispatch_ui(self, fn):
        if self._closing:
            return
        try:
            disp = getattr(self, "Dispatcher", None)
            if disp is not None:
                if disp.CheckAccess():
                    fn()
                elif System is not None and hasattr(System, "Action"):
                    disp.BeginInvoke(System.Action(fn))
                else:
                    fn()
                return
        except Exception:
            pass
        fn()

    def _run_in_revit(self, fn):
        if events is not None and hasattr(events, "execute_in_revit_context"):
            return bool(events.execute_in_revit_context(fn))
        fn()
        return True

    def _queue_revit_deferred(self, fn):
        """Queue fn asynchronously into Revit context (safe from read-only events)."""
        if events is not None and hasattr(events, "execute_in_revit_context"):
            return bool(events.execute_in_revit_context(fn))
        return False

    def _get_active_doc_and_uidoc(self):
        if HOST_APP is None:
            return None, None
        doc = getattr(HOST_APP, "doc", None)
        uidoc = getattr(HOST_APP, "uidoc", None)
        return doc, uidoc

    # ------------------------------------------------------------------
    # Selection-Loop Guard & Revit Event Handlers
    # ------------------------------------------------------------------

    def should_process_revit_selection(self, current_ids_int):
        """Return True iff Revit selection change should trigger a live re-harvest."""
        if self._closing or (not self.vm.ScopeIsSelection) or self.vm.IsSelectionLocked:
            return False

        sel_set = frozenset(int(x) for x in (current_ids_int or []))
        if self._last_programmatic_sel_ids is not None and sel_set == self._last_programmatic_sel_ids:
            self._last_programmatic_sel_ids = None
            return False

        self._last_programmatic_sel_ids = None
        return True

    def load_initial_from_revit(self):
        """Perform initial synchronous harvest during window startup."""
        doc, uidoc = self._get_active_doc_and_uidoc()
        if doc is None:
            self.vm.BannerVisible = True
            self.vm.BannerMessage = u"No active Revit project document."
            self.vm.StatusMessage = u"No active Revit document."
            return

        mode = "view" if self.vm.ScopeIsView else "selection"
        harvest = revit_io.harvest_elements(doc, uidoc, mode=mode)
        self._current_doc_key = harvest.get("doc_key", "")
        self._current_view_id = int(harvest.get("view_id_int", -1))
        if mode == "selection":
            self._last_harvested_sig = (
                self._current_doc_key,
                self._current_view_id,
                frozenset(int(x) for x in (harvest.get("selected_ids_int") or [])),
            )
        self.vm.BannerVisible = False
        self.vm.BannerMessage = u""
        if HOST_APP is not None and hasattr(HOST_APP, "is_older_than") and HOST_APP.is_older_than(2023):
            self.vm.BannerVisible = True
            self.vm.BannerMessage = u"Live Selection tracking requires Revit 2023+. Use Refresh to grab the current selection."
        self.vm.load_harvest(harvest, preserve_checks=False)

    def on_revit_selection_changed(self, sender, args):
        """Read-only Revit SelectionChanged handler; never opens a Transaction."""
        if self._closing:
            return
        doc, uidoc = self._get_active_doc_and_uidoc()
        if doc is None or uidoc is None:
            return

        ids_int = []
        try:
            for eid in uidoc.Selection.GetElementIds():
                iv = revit_io.element_id_int(eid)
                if iv >= 0:
                    ids_int.append(iv)
        except Exception:
            return

        if not self.should_process_revit_selection(ids_int):
            return

        doc_key = revit_io.compute_doc_key(
            getattr(doc, "Title", u""),
            getattr(doc, "PathName", u""),
        )
        active_view = getattr(doc, "ActiveView", None)
        view_id_int = (
            revit_io.element_id_int(getattr(active_view, "Id", None))
            if active_view is not None
            else -1
        )
        sig = (doc_key, view_id_int, frozenset(ids_int))
        if sig == self._last_harvested_sig:
            return

        harvest = revit_io.harvest_elements(doc, uidoc, mode="selection")
        self._last_harvested_sig = sig
        self._current_doc_key = harvest.get("doc_key", "")
        self._current_view_id = int(harvest.get("view_id_int", -1))

        dim_ids = list(self.vm.dimmed_ids)
        rgb_map = dict(self.vm.persistent_rgb_map)
        self._last_applied_dim_transparency = None

        def _ui_done():
            self.vm.dimmed_ids = []
            self.vm.BannerVisible = False
            self.vm.BannerMessage = u""
            self.vm.load_harvest(harvest, preserve_checks=False)

        self._dispatch_ui(_ui_done)

        if dim_ids:
            def _restore_dim():
                d, u = self._get_active_doc_and_uidoc()
                if d is not None:
                    revit_io.restore_dim_background(d, u, dim_ids, rgb_map)
                self._last_applied_dim_transparency = None
            self._queue_revit_deferred(_restore_dim)

    def on_revit_context_changed(self, sender, args):
        """Read-only Revit 'view-activated' and 'doc-closed' handler."""
        if self._closing:
            return
        doc, uidoc = self._get_active_doc_and_uidoc()
        if doc is None:
            def _no_doc():
                self.vm.BannerVisible = True
                self.vm.BannerMessage = u"Active document closed. Open a project to quantify elements."
            self._dispatch_ui(_no_doc)
            return

        doc_key = revit_io.compute_doc_key(
            getattr(doc, "Title", u""),
            getattr(doc, "PathName", u""),
        )
        active_view = getattr(doc, "ActiveView", None)
        view_id_int = (
            revit_io.element_id_int(getattr(active_view, "Id", None))
            if active_view is not None
            else -1
        )
        view_name = _to_str(getattr(active_view, "Name", u"")) if active_view is not None else u""

        if self.vm.ScopeIsSelection and (not self.vm.IsSelectionLocked):
            harvest = revit_io.harvest_elements(doc, uidoc, mode="selection")
            sel_set = frozenset(int(x) for x in (harvest.get("selected_ids_int") or []))
            sig = (doc_key, view_id_int, sel_set)
            if sig != self._last_harvested_sig or doc_key != self._current_doc_key:
                self._last_harvested_sig = sig
                self._current_doc_key = harvest.get("doc_key", "")
                self._current_view_id = int(harvest.get("view_id_int", -1))

                def _ui_sel():
                    self.vm.BannerVisible = False
                    self.vm.BannerMessage = u""
                    self.vm.load_harvest(harvest, preserve_checks=False)

                self._dispatch_ui(_ui_sel)
            else:
                def _clear_banner():
                    self.vm.BannerVisible = False
                    self.vm.BannerMessage = u""
                self._dispatch_ui(_clear_banner)
        elif self.vm.ScopeIsView:
            if doc_key != self._current_doc_key or view_id_int != self._current_view_id:
                label = view_name or u"Active View"

                def _show_stale():
                    self.vm.BannerVisible = True
                    self.vm.BannerMessage = (
                        u"Active view changed to '{}'. Click Refresh to scan this view.".format(label)
                    )

                self._dispatch_ui(_show_stale)
            else:
                def _clear_stale():
                    self.vm.BannerVisible = False
                    self.vm.BannerMessage = u""

                self._dispatch_ui(_clear_stale)

    # ------------------------------------------------------------------
    # Toolbar & Scope Actions
    # ------------------------------------------------------------------

    def on_scope_changed(self, sender, e):
        try:
            if sender is not None and sender is getattr(self, "Rb_ScopeSelection", None):
                self.vm.ScopeIsSelection = True
            elif sender is not None and sender is getattr(self, "Rb_ScopeView", None):
                self.vm.ScopeIsView = True

            mode = "view" if self.vm.ScopeIsView else "selection"
            dim_ids = list(self.vm.dimmed_ids)
            rgb_map = dict(self.vm.persistent_rgb_map)

            def _worker():
                doc, uidoc = self._get_active_doc_and_uidoc()
                if doc is None:
                    def _no_doc():
                        self.vm.BannerVisible = True
                        self.vm.BannerMessage = u"No active Revit project document."
                        self.vm.StatusMessage = u"No active Revit document."
                    self._dispatch_ui(_no_doc)
                    return

                if dim_ids:
                    revit_io.restore_dim_background(doc, uidoc, dim_ids, rgb_map)
                self._last_applied_dim_transparency = None

                harvest = revit_io.harvest_elements(doc, uidoc, mode=mode)
                self._current_doc_key = harvest.get("doc_key", "")
                self._current_view_id = int(harvest.get("view_id_int", -1))
                if mode == "selection":
                    self._last_harvested_sig = (
                        self._current_doc_key,
                        self._current_view_id,
                        frozenset(int(x) for x in (harvest.get("selected_ids_int") or [])),
                    )
                else:
                    self._last_harvested_sig = None

                def _ui_done():
                    self.vm.dimmed_ids = []
                    self.vm.BannerVisible = False
                    self.vm.BannerMessage = u""
                    self.vm.load_harvest(harvest, preserve_checks=False)

                self._dispatch_ui(_ui_done)

            if not self._run_in_revit(_worker):
                self.vm.StatusMessage = u"Revit is busy; could not switch scope."
        except Exception as ex:
            self._safe_set_status(u"Scope switch failed: {}".format(ex))

    def on_refresh_clicked(self, sender, e):
        try:
            mode = "view" if self.vm.ScopeIsView else "selection"
            dim_ids = list(self.vm.dimmed_ids)
            rgb_map = dict(self.vm.persistent_rgb_map)
            prev_doc_key = self._current_doc_key

            def _worker():
                doc, uidoc = self._get_active_doc_and_uidoc()
                if doc is None:
                    def _no_doc():
                        self.vm.BannerVisible = True
                        self.vm.BannerMessage = u"No active Revit project document."
                        self.vm.StatusMessage = u"No active Revit document."
                    self._dispatch_ui(_no_doc)
                    return

                if dim_ids:
                    revit_io.restore_dim_background(doc, uidoc, dim_ids, rgb_map)
                self._last_applied_dim_transparency = None

                harvest = revit_io.harvest_elements(doc, uidoc, mode=mode)
                new_doc_key = harvest.get("doc_key", "")
                preserve = bool(prev_doc_key and new_doc_key == prev_doc_key)
                self._current_doc_key = new_doc_key
                self._current_view_id = int(harvest.get("view_id_int", -1))
                if mode == "selection":
                    self._last_harvested_sig = (
                        self._current_doc_key,
                        self._current_view_id,
                        frozenset(int(x) for x in (harvest.get("selected_ids_int") or [])),
                    )
                else:
                    self._last_harvested_sig = None

                def _ui_done():
                    self.vm.dimmed_ids = []
                    self.vm.BannerVisible = False
                    self.vm.BannerMessage = u""
                    self.vm.load_harvest(harvest, preserve_checks=preserve)

                self._dispatch_ui(_ui_done)

            if not self._run_in_revit(_worker):
                self.vm.StatusMessage = u"Revit is busy; could not refresh."
        except Exception as ex:
            self._safe_set_status(u"Refresh failed: {}".format(ex))

    def on_clear_clicked(self, sender, e):
        try:
            dim_ids = list(self.vm.dimmed_ids)
            rgb_map = dict(self.vm.persistent_rgb_map)
            if dim_ids:
                def _worker():
                    doc, uidoc = self._get_active_doc_and_uidoc()
                    if doc is not None:
                        revit_io.restore_dim_background(doc, uidoc, dim_ids, rgb_map)
                self._run_in_revit(_worker)

            self._last_applied_dim_transparency = None
            self.vm.dimmed_ids = []
            self._last_harvested_sig = None
            self.vm.BannerVisible = False
            self.vm.BannerMessage = u""
            self.vm.clear_data()
        except Exception as ex:
            self._safe_set_status(u"Clear failed: {}".format(ex))

    def on_clear_search_clicked(self, sender, e):
        try:
            self.vm.SearchText = u""
        except Exception:
            pass

    def on_check_all_clicked(self, sender, e):
        try:
            self.vm.toggle_check_all()
        except Exception as ex:
            self._safe_set_status(u"Check all failed: {}".format(ex))

    def on_expand_all_clicked(self, sender, e):
        try:
            self.vm.set_all_expanded(True)
        except Exception as ex:
            self._safe_set_status(u"Expand all failed: {}".format(ex))

    def on_collapse_all_clicked(self, sender, e):
        try:
            self.vm.set_all_expanded(False)
        except Exception as ex:
            self._safe_set_status(u"Collapse all failed: {}".format(ex))

    # ------------------------------------------------------------------
    # Tree / Grid Selection & Viewport Sync Actions
    # ------------------------------------------------------------------

    def on_tree_selection_changed(self, sender, e):
        try:
            new_node = getattr(e, "NewValue", None)
            self._syncing_ui_selection = True
            try:
                self.vm.set_selected_tree_node(new_node)
            finally:
                self._syncing_ui_selection = False

            ids = (
                self.vm.get_target_element_ids(grid_selected_items=[], tree_selected_node=new_node)
                if new_node is not None
                else []
            )
            rgb_map = dict(self.vm.persistent_rgb_map)
            dim_enabled = bool(self.vm.DimBackgroundEnabled)
            dim_transparency = int(self.vm.DimTransparency)
            auto_zoom = bool(self.vm.AutoZoomEnabled)

            if not ids and not list(self.vm.dimmed_ids):
                return

            def _worker():
                doc, uidoc = self._get_active_doc_and_uidoc()
                if doc is None or uidoc is None:
                    return

                cur_prev_dim = list(self.vm.dimmed_ids)
                errors = []
                try:
                    new_dimmed = revit_io.highlight_and_dim_selection(
                        doc,
                        uidoc,
                        ids,
                        cur_prev_dim,
                        rgb_map,
                        dim_background=dim_enabled,
                        transparency=dim_transparency,
                    )
                    self.vm.dimmed_ids = new_dimmed
                    self._last_applied_dim_transparency = dim_transparency if (dim_enabled and ids) else None
                except Exception as ex:
                    new_dimmed = list(cur_prev_dim)
                    errors.append(u"Graphics: {}".format(_to_str(ex)))

                if ids:
                    try:
                        self._last_programmatic_sel_ids = frozenset(int(x) for x in ids)
                        sel_err = revit_io.select_elements(uidoc, ids, auto_zoom=auto_zoom)
                        if sel_err:
                            errors.append(u"Selection/Zoom: {}".format(_to_str(sel_err)))
                    except Exception as ex:
                        errors.append(u"Selection/Zoom: {}".format(_to_str(ex)))

                def _ui_done():
                    self.vm.dimmed_ids = new_dimmed
                    if errors:
                        self.vm.StatusMessage = u" | ".join(errors)
                    elif ids:
                        self.vm.StatusMessage = u"Selected {} element(s).".format(len(ids))

                self._dispatch_ui(_ui_done)

            self._run_in_revit(_worker)
        except Exception as ex:
            self._safe_set_status(u"Tree selection failed: {}".format(ex))

    def on_grid_selection_changed(self, sender, e):
        try:
            if self._syncing_ui_selection:
                return
            grid = getattr(self, "ItemsGrid", None) or sender
            selected_items = list(getattr(grid, "SelectedItems", []) or [])
            self.vm.set_selected_grid_items(selected_items)

            if not selected_items:
                return

            ids = self.vm.get_target_element_ids(
                grid_selected_items=selected_items,
                tree_selected_node=None,
            )
            if not ids:
                return

            rgb_map = dict(self.vm.persistent_rgb_map)
            dim_enabled = bool(self.vm.DimBackgroundEnabled)
            dim_transparency = int(self.vm.DimTransparency)
            auto_zoom = bool(self.vm.AutoZoomEnabled)

            def _worker():
                doc, uidoc = self._get_active_doc_and_uidoc()
                if doc is None or uidoc is None:
                    return

                cur_prev_dim = list(self.vm.dimmed_ids)
                errors = []
                try:
                    new_dimmed = revit_io.highlight_and_dim_selection(
                        doc,
                        uidoc,
                        ids,
                        cur_prev_dim,
                        rgb_map,
                        dim_background=dim_enabled,
                        transparency=dim_transparency,
                    )
                    self.vm.dimmed_ids = new_dimmed
                    self._last_applied_dim_transparency = dim_transparency if (dim_enabled and ids) else None
                except Exception as ex:
                    new_dimmed = list(cur_prev_dim)
                    errors.append(u"Graphics: {}".format(_to_str(ex)))

                try:
                    self._last_programmatic_sel_ids = frozenset(int(x) for x in ids)
                    sel_err = revit_io.select_elements(uidoc, ids, auto_zoom=auto_zoom)
                    if sel_err:
                        errors.append(u"Selection/Zoom: {}".format(_to_str(sel_err)))
                except Exception as ex:
                    errors.append(u"Selection/Zoom: {}".format(_to_str(ex)))

                def _ui_done():
                    self.vm.dimmed_ids = new_dimmed
                    if errors:
                        self.vm.StatusMessage = u" | ".join(errors)
                    elif ids:
                        self.vm.StatusMessage = u"Selected {} element(s).".format(len(ids))

                self._dispatch_ui(_ui_done)

            self._run_in_revit(_worker)
        except Exception as ex:
            self._safe_set_status(u"Grid selection failed: {}".format(ex))

    def on_tree_double_click(self, sender, e):
        try:
            if self.vm.SelectedTreeNode is None:
                return
            ids = self.vm.get_target_element_ids(
                grid_selected_items=[],
                tree_selected_node=self.vm.SelectedTreeNode,
            )
            if not ids:
                return

            def _worker():
                _doc, uidoc = self._get_active_doc_and_uidoc()
                if uidoc is not None:
                    revit_io.zoom_elements(uidoc, ids)

            self._run_in_revit(_worker)
        except Exception as ex:
            self._safe_set_status(u"Zoom failed: {}".format(ex))

    def on_grid_double_click(self, sender, e):
        try:
            selected_items = list(self.vm.SelectedGridItems or [])
            if not selected_items:
                return
            ids = self.vm.get_target_element_ids(
                grid_selected_items=selected_items,
                tree_selected_node=None,
            )
            if not ids:
                return

            def _worker():
                _doc, uidoc = self._get_active_doc_and_uidoc()
                if uidoc is not None:
                    revit_io.zoom_elements(uidoc, ids)

            self._run_in_revit(_worker)
        except Exception as ex:
            self._safe_set_status(u"Zoom failed: {}".format(ex))

    def on_dim_others_clicked(self, sender, e):
        try:
            dim_enabled = bool(self.vm.DimBackgroundEnabled)
            dim_transparency = int(self.vm.DimTransparency)
            rgb_map = dict(self.vm.persistent_rgb_map)
            focus_ids = self.vm.get_target_element_ids() if dim_enabled else []

            def _worker():
                doc, uidoc = self._get_active_doc_and_uidoc()
                if doc is None:
                    return

                cur_prev_dim = list(self.vm.dimmed_ids)
                err_msg = None
                try:
                    new_dimmed = revit_io.highlight_and_dim_selection(
                        doc,
                        uidoc,
                        focus_ids,
                        cur_prev_dim,
                        rgb_map,
                        dim_background=dim_enabled,
                        transparency=dim_transparency,
                    )
                    self.vm.dimmed_ids = new_dimmed
                    self._last_applied_dim_transparency = dim_transparency if (dim_enabled and focus_ids) else None
                except Exception as ex:
                    new_dimmed = list(cur_prev_dim)
                    err_msg = u"Dim background failed: {}".format(_to_str(ex))

                def _ui_done():
                    self.vm.dimmed_ids = new_dimmed
                    if err_msg:
                        self.vm.StatusMessage = err_msg

                self._dispatch_ui(_ui_done)

            self._run_in_revit(_worker)
        except Exception as ex:
            self._safe_set_status(u"Dim background failed: {}".format(ex))

    def on_dim_transparency_drag_start(self, sender, e):
        try:
            self._dragging_transparency_slider = True
        except Exception as ex:
            self._safe_set_status(u"Dim transparency failed: {}".format(ex))

    def on_dim_transparency_drag_end(self, sender, e):
        try:
            self._dragging_transparency_slider = False
            self._commit_dim_transparency()
        except Exception as ex:
            self._safe_set_status(u"Dim transparency failed: {}".format(ex))

    def on_dim_transparency_lost_capture(self, sender, e):
        try:
            if self._dragging_transparency_slider:
                self._dragging_transparency_slider = False
                self._commit_dim_transparency()
        except Exception as ex:
            self._safe_set_status(u"Dim transparency failed: {}".format(ex))

    def on_dim_transparency_key_up(self, sender, e):
        try:
            self._commit_dim_transparency()
        except Exception as ex:
            self._safe_set_status(u"Dim transparency failed: {}".format(ex))

    def _commit_dim_transparency(self):
        try:
            transparency = int(self.vm.DimTransparency)
            if not self.vm.DimBackgroundEnabled or transparency == self._last_applied_dim_transparency:
                return

            focus_ids = self.vm.get_target_element_ids()
            if not focus_ids:
                return

            rgb_map = dict(self.vm.persistent_rgb_map)

            def _worker():
                doc, uidoc = self._get_active_doc_and_uidoc()
                if doc is None:
                    return

                cur_prev_dim = list(self.vm.dimmed_ids)
                err_msg = None
                try:
                    new_dimmed = revit_io.highlight_and_dim_selection(
                        doc,
                        uidoc,
                        focus_ids,
                        cur_prev_dim,
                        rgb_map,
                        dim_background=True,
                        transparency=transparency,
                    )
                    self.vm.dimmed_ids = new_dimmed
                    self._last_applied_dim_transparency = transparency
                except Exception as ex:
                    new_dimmed = list(cur_prev_dim)
                    err_msg = u"Dim transparency failed: {}".format(_to_str(ex))

                def _ui_done():
                    self.vm.dimmed_ids = new_dimmed
                    if err_msg:
                        self.vm.StatusMessage = err_msg
                    else:
                        self.vm.StatusMessage = u"Dim transparency set to {}%.".format(transparency)

                self._dispatch_ui(_ui_done)

            self._run_in_revit(_worker)
        except Exception as ex:
            self._safe_set_status(u"Dim transparency failed: {}".format(ex))

    # ------------------------------------------------------------------
    # Colorization & View Isolation Actions
    # ------------------------------------------------------------------

    def _ask_hide_visible_filters(self, doc):
        visible_filters = revit_io.check_visible_view_filters(doc)
        if not visible_filters:
            return []
        if TaskDialog is not None and TaskDialogCommonButtons is not None and TaskDialogResult is not None:
            td = TaskDialog("Active View Filters Detected")
            td.MainInstruction = (
                "The active view has {} visible view filter(s) that may override element colors.".format(
                    len(visible_filters)
                )
            )
            td.MainContent = "Temporarily hide these view filters so element color overrides are visible?"
            td.CommonButtons = TaskDialogCommonButtons.Yes | TaskDialogCommonButtons.No
            if td.Show() == TaskDialogResult.Yes:
                return visible_filters
        return []

    def _record_disabled_filters(self, hide_filters):
        if not hide_filters:
            return
        existing = set(self.vm.disabled_filter_ids)
        for fid in hide_filters:
            if fid not in existing:
                self.vm.disabled_filter_ids.append(fid)
                existing.add(fid)

    def on_colorize_clicked(self, sender, e):
        try:
            target_ids = self.vm.get_target_element_ids()
            color_opt = self.vm.SelectedColorOption
            if not target_ids or color_opt is None:
                self.vm.StatusMessage = u"Select or check elements and choose a color first."
                return

            rgb = color_opt.RgbTuple
            rgb_by_id = dict((eid, rgb) for eid in target_ids)

            def _worker():
                doc, uidoc = self._get_active_doc_and_uidoc()
                if doc is None:
                    return
                hide_filters = self._ask_hide_visible_filters(doc)
                self._last_programmatic_sel_ids = frozenset()
                count = revit_io.colorize_elements(doc, uidoc, rgb_by_id, hide_filter_ids=hide_filters)

                def _ui_done():
                    self.vm.apply_color_map_updates(rgb_by_id)
                    self._record_disabled_filters(hide_filters)
                    self.vm.StatusMessage = u"Colorized {} element(s) with {}.".format(count, color_opt.Name)

                self._dispatch_ui(_ui_done)

            if not self._run_in_revit(_worker):
                self.vm.StatusMessage = u"Revit is busy; could not colorize elements."
        except Exception as ex:
            self._safe_set_status(u"Colorize failed: {}".format(ex))

    def on_auto_color_clicked(self, sender, e):
        try:
            target_nodes = self.vm.get_checked_type_nodes()
            if not target_nodes:
                target_nodes = list(self.vm._all_type_nodes)
            if not target_nodes:
                self.vm.StatusMessage = u"No element types available to auto-color."
                return

            palette = [opt.RgbTuple for opt in self.vm.ColorOptions]
            rgb_by_id = {}
            for idx, t_node in enumerate(target_nodes):
                if idx < len(palette):
                    rgb = palette[idx]
                else:
                    rgb = data_model.generate_distinct_rgb(idx)
                for inst in t_node.AllElements:
                    if inst.Id >= 0:
                        rgb_by_id[inst.Id] = rgb

            if not rgb_by_id:
                return

            def _worker():
                doc, uidoc = self._get_active_doc_and_uidoc()
                if doc is None:
                    return
                hide_filters = self._ask_hide_visible_filters(doc)
                self._last_programmatic_sel_ids = frozenset()
                count = revit_io.colorize_elements(doc, uidoc, rgb_by_id, hide_filter_ids=hide_filters)

                def _ui_done():
                    self.vm.apply_color_map_updates(rgb_by_id)
                    self._record_disabled_filters(hide_filters)
                    self.vm.StatusMessage = u"Auto-colored {} type(s) ({} element(s)).".format(
                        len(target_nodes), count
                    )

                self._dispatch_ui(_ui_done)

            if not self._run_in_revit(_worker):
                self.vm.StatusMessage = u"Revit is busy; could not auto-color types."
        except Exception as ex:
            self._safe_set_status(u"Auto-color failed: {}".format(ex))

    def on_reset_colors_clicked(self, sender, e):
        try:
            target_ids = self.vm.get_target_element_ids()
            if not target_ids:
                if not self.vm.persistent_rgb_map:
                    self.vm.StatusMessage = u"No applied colors to reset."
                    return
                if forms is not None and hasattr(forms, "alert"):
                    confirmed = forms.alert(
                        "Reset all {} tool-applied color override(s) in the active view?".format(
                            len(self.vm.persistent_rgb_map)
                        ),
                        yes=True,
                        no=True,
                    )
                    if not confirmed:
                        return
                target_ids = list(self.vm.persistent_rgb_map.keys())

            all_colored = set(self.vm.persistent_rgb_map.keys())
            restore_filters = (
                list(self.vm.disabled_filter_ids)
                if all_colored.issubset(set(target_ids))
                else []
            )

            def _worker():
                doc, uidoc = self._get_active_doc_and_uidoc()
                if doc is None:
                    return
                revit_io.reset_element_colors(doc, uidoc, target_ids, restore_filter_ids=restore_filters)

                def _ui_done():
                    self.vm.clear_color_map_updates(target_ids)
                    if restore_filters:
                        self.vm.disabled_filter_ids = []
                    self.vm.StatusMessage = u"Reset color overrides for {} element(s).".format(len(target_ids))

                self._dispatch_ui(_ui_done)

            if not self._run_in_revit(_worker):
                self.vm.StatusMessage = u"Revit is busy; could not reset colors."
        except Exception as ex:
            self._safe_set_status(u"Reset colors failed: {}".format(ex))

    def on_isolate_clicked(self, sender, e):
        try:
            if self.vm.IsIsolated:
                def _worker_unisolate():
                    doc, uidoc = self._get_active_doc_and_uidoc()
                    ok = revit_io.unisolate_elements(doc, uidoc) if doc is not None else False

                    def _ui_done():
                        self.vm.IsIsolated = False
                        self.vm.StatusMessage = (
                            u"Restored view isolation." if ok else u"Could not unisolate view."
                        )

                    self._dispatch_ui(_ui_done)

                self._run_in_revit(_worker_unisolate)
                return

            target_ids = self.vm.get_target_element_ids()
            if not target_ids:
                target_ids = [
                    int(el.get("id", -1))
                    for el in self.vm._filtered_elements
                    if int(el.get("id", -1)) >= 0
                ]
            if not target_ids:
                self.vm.StatusMessage = u"No elements to isolate."
                return

            def _worker_isolate():
                doc, uidoc = self._get_active_doc_and_uidoc()
                ok = revit_io.isolate_elements(doc, uidoc, target_ids) if doc is not None else False

                def _ui_done():
                    if ok:
                        self.vm.IsIsolated = True
                        self.vm.StatusMessage = u"Isolated {} element(s) in active view.".format(len(target_ids))
                    else:
                        self.vm.StatusMessage = u"Could not isolate elements."

                self._dispatch_ui(_ui_done)

            self._run_in_revit(_worker_isolate)
        except Exception as ex:
            self._safe_set_status(u"Isolate failed: {}".format(ex))

    # ------------------------------------------------------------------
    # Export, Clipboard, Settings & Window Controls
    # ------------------------------------------------------------------

    def on_export_csv_clicked(self, sender, e):
        try:
            rows = self.vm.build_csv_rows()
            if len(rows) <= 1:
                self.vm.StatusMessage = u"No rows to export."
                return

            if forms is None or not hasattr(forms, "save_file"):
                self.vm.StatusMessage = u"File save dialog unavailable."
                return

            dest_file = forms.save_file(file_ext="csv", default_name="Quantify_Export.csv")
            if not dest_file:
                return

            if sys.version_info[0] < 3:
                with open(dest_file, "wb") as f:
                    f.write("\xef\xbb\xbf")
                    writer = csv.writer(f)
                    for row in rows:
                        encoded_row = []
                        for cell in row:
                            if isinstance(cell, _STR_TYPES):
                                encoded_row.append(cell.encode("utf-8"))
                            else:
                                encoded_row.append(cell)
                        writer.writerow(encoded_row)
            else:
                with open(dest_file, "w", newline="", encoding="utf-8-sig") as f:
                    writer = csv.writer(f)
                    writer.writerows(rows)

            if hasattr(os, "startfile"):
                try:
                    os.startfile(dest_file)
                except Exception:
                    pass

            self.vm.StatusMessage = u"Exported {} row(s) to {}.".format(
                len(rows) - 1, os.path.basename(dest_file)
            )
        except Exception as ex:
            self._safe_set_status(u"CSV export failed: {}".format(ex))

    def _set_clipboard_text(self, text):
        if Clipboard is not None:
            try:
                Clipboard.SetText(_to_str(text))
                return True
            except Exception:
                pass
        if script is not None and hasattr(script, "clipboard_copy"):
            try:
                script.clipboard_copy(_to_str(text))
                return True
            except Exception:
                pass
        return False

    def on_copy_value_clicked(self, sender, e):
        try:
            text = u""
            grid_sel = list(self.vm.SelectedGridItems or [])
            if self.vm.HasSelectedGridSubtotal and len(grid_sel) > 1:
                text = self.vm.SelectedGridSubtotalText
            elif len(grid_sel) == 1:
                text = _to_str(getattr(grid_sel[0], "DisplayValue", u""))
            elif self.vm.SelectedTreeNode is not None:
                text = _to_str(getattr(self.vm.SelectedTreeNode, "DisplayValue", u""))

            if not text:
                self.vm.StatusMessage = u"Select a node or row to copy its value."
                return

            if self._set_clipboard_text(text):
                self.vm.StatusMessage = u"Copied '{}' to clipboard.".format(text)
            else:
                self.vm.StatusMessage = u"Clipboard unavailable."
        except Exception as ex:
            self._safe_set_status(u"Copy value failed: {}".format(ex))

    def on_copy_summary_clicked(self, sender, e):
        try:
            summary = self.vm.build_clipboard_summary()
            if not summary:
                return
            if self._set_clipboard_text(summary):
                self.vm.StatusMessage = u"Copied summary to clipboard."
            else:
                self.vm.StatusMessage = u"Clipboard unavailable."
        except Exception as ex:
            self._safe_set_status(u"Copy summary failed: {}".format(ex))

    def on_settings_clicked(self, sender, e):
        try:
            win = settings_logic.SettingsWindow(is_dark=self._resolved_is_dark, owner=self)
            if hasattr(win, "ShowDialog"):
                win.ShowDialog()
            if getattr(win, "Saved", False):
                self.vm.recalculate_all()
        except Exception as ex:
            self._safe_set_status(u"Settings failed: {}".format(ex))

    def on_theme_clicked(self, sender, e):
        try:
            self.vm.cycle_theme_mode()
            self.apply_theme()
            self._save_preferences(self.vm.export_preferences())
        except Exception as ex:
            self._safe_set_status(u"Theme change failed: {}".format(ex))

    def on_minimize_clicked(self, sender, e):
        try:
            if WindowState is not None:
                self.WindowState = WindowState.Minimized
        except Exception:
            pass

    def on_maximize_clicked(self, sender, e):
        try:
            if WindowState is not None:
                if self.WindowState == WindowState.Maximized:
                    self.WindowState = WindowState.Normal
                else:
                    self.WindowState = WindowState.Maximized
        except Exception:
            pass

    def on_close_clicked(self, sender, e):
        try:
            self.Close()
        except Exception:
            pass

    def on_window_state_changed(self, sender, e):
        try:
            if Thickness is None or WindowState is None:
                return
            if hasattr(self, "RootBorder") and self.RootBorder is not None:
                if self.WindowState == WindowState.Maximized:
                    self.RootBorder.Padding = Thickness(6)
                else:
                    self.RootBorder.Padding = Thickness(0)
        except Exception:
            pass

    def on_window_closed(self, sender, e):
        try:
            self._closing = True

            try:
                self._detach_revit_theme_listener()
            except Exception:
                pass

            try:
                dim_ids = list(self.vm.dimmed_ids)
                rgb_map = dict(self.vm.persistent_rgb_map)
                was_isolated = bool(self.vm.IsIsolated)
                if dim_ids or was_isolated:
                    def _cleanup():
                        try:
                            doc, uidoc = self._get_active_doc_and_uidoc()
                            if doc is None:
                                return
                            if dim_ids:
                                revit_io.restore_dim_background(doc, uidoc, dim_ids, rgb_map)
                            if was_isolated:
                                revit_io.unisolate_elements(doc, uidoc)
                        except Exception:
                            pass

                    self._run_in_revit(_cleanup)
            except Exception:
                pass

            if events is not None:
                try:
                    if self._exec_id is not None and hasattr(events, "delayed_unregister_exec_handlers"):
                        events.delayed_unregister_exec_handlers(self._exec_id)
                    elif hasattr(events, "stop_events"):
                        events.stop_events()
                except Exception:
                    pass

            try:
                self._save_preferences(self.vm.export_preferences())
            except Exception:
                pass

            try:
                self._save_window_bounds()
            except Exception:
                pass

            if script is not None and hasattr(script, "set_envvar"):
                try:
                    script.set_envvar(ENVVAR_WINDOW_KEY, None)
                except Exception:
                    pass
        except Exception:
            pass
