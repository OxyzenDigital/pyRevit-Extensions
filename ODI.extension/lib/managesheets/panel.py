# -*- coding: utf-8 -*-
"""
Controller / Window for Manage Sheets v5.0 (NCS / AIA Deterministic Sheet Aligner).

IronPython 2.7 + CPython 3 compatible (with graceful guards for non-Revit tests).
"""

import os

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
    from System.Windows import SystemColors, Thickness, WindowState
    from System.Windows.Data import CollectionViewSource, PropertyGroupDescription
    from System.Windows.Media import BrushConverter
    _HAS_WPF = True
except Exception:
    System = None
    SystemColors = None
    Thickness = None
    WindowState = None
    CollectionViewSource = None
    PropertyGroupDescription = None
    BrushConverter = None
    _HAS_WPF = False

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
except Exception:
    try:
        from managesheets import data_model
        from managesheets import revit_io
    except Exception:
        import data_model
        import revit_io


ENVVAR_WINDOW_KEY = "ODI_MANAGESHEETS_WINDOW"
CONFIG_SECTION = "ODI_ManageSheets"
WINDOW_POS_KEY = "ODI_ManageSheets"

_WPFWindowBase = forms.WPFWindow if (forms is not None and hasattr(forms, "WPFWindow")) else object


def _to_str(val):
    if val is None:
        return u""
    if isinstance(val, _STR_TYPES):
        return val
    try:
        return unicode(val)
    except NameError:
        return str(val)


def is_dark_theme():
    """Return True if Revit's active UI theme is Dark; safe False fallback outside Revit."""
    try:
        from Autodesk.Revit.UI import UIThemeManager, UITheme
        return UIThemeManager.CurrentTheme == UITheme.Dark
    except Exception:
        return False


class ManageSheetsPanel(_WPFWindowBase):
    """Modeless WPF controller for Manage Sheets v5.0."""

    def __init__(self):
        xaml_path = os.path.join(os.path.dirname(__file__), "ui.xaml")
        if _WPFWindowBase is not object:
            forms.WPFWindow.__init__(self, xaml_path, handle_esc=False, set_owner=True)

        self._output = None
        if script is not None:
            try:
                self._output = script.get_output()
            except Exception:
                self._output = None

        self._active_tree_node = None
        self._sheets_view = None
        self._closing = False
        self._exec_id = getattr(EXEC_PARAMS, "exec_id", None) if EXEC_PARAMS is not None else None

        self.apply_theme()

        self.vm = data_model.ManageSheetsViewModel(
            on_filter_changed=self.refresh_collection_view,
            on_prefs_changed=self._save_preferences,
            on_apply=self.on_apply,
            on_reload=self.on_reload,
            on_grab_selection=self.on_grab_selection,
            on_open_sheet=self.on_open_sheet,
            on_print_report=self.on_print_report,
            get_visible_sheets=self._get_visible_sheets,
        )
        self.vm.apply_preferences(self._load_preferences())
        self.DataContext = self.vm

        self._wire_ui_events()
        self._restore_window_bounds()
        self.load_from_revit()

    # ------------------------------------------------------------------
    # Initialization & Theming
    # ------------------------------------------------------------------

    def _wire_ui_events(self):
        try:
            if hasattr(self, "Btn_Minimize") and self.Btn_Minimize is not None:
                self.Btn_Minimize.Click += self.on_minimize_clicked
            if hasattr(self, "Btn_Maximize") and self.Btn_Maximize is not None:
                self.Btn_Maximize.Click += self.on_maximize_clicked
            if hasattr(self, "Btn_Close") and self.Btn_Close is not None:
                self.Btn_Close.Click += self.on_close_clicked
            if hasattr(self, "CollectionsTree") and self.CollectionsTree is not None:
                self.CollectionsTree.SelectedItemChanged += self.on_tree_selection_changed
            if hasattr(self, "SheetsGrid") and self.SheetsGrid is not None:
                self._setup_collection_view()
            if hasattr(self, "StateChanged"):
                self.StateChanged += self.on_window_state_changed
            if hasattr(self, "Closed"):
                self.Closed += self.on_window_closed
        except Exception:
            pass

    def apply_theme(self):
        """Apply AGENTS.md Semantic Brush Dictionary + DataGrid SystemColors overrides."""
        if BrushConverter is None or not hasattr(self, "Resources"):
            return

        bc = BrushConverter()
        if is_dark_theme():
            colors = {
                "WindowBrush": "#1F2937",
                "ToolbarBrush": "#1F2937",
                "ControlBrush": "#111827",
                "FooterBrush": "#111827",
                "AltRowBrush": "#1F2937",
                "TextBrush": "#F9FAFB",
                "TextLightBrush": "#9CA3AF",
                "BorderBrush": "#4B5563",
                "ButtonBrush": "#374151",
                "HoverBrush": "#374151",
                "AccentBrush": "#3B82F6",
                "OnAccentTextBrush": "#FFFFFF",
                "SelectionBrush": "#1E3A8A",
                "SelectionBorderBrush": "#3B82F6",
                "SelectionTextBrush": "White",
                "InactiveSelectionBrush": "#374151",
                "CardBrush": "#374151",
                "CardBorderBrush": "#4B5563",
                "CardTextBrush": "#FFFFFF",
                "CardSubTextBrush": "#D1D5DB",
                "CardLabelBrush": "#9CA3AF",
                "CardValueBrush": "#FFFFFF",
                "CardAccentBrush": "#60A5FA",
                "SuccessBrush": "#064E3B",
                "SuccessTextBrush": "#6EE7B7",
                "UpdateBrush": "#78350F",
                "UpdateTextBrush": "#FDE047",
                "ErrorBrush": "#7F1D1D",
                "ErrorTextBrush": "#FECACA",
            }
        else:
            colors = {
                "WindowBrush": "#F3F3F3",
                "ToolbarBrush": "#EBF4FA",
                "ControlBrush": "#FFFFFF",
                "FooterBrush": "#EFEFEF",
                "AltRowBrush": "#FAFAFA",
                "TextBrush": "#333333",
                "TextLightBrush": "#888888",
                "BorderBrush": "#CCCCCC",
                "ButtonBrush": "#DDDDDD",
                "HoverBrush": "#E5E5E5",
                "AccentBrush": "#0078D7",
                "OnAccentTextBrush": "#FFFFFF",
                "SelectionBrush": "#CCE8FF",
                "SelectionBorderBrush": "#0078D7",
                "SelectionTextBrush": "Black",
                "InactiveSelectionBrush": "#E0E0E0",
                "CardBrush": "#FFFFFF",
                "CardBorderBrush": "#DCDCDC",
                "CardTextBrush": "#000000",
                "CardSubTextBrush": "#666666",
                "CardLabelBrush": "#888888",
                "CardValueBrush": "#000000",
                "CardAccentBrush": "#0078D7",
                "SuccessBrush": "#DCFCE7",
                "SuccessTextBrush": "#166534",
                "UpdateBrush": "#FEF3C7",
                "UpdateTextBrush": "#92400E",
                "ErrorBrush": "#FEE2E2",
                "ErrorTextBrush": "#991B1B",
            }

        for key, hex_val in colors.items():
            brush = bc.ConvertFromString(hex_val)
            self.Resources[key] = brush

        if SystemColors is not None:
            self.Resources[SystemColors.HighlightBrushKey] = bc.ConvertFromString(colors["SelectionBrush"])
            self.Resources[SystemColors.HighlightTextBrushKey] = bc.ConvertFromString(colors["SelectionTextBrush"])
            self.Resources[SystemColors.InactiveSelectionHighlightBrushKey] = bc.ConvertFromString(
                colors["InactiveSelectionBrush"]
            )
            self.Resources[SystemColors.InactiveSelectionHighlightTextBrushKey] = bc.ConvertFromString(
                colors["TextBrush"]
            )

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
            return {
                "number_format": cfg.get_option("number_format", None),
                "auto_sequence": cfg.get_option("auto_sequence", True),
                "name_order": cfg.get_option("name_order", None),
                "case_mode": cfg.get_option("case_mode", None),
                "view_sync": cfg.get_option("view_sync", None),
            }
        except Exception:
            return {}

    def _save_preferences(self, prefs):
        if script is None or not prefs:
            return
        try:
            cfg = script.get_config(CONFIG_SECTION)
            for k, v in prefs.items():
                if hasattr(cfg, "set_option"):
                    cfg.set_option(k, v)
                else:
                    setattr(cfg, k, v)
            script.save_config()
        except Exception:
            pass

    # ------------------------------------------------------------------
    # ICollectionView Grouping & Non-Destructive Filtering
    # ------------------------------------------------------------------

    def _setup_collection_view(self):
        if CollectionViewSource is None or PropertyGroupDescription is None:
            return
        try:
            view = CollectionViewSource.GetDefaultView(self.vm.Sheets)
            if view is None:
                return
            view.GroupDescriptions.Clear()
            view.GroupDescriptions.Add(PropertyGroupDescription("SheetCollection"))
            if System is not None and hasattr(System, "Predicate"):
                view.Filter = System.Predicate[object](self._filter_sheet_predicate)
            self._sheets_view = view
        except Exception:
            self._sheets_view = None

    def _filter_sheet_predicate(self, item):
        if item is None:
            return False

        # 1. Scope filter
        if self.vm.ScopeIsSelection:
            if item.ElementIdInt not in self.vm.SelectedRevitSheetIds:
                return False

        # 2. Collection / Discipline Tree filter
        node = self._active_tree_node
        if node is not None:
            ntype = getattr(node, "NodeType", u"All")
            ntag = getattr(node, "Tag", None)
            if ntype == u"Collection" and ntag:
                if item.SheetCollection != ntag:
                    return False
            elif ntype == u"Discipline" and isinstance(ntag, tuple) and len(ntag) == 2:
                if (item.SheetCollection, item.DisciplineCode) != ntag:
                    return False

        # 3. Changed Only filter
        if self.vm.ShowChangedOnly:
            if not (item.HasAnyChange or item.HasConflict):
                return False

        # 4. Search text filter
        q = _to_str(self.vm.SearchText).strip().lower()
        if q:
            haystack = u" ".join([
                item.OriginalNumber,
                item.OriginalName,
                item.ProposedNumber,
                item.ProposedName,
                item.SheetCollection,
                item.DetectedLevel,
                item.SelectedDiscipline,
                item.PrimaryViewSummary,
            ]).lower()
            if q not in haystack:
                return False

        return True

    def refresh_collection_view(self):
        if self._sheets_view is None and hasattr(self, "SheetsGrid"):
            self._setup_collection_view()
        if self._sheets_view is not None:
            try:
                self._sheets_view.Refresh()
            except Exception:
                pass

    def _get_visible_sheets(self):
        if self._sheets_view is not None:
            try:
                return [s for s in self._sheets_view]
            except Exception:
                pass
        return [s for s in self.vm.Sheets if self._filter_sheet_predicate(s)]

    # ------------------------------------------------------------------
    # Revit Context & Dispatch Helpers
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

    def _get_active_doc_and_uidoc(self):
        if HOST_APP is None:
            return None, None
        doc = getattr(HOST_APP, "doc", None)
        uidoc = getattr(HOST_APP, "uidoc", None)
        return doc, uidoc

    # ------------------------------------------------------------------
    # Data Loading & Actions
    # ------------------------------------------------------------------

    def load_from_revit(self, preserve_scope=False):
        doc, uidoc = self._get_active_doc_and_uidoc()
        if doc is None:
            self.vm.DocumentStaleVisible = True
            self.vm.DocumentStaleMessage = u"No active Revit project document."
            self.vm.StatusMessage = u"No active Revit document."
            return
        harvest = revit_io.harvest_model(doc, uidoc)
        self.vm.load_harvest_data(harvest, preserve_scope=preserve_scope)
        self._active_tree_node = None
        self.refresh_collection_view()

    def on_reload(self):
        def _worker():
            doc, uidoc = self._get_active_doc_and_uidoc()
            if doc is None:
                self._dispatch_ui(lambda: setattr(self.vm, "StatusMessage", u"No active Revit document."))
                return
            harvest = revit_io.harvest_model(doc, uidoc)

            def _ui_done():
                self.vm.load_harvest_data(harvest, preserve_scope=True)
                self._active_tree_node = None
                self.refresh_collection_view()

            self._dispatch_ui(_ui_done)

        if not self._run_in_revit(_worker):
            self.vm.StatusMessage = u"Revit is busy; could not queue reload."

    def on_grab_selection(self):
        def _worker():
            doc, uidoc = self._get_active_doc_and_uidoc()
            if doc is None or uidoc is None:
                return
            harvest = revit_io.harvest_model(doc, uidoc)
            sel_ids = harvest.get("selected_sheet_ids") or []
            doc_key = harvest.get("doc_key", "")

            def _ui_done():
                if self.vm.DocKey and doc_key != self.vm.DocKey:
                    self.vm.load_harvest_data(harvest, preserve_scope=False)
                else:
                    self.vm.update_revit_selection(sel_ids)
                self.vm.StatusMessage = u"Grabbed {} selected sheet(s) from Revit.".format(len(sel_ids))

            self._dispatch_ui(_ui_done)

        self._run_in_revit(_worker)

    def on_open_sheet(self, sheet_item):
        if sheet_item is None:
            return
        sid = sheet_item.ElementIdInt

        def _worker():
            doc, uidoc = self._get_active_doc_and_uidoc()
            if doc is None or uidoc is None:
                return
            ok = revit_io.open_sheet_in_revit(uidoc, doc, sid)

            def _ui_done():
                if ok:
                    self.vm.StatusMessage = u"Activated sheet '{}' in Revit.".format(sheet_item.OriginalNumber)
                else:
                    self.vm.StatusMessage = u"Could not activate sheet '{}'.".format(sheet_item.OriginalNumber)

            self._dispatch_ui(_ui_done)

        self._run_in_revit(_worker)

    def on_apply(self):
        ops = self.vm.get_staged_ops()
        if not ops:
            self.vm.StatusMessage = u"No checked changes to apply."
            return
        if self.vm.HasConflicts:
            self.vm.StatusMessage = u"Resolve conflicts before applying."
            return

        expected_doc_key = self.vm.DocKey
        self.vm.IsBusy = True
        self.vm.StatusMessage = u"Applying {} sheet update(s) to Revit...".format(len(ops))

        def _worker():
            doc, uidoc = self._get_active_doc_and_uidoc()
            if doc is None:
                def _no_doc():
                    self.vm.IsBusy = False
                    self.vm.StatusMessage = u"Apply aborted: no active Revit document."
                self._dispatch_ui(_no_doc)
                return

            live_key = revit_io._compute_doc_key(
                getattr(doc, "Title", u""),
                getattr(doc, "PathName", u""),
            )
            if expected_doc_key and live_key != expected_doc_key:
                def _stale():
                    self.vm.IsBusy = False
                    self.vm.DocumentStaleVisible = True
                    self.vm.DocumentStaleMessage = (
                        u"Active Revit document changed to '{}'. Reload before applying.".format(
                            getattr(doc, "Title", u"Untitled")
                        )
                    )
                    self.vm.StatusMessage = u"Apply cancelled: active document changed."
                self._dispatch_ui(_stale)
                return

            res = revit_io.apply_changes(doc, ops)
            fresh = revit_io.harvest_model(doc, uidoc)

            def _ui_done():
                self.vm.load_harvest_data(fresh, preserve_scope=True)
                self._active_tree_node = None
                self.refresh_collection_view()
                self.vm.IsBusy = False

                errors = res.get("errors") or []
                parked = res.get("auto_parked") or []
                s_cnt = int(res.get("sheets_updated", 0))
                v_cnt = int(res.get("views_updated", 0))
                if errors:
                    self.vm.StatusMessage = u"Applied with errors: {}".format(u"; ".join(errors[:2]))
                elif parked:
                    self.vm.StatusMessage = u"Updated {} sheet(s), {} view(s); auto-parked {} blocker(s).".format(
                        s_cnt, v_cnt, len(parked)
                    )
                else:
                    self.vm.StatusMessage = u"Applied: {} sheet(s) and {} view(s) updated.".format(s_cnt, v_cnt)

            self._dispatch_ui(_ui_done)

        if not self._run_in_revit(_worker):
            self.vm.IsBusy = False
            self.vm.StatusMessage = u"Revit is busy; could not queue Apply."

    def on_print_report(self):
        md = self.vm.build_markdown_report()
        if self._output is not None:
            try:
                self._output.print_md(md)
                self.vm.StatusMessage = u"Printed alignment report to pyRevit output."
                return
            except Exception:
                pass
        self.vm.StatusMessage = u"Report generated ({} chars).".format(len(md))

    # ------------------------------------------------------------------
    # Revit Background Events & UI Event Handlers
    # ------------------------------------------------------------------

    def on_revit_context_changed(self, sender, args):
        """Called by pyrevit.revit.events on 'view-activated' and 'doc-closed'."""
        self._dispatch_ui(lambda: self._handle_revit_context_changed(sender, args))

    def _handle_revit_context_changed(self, _sender, _args):
        if self._closing:
            return
        doc, _uidoc = self._get_active_doc_and_uidoc()
        if doc is None:
            self.vm.DocumentStaleVisible = True
            self.vm.DocumentStaleMessage = u"Active document was closed. Open a project and click Reload."
            return

        live_title = _to_str(getattr(doc, "Title", u"Untitled"))
        live_path = _to_str(getattr(doc, "PathName", u""))
        live_key = revit_io._compute_doc_key(live_title, live_path)

        if self.vm.DocKey and live_key == self.vm.DocKey:
            return

        if not self.vm.has_manual_edits():
            self.load_from_revit(preserve_scope=False)
        else:
            self.vm.DocumentStaleVisible = True
            self.vm.DocumentStaleMessage = (
                u"Active Revit document switched to '{}' while you have manual edits. "
                u"Click Reload to sync before applying."
            ).format(live_title)

    def on_tree_selection_changed(self, sender, e):
        new_val = getattr(e, "NewValue", None)
        if new_val is not None:
            self._active_tree_node = new_val
            self.refresh_collection_view()

    def on_minimize_clicked(self, sender, e):
        if WindowState is not None:
            self.WindowState = WindowState.Minimized

    def on_maximize_clicked(self, sender, e):
        if WindowState is not None:
            if self.WindowState == WindowState.Maximized:
                self.WindowState = WindowState.Normal
            else:
                self.WindowState = WindowState.Maximized

    def on_close_clicked(self, sender, e):
        self.Close()

    def on_window_state_changed(self, sender, e):
        if Thickness is None or WindowState is None:
            return
        if hasattr(self, "RootBorder") and self.RootBorder is not None:
            if self.WindowState == WindowState.Maximized:
                self.RootBorder.Padding = Thickness(6)
            else:
                self.RootBorder.Padding = Thickness(0)

    def on_window_closed(self, sender, e):
        self._closing = True
        if events is not None:
            try:
                if self._exec_id is not None and hasattr(events, "delayed_unregister_exec_handlers"):
                    events.delayed_unregister_exec_handlers(self._exec_id)
                elif hasattr(events, "stop_events"):
                    events.stop_events()
            except Exception:
                pass

        self._save_preferences(self.vm.export_preferences())
        self._save_window_bounds()

        if script is not None and hasattr(script, "set_envvar"):
            try:
                script.set_envvar(ENVVAR_WINDOW_KEY, None)
            except Exception:
                pass
