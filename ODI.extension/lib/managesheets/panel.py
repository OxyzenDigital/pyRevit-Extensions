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
    from System.Windows.Controls import TextBlock
    from System.Windows.Data import CollectionViewSource, PropertyGroupDescription
    _HAS_WPF = True
except Exception:
    System = None
    TextBlock = None
    CollectionViewSource = None
    PropertyGroupDescription = None
    _HAS_WPF = False

try:
    from odishared.ui import theme
except Exception:                      # CPython checks (dev_tools/verify_managesheets.py): no WPF
    theme = None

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
        self._saying = False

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
        try:
            self.vm.add_PropertyChanged(self._on_vm_changed)
        except Exception:
            pass

        self._wire_ui_events()
        self._restore_window_bounds()
        self.load_from_revit()

    # ------------------------------------------------------------------
    # Initialization & Theming
    # ------------------------------------------------------------------

    def _wire_ui_events(self):
        try:
            if hasattr(self, "Btn_Close") and self.Btn_Close is not None:
                self.Btn_Close.Click += self.on_close_clicked
            if hasattr(self, "CollectionsTree") and self.CollectionsTree is not None:
                self.CollectionsTree.SelectedItemChanged += self.on_tree_selection_changed
            if hasattr(self, "SheetsGrid") and self.SheetsGrid is not None:
                self._setup_collection_view()
            if hasattr(self, "Closed"):
                self.Closed += self.on_window_closed
        except Exception:
            pass

    def apply_theme(self):
        """The ODI look (odishared.ui.theme): kit brushes and styles, light or dark as Revit."""
        if theme is None or not hasattr(self, "Resources"):
            return
        theme.apply(self)

    def say(self, text, sev=None):
        """The status line, coloured by severity ("fail" | "warn" | "ok" | "info"); plain for None."""
        self._saying = True
        try:
            self.vm.StatusMessage = text
        finally:
            self._saying = False
        self._colour_status(sev)

    def _colour_status(self, sev):
        txt = getattr(self, "Txt_Status", None)
        if txt is None or TextBlock is None:
            return
        try:
            if sev is None or theme is None:
                txt.ClearValue(TextBlock.ForegroundProperty)
            else:
                txt.Foreground = theme.sev_brush(sev, theme.is_dark(self))
        except Exception:
            pass

    def _on_vm_changed(self, sender, args):
        # a status set without say() (the view model's own messages) drops the colour of the last one
        if getattr(args, "PropertyName", None) == "StatusMessage" and not self._saying:
            self._colour_status(None)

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
            self.vm.DocumentStaleMessage = u"! No Revit project is open."
            self.say(u"No Revit project is open.", "warn")
            return
        harvest = revit_io.harvest_model(doc, uidoc)
        self.vm.load_harvest_data(harvest, preserve_scope=preserve_scope)
        self._active_tree_node = None
        self.refresh_collection_view()

    def on_reload(self):
        def _worker():
            doc, uidoc = self._get_active_doc_and_uidoc()
            if doc is None:
                self._dispatch_ui(lambda: self.say(u"No Revit project is open.", "warn"))
                return
            harvest = revit_io.harvest_model(doc, uidoc)

            def _ui_done():
                self.vm.load_harvest_data(harvest, preserve_scope=True)
                self._active_tree_node = None
                self.refresh_collection_view()

            self._dispatch_ui(_ui_done)

        if not self._run_in_revit(_worker):
            self.say(u"Revit is busy. Try Reload again.", "warn")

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
                self.say(u"Scope: {} sheet(s) selected in Revit.".format(len(sel_ids)))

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
                    self.say(u"Opened sheet {} in Revit.".format(sheet_item.OriginalNumber))
                else:
                    self.say(u"Could not open sheet {} in Revit.".format(sheet_item.OriginalNumber), "fail")

            self._dispatch_ui(_ui_done)

        self._run_in_revit(_worker)

    def on_apply(self):
        ops = self.vm.get_staged_ops()
        if not ops:
            self.say(u"Nothing to apply: no included sheet has a change.", "info")
            return
        if self.vm.HasConflicts:
            self.say(u"Fix the sheets marked To fix before applying.", "fail")
            return

        expected_doc_key = self.vm.DocKey
        self.vm.IsBusy = True
        self.say(u"Applying {} sheet change(s) to Revit...".format(len(ops)))

        def _worker():
            doc, uidoc = self._get_active_doc_and_uidoc()
            if doc is None:
                def _no_doc():
                    self.vm.IsBusy = False
                    self.say(u"Nothing applied: no Revit project is open.", "fail")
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
                        u"! The active project is now '{}'. Click Reload before applying.".format(
                            getattr(doc, "Title", u"Untitled")
                        )
                    )
                    self.say(u"Nothing applied: the active project changed. Reload first.", "warn")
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
                    self.say(u"Revit refused: {}".format(u"; ".join(errors[:2])), "fail")
                elif parked:
                    self.say(u"Updated {} sheet(s) and {} view(s); moved {} sheet(s) in the way aside first.".format(
                        s_cnt, v_cnt, len(parked)
                    ), "ok")
                else:
                    self.say(u"Updated {} sheet(s) and {} view(s).".format(s_cnt, v_cnt), "ok")

            self._dispatch_ui(_ui_done)

        if not self._run_in_revit(_worker):
            self.vm.IsBusy = False
            self.say(u"Revit is busy. Nothing applied; try again.", "warn")

    def on_print_report(self):
        md = self.vm.build_markdown_report()
        if self._output is not None:
            try:
                self._output.print_md(md)
                self.say(u"Report written to the pyRevit output window.")
                return
            except Exception:
                pass
        self.say(u"Report made ({} characters), but there is no output window to show it.".format(len(md)), "warn")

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
            self.vm.DocumentStaleMessage = u"! The project was closed. Open a project and click Reload."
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
                u"! The active project is now '{}' and you have edits here. "
                u"Click Reload before applying."
            ).format(live_title)

    def on_tree_selection_changed(self, sender, e):
        new_val = getattr(e, "NewValue", None)
        if new_val is not None:
            self._active_tree_node = new_val
            self.refresh_collection_view()

    def on_close_clicked(self, sender, e):
        self.Close()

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
