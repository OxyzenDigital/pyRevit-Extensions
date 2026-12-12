# -*- coding: utf-8 -*-
"""
Modeless window for Unhide Items: wires ui.xaml to the view model and sends
every Revit call through events.execute_in_revit_context.
"""

import os
import time

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System import Action, TimeSpan
from System.Windows import WindowState
from System.Windows.Input import Key, Keyboard, ModifierKeys
from System.Windows.Threading import DispatcherTimer

from pyrevit import EXEC_PARAMS, HOST_APP, forms, script
from pyrevit.revit import events

import odi_theme
from odishared.ui import theme
from hiddenitems import data_model, revit_io


ENVVAR_KEY = "ODI_UNHIDEITEMS_WINDOW"
CONFIG_SECTION = "ODI_UnhideItems"

# a scan slower than this is not repeated by itself when the view changes
AUTO_SCAN_LIMIT_S = 3.0


class UnhideItemsPanel(forms.WPFWindow):
    def apply_contrast_foregrounds(self):
        """Off: pyRevit would fix black text on our brushes before the dark theme is applied."""

    def __init__(self):
        xaml = os.path.join(os.path.dirname(__file__), "ui.xaml")
        forms.WPFWindow.__init__(self, xaml, handle_esc=False, set_owner=True)
        self._closing = False
        self._exec_id = EXEC_PARAMS.exec_id
        self._scan_key = None
        self._scan_seconds = 0.0
        self._own_change = False
        self._stale = False
        # (document, view id) where this window switched reveal mode on
        self._revealed = None

        self.vm = data_model.HiddenItemsViewModel()
        self._load_options()
        theme.apply(self)
        self._theme_handler = odi_theme.attach_revit_theme_listener(
            HOST_APP, self._on_ui, self._on_theme_changed)
        self.DataContext = self.vm
        self._search_timer = self._make_timer(200, self._apply_search)
        self._rescan_timer = self._make_timer(600, self._auto_rescan)
        self._wire()
        script.restore_window_position(self, CONFIG_SECTION)
        self._scan()

    # -- setup -------------------------------------------------------------

    def _make_timer(self, milliseconds, action):
        timer = DispatcherTimer()
        timer.Interval = TimeSpan.FromMilliseconds(milliseconds)

        def tick(sender, args):
            timer.Stop()
            if not self._closing:
                action()

        timer.Tick += tick
        return timer

    def _wire(self):
        self.Btn_Close.Click += self.on_close
        self.Btn_Refresh.Click += self.on_refresh
        self.Btn_ClearSearch.Click += self.on_clear_search
        self.Txt_Search.TextChanged += self.on_search_changed
        self.Btn_SelectAll.Click += lambda s, e: self.vm.set_all_checked(True)
        self.Btn_DeselectAll.Click += lambda s, e: self.vm.set_all_checked(False)
        self.Btn_ExpandAll.Click += lambda s, e: self.vm.set_all_expanded(True)
        self.Btn_CollapseAll.Click += lambda s, e: self.vm.set_all_expanded(False)
        self.Btn_Reveal.Click += self.on_reveal
        self.Btn_Find.Click += self.on_find
        self.Btn_ResetTemp.Click += self.on_reset_temp
        self.Btn_Unhide.Click += self.on_unhide
        self.Tree.MouseDoubleClick += self.on_tree_double_click
        self.Tree.PreviewKeyDown += self.on_tree_key
        self.PreviewKeyDown += self.on_window_key
        self.StateChanged += self.on_state_changed
        self.Closed += self.on_closed
        self.vm.add_PropertyChanged(self._on_vm_changed)

    def say(self, text, sev=None):
        """A status line coloured by its severity (odishared.ui.severity); plain for anything else."""
        self._saying = True
        try:
            self.vm.StatusMessage = text
        finally:
            self._saying = False
        if sev is None:
            self.Txt_Status.ClearValue(self.Txt_Status.ForegroundProperty)
        else:
            self.Txt_Status.Foreground = theme.sev_brush(sev, theme.is_dark(self))

    def _on_vm_changed(self, sender, args):
        # a status set without say() drops the colour of the last one
        if args.PropertyName == "StatusMessage" and not getattr(self, "_saying", False):
            self.Txt_Status.ClearValue(self.Txt_Status.ForegroundProperty)

    def _load_options(self):
        config = script.get_config(CONFIG_SECTION)
        self.vm.WithCategories = config.get_option("with_categories", False)
        self.vm.SelectAfter = config.get_option("select_after", True)

    def _save_options(self):
        config = script.get_config(CONFIG_SECTION)
        config.with_categories = self.vm.WithCategories
        config.select_after = self.vm.SelectAfter
        script.save_config()

    def _on_theme_changed(self):
        theme.apply(self)

    # -- threads -----------------------------------------------------------

    def _on_ui(self, action):
        if self._closing:
            return
        if self.Dispatcher.CheckAccess():
            action()
        else:
            self.Dispatcher.BeginInvoke(Action(action))

    def _in_revit(self, action):
        """Run action(uidoc, doc, view) once Revit is idle, errors to the status bar."""
        def run():
            if self._closing:
                return
            try:
                uidoc = HOST_APP.uidoc
                doc = uidoc.Document if uidoc is not None else None
                action(uidoc, doc, revit_io.active_view(uidoc))
            except Exception as ex:
                self.say(u"Revit refused: {}".format(ex), "fail")
            finally:
                self.vm.Busy = False

        self.vm.Busy = True
        if not events.execute_in_revit_context(run):
            self.vm.Busy = False
            self.say(u"Revit is busy. Try again.", "warn")

    def _change(self, action):
        """Like _in_revit, for actions on the listed view.

        action returns the status text; it updates the list itself.
        """
        def run(uidoc, doc, view):
            if view is None or revit_io.view_key(doc, view) != self._scan_key:
                self._scan()
                self.say(u"The active view changed, so nothing was done. List updated.", "warn")
                return
            self._own_change = True
            try:
                message = action(uidoc, doc, view)
            finally:
                self._own_change = False
            self.vm.set_modes(revit_io.view_modes(view))
            self.vm.StatusMessage = message

        self._in_revit(run)

    # -- scanning ----------------------------------------------------------

    def _scan(self):
        """Needs Revit API context."""
        self._rescan_timer.Stop()
        self._stale = False
        started = time.time()
        uidoc = HOST_APP.uidoc
        doc = uidoc.Document if uidoc is not None else None
        view = revit_io.active_view(uidoc)
        self._view_id = view.Id if view is not None else None
        scan = revit_io.scan_view(doc, view)
        self._scan_seconds = time.time() - started
        same_view = scan["key"] == self._scan_key
        self._scan_key = scan["key"]
        self.vm.load(scan, keep_checks=same_view)
        self.vm.StatusMessage = u""

    def _auto_rescan(self):
        if self.WindowState == WindowState.Minimized:
            self._stale = True
        elif self._scan_seconds > AUTO_SCAN_LIMIT_S:
            self.vm.StatusMessage = u"The view changed. Press Refresh to update the list."
        else:
            self._in_revit(lambda uidoc, doc, view: self._scan())

    def _schedule_rescan(self):
        self._rescan_timer.Stop()
        self._rescan_timer.Start()

    def on_state_changed(self, sender, args):
        if self._stale and self.WindowState != WindowState.Minimized:
            self._schedule_rescan()

    def on_view_activated(self, sender, args):
        self._on_ui(self._schedule_rescan)

    def on_doc_changed(self, sender, args):
        """Follow hide, unhide and undo done in Revit while the window is open."""
        try:
            if self._closing or self._own_change or self._scan_key is None:
                return
            # runs after every edit in Revit: no loop over the changed elements
            if (args.GetModifiedElementIds().Contains(self._view_id)
                    or args.GetTransactionNames().Contains("Unhide Items")):
                self._on_ui(self._schedule_rescan)
        except Exception:
            # an error raised here would surface as a failure of the user's own edit
            pass

    # -- window handlers -----------------------------------------------------

    def on_minimize(self, sender, args):
        self.WindowState = WindowState.Minimized

    def on_close(self, sender, args):
        self.Close()

    def on_refresh(self, sender, args):
        def run(uidoc, doc, view):
            self._scan()
            self.vm.StatusMessage = u"List updated."
        self._in_revit(run)

    def on_search_changed(self, sender, args):
        self._search_timer.Stop()
        self._search_timer.Start()

    def _apply_search(self):
        self.vm.SearchText = self.Txt_Search.Text

    def on_clear_search(self, sender, args):
        self.Txt_Search.Text = ""
        self._search_timer.Stop()
        self._apply_search()
        self.Txt_Search.Focus()

    def on_window_key(self, sender, args):
        if args.Key == Key.F and Keyboard.Modifiers == ModifierKeys.Control:
            self.Txt_Search.Focus()
            self.Txt_Search.SelectAll()
            args.Handled = True
        elif args.Key == Key.F5:
            self.on_refresh(sender, args)
            args.Handled = True
        elif args.Key == Key.Escape and self.Txt_Search.Text:
            self.on_clear_search(sender, args)
            args.Handled = True

    def on_tree_key(self, sender, args):
        if args.Key == Key.Space:
            node = self.Tree.SelectedItem
            if node is not None and node.IsCheckable:
                node.IsChecked = node.IsChecked is not True
            args.Handled = True

    def on_tree_double_click(self, sender, args):
        node = getattr(args.OriginalSource, "DataContext", None)
        # groups keep the normal double click: expand and collapse
        if isinstance(node, data_model.HiddenNode) and not node.IsGroup:
            self._find(node)

    def on_find(self, sender, args):
        node = self.Tree.SelectedItem
        if node is None:
            self.vm.StatusMessage = u"Click a row first, then Find in view."
        else:
            self._find(node)

    def _find(self, node):
        ids = [r["id"] for r in node.records() if r["kind"] == "element"]
        if not ids:
            self.vm.StatusMessage = u"Find in view works on elements, not on categories or filters."
            return

        def run(uidoc, doc, view):
            if view.CanUseTemporaryVisibilityModes():
                self._set_reveal(doc, view, True)
            revit_io.select(uidoc, ids)
            if not revit_io.zoom_to(uidoc, view, ids):
                return u"Selected, but there is no extent to zoom to."
            return u"Revealed and selected {}. It is still hidden until you unhide it.".format(
                data_model.describe_counts({"element": len(ids)}))

        self._change(run)

    def _set_reveal(self, doc, view, on):
        if on and not self.vm.RevealOn:
            self._revealed = (doc, view.Id)
        elif not on:
            self._revealed = None
        revit_io.set_reveal(doc, view, on)

    def on_reveal(self, sender, args):
        on = not self.vm.RevealOn

        def run(uidoc, doc, view):
            self._set_reveal(doc, view, on)
            return u"Hidden items are shown in magenta." if on else u""

        self._change(run)

    def on_reset_temp(self, sender, args):
        def run(uidoc, doc, view):
            revit_io.reset_temporary_hide(doc, view)
            return u"Temporary Hide/Isolate reset."

        self._change(run)

    def on_unhide(self, sender, args):
        records = self.vm.checked_records()
        if not records:
            return
        with_categories = self.vm.WithCategories
        select_after = self.vm.SelectAfter

        def run(uidoc, doc, view):
            done, failed = revit_io.unhide_records(doc, view, records, with_categories)
            elements = [r for r in done if r["kind"] == "element"]
            # Revit hides and unhides some elements together with others, so
            # every listed element is asked again, not just the checked ones
            listed = [r for r in self.vm.records if r["kind"] == "element"]
            left = set([r["key"] for r in revit_io.still_hidden(doc, view, listed)])
            stuck = [r for r in elements if r["key"] in left]
            elements = [r for r in elements if r["key"] not in left]
            done = [r for r in done if r["key"] not in left]
            counts = data_model.describe_counts(data_model.count_kinds(done))
            message = u"Unhid {}.".format(counts or u"nothing")
            if stuck:
                message += (u" {} still hidden: unhide the curtain wall or other host too.".format(
                    len(stuck)))
            if select_after and elements:
                revit_io.select(uidoc, [r["id"] for r in elements])
            covered = revit_io.still_covered(doc, view, elements)
            if covered:
                message += u" {} still not visible: category is off.".format(covered)
            if not with_categories and all([r["kind"] == "element" for r in records]):
                self.vm.drop([r for r in listed if r["key"] not in left])
            else:
                # categories, filters and worksets change the notes of other rows
                self._scan()
            if failed:
                message += u" Revit refused {}.".format(
                    data_model.describe_counts(data_model.count_kinds(failed)))
            return message

        self._change(run)

    def on_closed(self, sender, args):
        self._closing = True
        self._search_timer.Stop()
        self._rescan_timer.Stop()
        script.set_envvar(ENVVAR_KEY, None)
        odi_theme.detach_revit_theme_listener(HOST_APP, events, self._theme_handler)
        events.delayed_unregister_exec_handlers(self._exec_id)
        if self._revealed is not None:
            doc, view_id = self._revealed

            def stop_revealing():
                if doc.IsValidObject:
                    view = doc.GetElement(view_id)
                    if view is not None:
                        revit_io.set_reveal(doc, view, False)

            events.execute_in_revit_context(stop_revealing)
        script.save_window_position(self, CONFIG_SECTION)
        self._save_options()


def open_window():
    if forms.activate_open_window(ENVVAR_KEY):
        return
    window = UnhideItemsPanel()
    script.set_envvar(ENVVAR_KEY, window)
    events.handle("view-activated", "doc-closed")(window.on_view_activated)
    events.handle("doc-changed")(window.on_doc_changed)
    window.show(modal=False)
