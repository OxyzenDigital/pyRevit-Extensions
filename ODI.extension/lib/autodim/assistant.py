# -*- coding: utf-8 -*-
"""Auto Dimension assistant: a modeless window over the active plan view.

The view is read into a light drawing (autodim.scene) with the planned strings on top. The user picks rules,
leaves strings out, turns CLEAR on for rooms and sets the datum wall, all pending; Apply writes it all in one
transaction (one undo). Revit API calls go through pyRevit's external event (events.execute_in_revit_context).
"""

import os
import traceback

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
import System
from System.Windows import Point, Thickness, Visibility, FontWeights
from System.Windows.Controls import CheckBox, ComboBoxItem, ListBoxItem, StackPanel, TextBlock, Canvas, Orientation
from System.Windows.Input import Mouse, MouseButton
from System.Windows.Media import (BrushConverter, DoubleCollection, LineGeometry, Matrix, MatrixTransform,
                                  PathFigure, PathGeometry, PenLineCap, PolyLineSegment, EllipseGeometry,
                                  GeometryGroup, Brushes)
from System.Windows.Shapes import Path, Ellipse, Rectangle
from System.Windows.Documents import LineBreak, Run

from pyrevit import forms, script, HOST_APP
from pyrevit.revit import events

from autodim import rules as R
from autodim import scene as S

from odishared.ui import severity as SV
from odishared.ui import theme as UT

ENVVAR_KEY = "ODI_AUTODIM_ASSISTANT"
WINDOW_POS_KEY = "ODI_AutoDimAssistant"

# palette slot -> (stroke, fill) per theme; fill None = no fill
PALETTE = {
    False: {
        "room": ("#00000000", "#08000000"), "circ": ("#00000000", "#2A60A5FA"),
        "room_text": ("#9CA3AF", None), "circ_text": ("#2563EB", None),
        "wall": ("#9CA3AF", "#D1D5DB"), "wall_str": ("#6B7280", "#9CA3AF"),
        "wall_ext": ("#111827", "#374151"), "wall_datum": ("#B45309", "#F59E0B"),
        "open": ("#0284C7", None), "open_major": ("#0EA5E9", None), "open_detail": ("#6B7280", None),
        "column": ("#111827", "#6B7280"), "mark": ("#9333EA", "#339333EA"),
        "extent": ("#111827", None), "grid": ("#7C3AED", None), "grid_text": ("#7C3AED", None),
        "ok": ("#16A34A", "#5516A34A"), "warn": ("#D97706", "#55D97706"), "bad": ("#DC2626", "#66DC2626"),
        "dim_old": ("#A3A3A3", None),
        "ext": ("#2563EB", None), "inner": ("#059669", None), "item": ("#C026D3", None),
        "equip": ("#EA580C", None), "skip": ("#BDBDBD", None),
        "limit": ("#DC2626", None), "crop": ("#9CA3AF", None), "value": ("#374151", None),
        "alt": ("#A8A29E", None), "hand_pick": ("#0EA5E9", "#330EA5E9"),
        "far": ("#2563EB", "#222563EB"),
        "wall_old": ("#C4C4C4", "#E5E5E5"),
        "roof": ("#0F766E", "#0F0F766E"), "cricket": ("#0D9488", "#330D9488"),
    },
    True: {
        "room": ("#00000000", "#10FFFFFF"), "circ": ("#00000000", "#3360A5FA"),
        "room_text": ("#6B7280", None), "circ_text": ("#93C5FD", None),
        "wall": ("#6B7280", "#4B5563"), "wall_str": ("#9CA3AF", "#6B7280"),
        "wall_ext": ("#F3F4F6", "#D1D5DB"), "wall_datum": ("#F59E0B", "#B45309"),
        "open": ("#7DD3FC", None), "open_major": ("#38BDF8", None), "open_detail": ("#9CA3AF", None),
        "column": ("#F3F4F6", "#9CA3AF"), "mark": ("#C084FC", "#33C084FC"),
        "extent": ("#E5E7EB", None), "grid": ("#A78BFA", None), "grid_text": ("#C4B5FD", None),
        "ok": ("#4ADE80", "#554ADE80"), "warn": ("#FBBF24", "#55FBBF24"), "bad": ("#F87171", "#66F87171"),
        "dim_old": ("#737373", None),
        "ext": ("#60A5FA", None), "inner": ("#34D399", None), "item": ("#E879F9", None),
        "equip": ("#FB923C", None), "skip": ("#525252", None),
        "limit": ("#F87171", None), "crop": ("#6B7280", None), "value": ("#E5E7EB", None),
        "alt": ("#78716C", None), "hand_pick": ("#38BDF8", "#4438BDF8"),
        "far": ("#60A5FA", "#2260A5FA"),
        "wall_old": ("#4B5563", "#374151"),
        "roof": ("#2DD4BF", "#112DD4BF"), "cricket": ("#5EEAD4", "#335EEAD4"),
    },
}
# the four status slots take their colours from odishared.ui.severity (one meaning in every ODI window); the
# fill keeps each slot's own transparency
SEV_SLOT = {"ok": SV.OK, "warn": SV.WARN, "bad": SV.FAIL, "far": SV.INFO}
for _dark in (False, True):
    for _slot, _sev in SEV_SLOT.items():
        _h = SV.hex_(_sev, _dark)
        PALETTE[_dark][_slot] = (_h, u"#" + PALETTE[_dark][_slot][1][1:3] + _h[1:])
COVER_SEV = {"missing": SV.FAIL, "partial": SV.WARN, "covered": SV.OK}

LEGEND = [("ext", u"Exterior strings"), ("grid", u"Grid strings"), ("inner", u"Interior / CLEAR / callout"),
          ("item", u"Items to grid (centers)"), ("equip", u"Equipment edges"), ("dim_old", u"Existing dimensions"),
          ("skip", u"Left out"), ("alt", u"Alternative (click to add)"), ("ok", u"Met: item located both ways"),
          ("far", u"Note: item located in another view"), ("warn", u"To look at: item located one way"),
          ("bad", u"To fix: item not located"), ("wall_datum", u"Datum wall"), ("wall_old", u"Existing wall"), ("circ", u"Circulation")]
LAYER_BOX = {"base": "show_base", "emphasis": "show_emph", "purpose": "show_cover", "limits": "show_limits"}

_bc = BrushConverter()


def _brush(hexs):
    return _bc.ConvertFromString(hexs) if hexs else None


def _check_view(doc, view, disc):
    """An elevation or section for the window: Dimension Check's result, as plain data (Revit API context)."""
    from autodim import check as CK
    from autodim import coverage as CV
    d, _ask, tier, kind = CK.profile(doc, view, disc)
    data = CK.run_check(doc, view, d, tier, kind)
    req_by = dict((r.key, r) for r in data["reqs"])
    n = {"covered": 0, "partial": 0, "missing": 0}
    for x in data["results"]:
        n[x.status] = n.get(x.status, 0) + 1
    bad = [x for x in data["results"] if x.status != "covered"]
    bad.sort(key=lambda x: (not req_by[x.item.req].required, x.status != "missing", x.item.req))
    rows = []
    for x in bad:
        need = u", ".join(u"height" if abs(v[1]) > 0.5 else u"across" for v in x.missing)
        rows.append((x.item.id, x.item.label + (u"" if req_by[x.item.req].required else u" (optional)"), need))
    lines = [u"{0}: {1} rules, {2} scale".format(view.Name, d, tier), u""]
    found = set()
    for r, c, p, m in data["summary"]:
        found.add(r.key)
        lines.append(u"{0}{1}: located {2}, one way {3}, missing {4}".format(
            r.label, u"" if r.required else u" (optional)", c, p, m))
    for r in data["reqs"]:
        if r.key not in found:
            lines.append(u"{0}: none in view".format(r.label))
    if not data["reqs"]:
        lines.append(u"No requirements for this view type yet.")
    try:
        planned, pnotes = CK.elevation_strings(doc, view, d, data)
    except Exception as ex:
        planned, pnotes = [], [u"Could not plan strings: {0}".format(ex)]
    kinds = {}
    for x in planned:
        kinds[x.rule_key] = kinds.get(x.rule_key, 0) + 1
    names = {"elev_levels": u"level chain", "elev_overall": u"overall height", "elev_openings": u"door / window "
             u"heights", "elev_heights": u"mounting heights", "elev_across": u"grids and openings across",
             "elev_grids": u"grids overall"}
    lines += [u"", u"Place strings adds: " + (u", ".join(u"{0} {1}".format(v, names.get(k, k))
                                                       for k, v in sorted(kinds.items())) or u"nothing")] + pnotes
    try:
        esnap = CK.elevation_snapshot(doc, view, d, data, planned)
    except Exception as ex:
        esnap = None
        lines.append(u"No preview: {0}".format(ex))
    return {"check_only": True, "planned": len(planned), "snap": esnap, "view": view.Name, "disc": d, "tier": tier, "kind": kind, "bad": rows, "n": n,
            "has_reqs": bool(data["reqs"]), "unsure": len(data["unsure"]), "report": u"\n".join(lines)}


def _ui_doc():
    try:
        return HOST_APP.uiapp.ActiveUIDocument
    except Exception:
        return None


class AssistantWindow(forms.WPFWindow):

    def apply_contrast_foregrounds(self):
        """Off: our brushes are set by the theme."""

    def __init__(self):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "assistant.xaml"),
                                 handle_esc=False, set_owner=True)
        self.closing = False
        self.dark = False
        self.snap = None
        self.layers = {}
        self.disc = None              # None = what the view says
        self.picked = None            # rule keys; None = the rule set's defaults
        self.skip = set()
        self.add = set()              # alternatives the user added
        self.theme = "lean"           # lean.THEMES key; None = the classic rules
        self.pending = {"clear": {}, "datum": {}}
        self.hand_pick = None         # Add string: [(kind, id)] clicked so far; None = not picking
        self.busy = False
        self.cover_rows, self.n_now, self.n_after = [], {}, {}
        self.check = None             # elevation / section: the check alone (no strings planned)
        self.mode = "dims"            # "dims" / "tags": the left tab
        self.tsnap = None             # tags_io.snapshot
        self.tag_keys = None          # tag rule keys; None = the view's defaults
        self.tag_skip = set()         # missing tags the user left out
        self.tag_rows = {}            # element id -> point, for the list on the right
        # model -> screen: x' = s*x + tx, y' = -s*y + ty
        self.s, self.tx, self.ty = 1.0, 0.0, 0.0
        self.shapes = []              # (shape, base stroke px)
        self.labels = []              # (TextBlock, model point, kind)
        self.drag_from = None
        self.drag_moved = False
        self.down_source = None
        self.sel = set()              # planned strings selected (click, Ctrl+click, Ctrl+drag box)
        self.focus = None             # a required item clicked: the strings that locate it are shown
        self.drag_mode = None         # None (pan) / "box" / "dim" while the left button is down
        self.drag_start_m = None      # where a box or a string drag started, in the model
        self.box_shape = None
        self.stale = False            # the model changed since the last read (not by this window)
        self.underlay = None          # (png path, rect) of the raster underlay, read once per view
        self.store = None             # the project's presets (presets.loads)
        self.holder = None            # presets.Holder: what the Settings tab edits
        self.form = None
        self._doc_handler = None
        self._theme()
        self._legend()
        self._wire()
        try:
            script.restore_window_position(self, WINDOW_POS_KEY)
        except Exception:
            pass
        self.Closed += self._on_closed

    # ------------------------------------------------------------------ setup
    def _theme(self):
        self.dark = bool(UT.apply(self))      # the ODI look (docs/UI_STANDARD.md); the canvas keeps PALETTE

    def _sum(self, sevs, rest):
        """The summary over the list: the headline (ui.severity), coloured by the worst, then the details."""
        tb = self.cover_sum
        tb.Inlines.Clear()
        head = Run(SV.headline(sevs))
        head.Foreground = UT.sev_brush(SV.worst(sevs), self.dark)
        head.FontWeight = FontWeights.SemiBold
        tb.Inlines.Add(head)
        if rest:
            tb.Inlines.Add(LineBreak())
            tb.Inlines.Add(Run(rest))

    def _row(self, sev, label, detail, width=240):
        """A line of the list: a dot in the severity's colour, the item, and its status word with what is needed."""
        li = ListBoxItem()
        row = StackPanel()
        row.Orientation = Orientation.Horizontal
        dot = Ellipse()
        dot.Width = dot.Height = 9
        dot.Fill = UT.sev_brush(sev, self.dark)
        dot.Margin = Thickness(0, 0, 6, 0)
        dot.VerticalAlignment = System.Windows.VerticalAlignment.Center
        tb = TextBlock()
        tb.Inlines.Add(Run(label))
        tb.Inlines.Add(LineBreak())
        w = Run(u"{0} {1}".format(SV.mark(sev), SV.word(sev)) + (u": " + detail if detail else u""))
        w.Foreground = UT.sev_brush(sev, self.dark)
        tb.Inlines.Add(w)
        tb.FontSize = 11
        tb.TextWrapping = System.Windows.TextWrapping.Wrap
        tb.MaxWidth = width
        row.Children.Add(dot)
        row.Children.Add(tb)
        li.Content = row
        return li

    def _pal(self, slot):
        return PALETTE[self.dark].get(slot, ("#FF00FF", None))

    def _legend(self):
        self.legend_panel.Children.Clear()
        for slot, text in LEGEND:
            row = StackPanel()
            row.Orientation = Orientation.Horizontal
            row.Margin = Thickness(0, 1, 0, 1)
            sw = Rectangle()
            sw.Width, sw.Height = 18, 4 if slot not in ("ok", "far", "warn", "bad", "wall_datum", "wall_old",
                                                       "circ") else 10
            st, fl = self._pal(slot)
            sw.Fill = _brush(fl or st)
            sw.Stroke = _brush(st)
            sw.VerticalAlignment = System.Windows.VerticalAlignment.Center
            sw.Margin = Thickness(0, 0, 8, 0)
            tb = TextBlock()
            tb.Text = text
            tb.FontSize = 11
            row.Children.Add(sw)
            row.Children.Add(tb)
            self.legend_panel.Children.Add(row)

    def _wire(self):
        self.refresh_btn.Click += lambda s, e: self.refresh()
        self.fit_btn.Click += lambda s, e: self.fit()
        self.hand_btn.Click += self._on_hand
        self.PreviewKeyDown += self._on_key
        self.apply_btn.Click += self._on_apply
        self.discard_btn.Click += self._on_discard
        self.missing_btn.Click += self._on_missing
        self.remove_dim_btn.Click += self._on_remove_dim
        self.dimtype_combo.SelectionChanged += self._on_dimtype
        self.others_chk.Checked += self._on_others
        self.others_chk.Unchecked += self._on_others
        self.open_view_btn.Click += self._open_other_view
        self.copy_here_btn.Click += self._copy_here
        self.far_pick = None          # (row) of the item picked that another view locates
        self.other_types_btn.Click += self._select_other_types
        self.types = None             # {"names", "chosen", "default", "usage", "doc"} of the last read
        self.unsure_btn.Click += self._on_unsure
        self.disc_combo.SelectionChanged += self._on_disc
        self.theme_combo.SelectionChanged += self._on_theme
        for name in ("show_base", "show_emph", "show_cover", "show_old", "show_plan", "show_alts", "show_values",
                     "show_limits"):
            getattr(self, name).Click += lambda s, e: self.draw()
        self.host.MouseWheel += self._on_wheel
        self.host.MouseLeftButtonDown += self._on_down
        self.host.MouseMove += self._on_move
        self.host.MouseLeftButtonUp += self._on_up
        self.host.MouseRightButtonUp += self._on_right
        self.host.SizeChanged += lambda s, e: self._place_labels()
        self.cover_list.SelectionChanged += self._on_cover_pick
        self.mode_tabs.SelectionChanged += self._on_tab
        self.tags_all_btn.Click += self._on_tags_all
        self.tags_none_btn.Click += self._on_tags_none
        self.show_tagged.Click += lambda s, e: self.draw()
        self.show_dims_in_tags.Click += lambda s, e: self.draw()
        self.verify_btn.Click += self._on_verify
        self.apply_sel_btn.Click += self._on_apply_selected
        self.dim_it_btn.Click += self._on_dim_it
        self.show_underlay.Click += self._on_underlay
        self.preset_combo.SelectionChanged += self._on_preset
        self.preset_save_btn.Click += self._on_preset_save
        self.preset_out_btn.Click += self._on_preset_out
        self.Closing += self._on_closing
        try:                        # Out of date: the model changed by something other than this window
            from Autodesk.Revit.DB.Events import DocumentChangedEventArgs
            self._doc_handler = System.EventHandler[DocumentChangedEventArgs](self._on_doc_changed)
            HOST_APP.app.DocumentChanged += self._doc_handler
        except Exception:
            self._doc_handler = None

    def _pending_count(self):
        p = self.pending
        return (len(self.skip) + len(self.add) + len(p.get("clear") or {}) + len(p.get("datum") or {}) +
                len(p.get("hand") or []) + len(p.get("moves") or {}) + (1 if p.get("settings") else 0))

    def _on_closing(self, sender, e):
        """Ask before closing with edits not applied (they would be lost)."""
        n = self._pending_count() if self.snap else 0
        if n and not forms.alert(u"{0} edit(s) are not applied yet. Close and drop them?".format(n),
                                 title=u"ODI Auto Dimension", yes=True, no=True):
            e.Cancel = True

    def _on_doc_changed(self, sender, args):
        """Revit's DocumentChanged (API context): mark the preview out of date unless it was this window."""
        try:
            names = list(args.GetTransactionNames())
        except Exception:
            names = []
        if names and all(n.startswith(u"ODI ") for n in names):
            return
        if not (self.snap or self.check):
            return

        def show():
            self.stale = True
            self._banner(u"Out of date: the model changed since this was read. Refresh before Apply.")
        self._ui(show)

    def _on_closed(self, sender, args):
        self.closing = True
        if self._doc_handler is not None:
            try:
                HOST_APP.app.DocumentChanged -= self._doc_handler
            except Exception:
                pass
        try:
            script.save_window_position(self, WINDOW_POS_KEY)
        except Exception:
            pass
        try:
            script.set_envvar(ENVVAR_KEY, None)
        except Exception:
            pass

    # ------------------------------------------------------------------ Revit context
    def _ui(self, fn):
        if self.closing:
            return
        if self.Dispatcher.CheckAccess():
            fn()
        else:
            self.Dispatcher.BeginInvoke(System.Action(fn))

    def _in_revit(self, label, work, done=None, quiet=False):
        """Run work(uidoc) in Revit's API context, then done(result) on the window thread. quiet: a background
        read (the dimension types) - no status, Apply left as it is, skipped when busy."""
        if self.busy:
            if not quiet:
                self._status(u"Busy - one moment.")
            return
        self.busy = True
        was = self.apply_btn.IsEnabled
        if not quiet:
            self._status(label)
            self.apply_btn.IsEnabled = False

        def run():
            res, err = None, None
            try:
                uidoc = _ui_doc()
                if uidoc is None:
                    raise Exception(u"No open document.")
                res = work(uidoc)
            except Exception:
                err = traceback.format_exc()

            def back():
                self.busy = False
                self.apply_btn.IsEnabled = was if quiet else True
                if err:
                    if not quiet:
                        self._status(u"Failed: " + err.strip().splitlines()[-1])
                        self.notes_text.Text = err[-1200:]
                elif done:
                    done(res)
            self._ui(back)
        if not events.execute_in_revit_context(run):
            self.busy = False
            self.apply_btn.IsEnabled = was if quiet else True
            if not quiet:
                self._status(u"Revit is busy; try again.")

    def _status(self, text):
        self.status_text.Text = text

    # ------------------------------------------------------------------ reading
    def refresh(self, keep_view=True):
        from autodim import assist_io as AIO
        from autodim import revit_io as IO
        disc, picked, pending, skip, theme = self.disc, self.picked, dict(self.pending), set(self.skip), self.theme
        want_store = self.store is None
        tag_keys = None if self.tag_keys is None else list(self.tag_keys)

        def work(uidoc):
            doc, view = uidoc.Document, uidoc.ActiveView
            if not IO.is_plan(view):
                if IO.is_checkable(view):
                    return _check_view(doc, view, disc)
                return {"error": u"Open a plan, elevation or section view, then Refresh."}
            d, ask, tier, kind = AIO.view_profile(doc, view, disc)
            rows = AIO.rule_rows(d, tier, kind)
            keys = picked if picked is not None else [r.key for r, b in rows if b and r.on]
            snap = AIO.snapshot(doc, view, d, keys, pending, skip, theme)
            snap["rows"] = [(r.key, r.label, b, r.key in keys) for r, b in rows]
            if want_store:
                from autodim import presets_io as PSIO
                snap["presets"] = PSIO.load(doc)
            snap["ask"] = ask
            snap["keys"] = keys
            try:
                from autodim import tags_io as TGI
                snap["tags"] = TGI.snapshot(doc, view, d, tag_keys)
            except Exception:
                snap["tags"] = {"error": traceback.format_exc()[-600:], "rows": [], "targets": {}, "keys": []}
            return snap

        def done(snap):
            if snap.get("check_only"):
                return self._show_check(snap)
            if self.check is not None:
                self.skip = set()             # back from an elevation: its left-out strings are not this plan's
                self._elev_view = None
            self.check = None
            self.mode_tabs.IsEnabled = True
            if snap.get("error"):
                self.empty_text.Text = snap["error"]
                self.empty_text.Visibility = Visibility.Visible
                self._status(snap["error"])
                return
            first = self.snap is None or self.snap.get("view_id") != snap["view_id"]
            if first:
                self.sel, self.focus, self.underlay = set(), None, None
                self.pending.pop("moves", None)
            if snap.get("presets") is not None:
                self.store = snap["presets"]
            disc_changed = self.snap is None or self.snap.get("disc") != snap["disc"]
            self.snap = snap
            self.stale = False
            if disc_changed or self.holder is None:
                self._fill_settings()
            self.picked = list(snap["keys"])
            self.skip = set(i for i in self.skip if i in set(p["id"] for p in snap["planned"]))
            self.add = set(i for i in self.add if i in set(p["id"] for p in snap.get("alternates", [])))
            self.tsnap = snap.get("tags")
            if self.tsnap is not None:
                self.tag_keys = list(self.tsnap.get("keys", []))
            self._fill_left()
            self._fill_tags()
            self.draw()
            self._fill_right()
            if first:
                self.fit()
            self._summary()
        def done_then_types(snap):
            done(snap)
            self._load_types()          # the picker and what the view's dimensions use
        self._in_revit(u"Reading the view and planning...", work, done_then_types)

    def _fill_left(self):
        snap = self.snap
        self.view_title.Text = snap["view"]
        self.view_sub.Text = u"{0} rules, {1} scale, {2} plan, 1:{3}".format(snap["disc"], snap["tier"], snap["kind"],
                                                                         snap["scale"])
        if self.disc_combo.Items.Count == 0:
            for d in R.DISCIPLINES:
                it = ComboBoxItem()
                it.Content = d
                self.disc_combo.Items.Add(it)
        from autodim import lean as LN
        if self.theme_combo.Items.Count == 0:
            for key, label in [(t.key, t.label) for t in LN.THEMES] + [(None, u"Rules (classic)")]:
                it = ComboBoxItem()
                it.Content = label
                it.Tag = key
                self.theme_combo.Items.Add(it)
        self._quiet = True
        for it in self.disc_combo.Items:
            if it.Content == snap["disc"]:
                self.disc_combo.SelectedItem = it
        for it in self.theme_combo.Items:
            if it.Tag == self.theme:
                self.theme_combo.SelectedItem = it
        self._quiet = False
        th = LN.THEME_BY_KEY.get(self.theme)
        m = snap.get("lean")
        if th is None or not m:
            self.theme_desc.Text = u"Classic rules: each rule plans on its own (no themes, no alternatives)."
            self.lean_text.Text = u""
        else:
            self.theme_desc.Text = th.desc
            unloc = snap.get("unlocated") or []
            self.lean_text.Text = u"{7} plan, {8} faces. Located {0} of {1}  |  {2} strings, {3} segments on {4} " \
                u"lanes{5}{9}{6}".format(
                m["located"], m["targets"], m["strings"], m["segments"], m["lanes"],
                u"  |  {0} short".format(m["short"]) if m["short"] else u"",
                (u"\nNot located: " + u", ".join(lab for _i, _k, lab in unloc[:5])) if unloc else u"",
                m.get("purpose", u"").capitalize(), m.get("face", u"core"),
                (u"\nLeft to enlarged plans: {0}".format(m["deferred"]) if m.get("deferred") else u"") +
                (u"\nNot for this plan: {0}".format(m["not_this_plan"]) if m.get("not_this_plan") else u""))
        self.rules_panel.Children.Clear()
        counts = {}
        for p in snap["planned"]:
            counts[p["rule"]] = counts.get(p["rule"], 0) + 1
        for key, label, built, on in snap["rows"]:
            cb = CheckBox()
            n = counts.get(key, 0)
            cb.Content = label if not built else u"{0}  ({1})".format(label, n) if on else label
            cb.IsChecked = bool(on and built)
            cb.IsEnabled = built
            cb.Margin = Thickness(0, 2, 0, 2)
            cb.Tag = key
            cb.ToolTip = label if built else label + u" (planned, not built yet)"
            cb.Click += self._on_rule
            self.rules_panel.Children.Add(cb)
        self.rules_hint.Text = u"(n) = strings planned. Already in the view and left alone: {0}.".format(
            snap.get("already", 0))
        if snap.get("ask"):
            self._banner(u"Coordination view: pick which rules apply (top right).")
        elif self.stale:
            self._banner(u"Out of date: the model changed since this was read. Refresh before Apply.")
        else:
            self._banner(None)

    def _fill_right(self):
        if self.mode == "tags":
            return self._fill_right_tags()
        self.right_header.Text = u"Required items"
        self.missing_btn.Visibility = Visibility.Visible
        snap = self.snap
        self.cover_list.Items.Clear()
        cov = self.cover_rows
        n = {"covered": 0, "partial": 0, "missing": 0}
        n.update(self.n_after)
        far = [c for c in cov if c["status"] == "covered" and c.get("where")]
        for c in [c for c in cov if c["status"] != "covered"] + far:
            sev = COVER_SEV.get(c["status"], SV.INFO) if c["status"] != "covered" else SV.INFO
            li = self._row(sev, c["label"], c["text"])
            li.Tag = c["id"]
            self.cover_list.Items.Add(li)
        # dimensions already in the view that are not this plan's: flagged, removed only on the user's click
        self.off_rows = dict((o["id"], o) for o in snap.get("off_purpose") or [])
        for o in snap.get("off_purpose") or []:
            li = self._row(SV.WARN, o["label"], o["detail"] + u" Pick it, then Remove this dimension.")
            li.Tag = o["id"]
            self.cover_list.Items.Add(li)
        self.remove_dim_btn.Visibility = Visibility.Collapsed
        if cov:
            now = self.n_now
            rest = (u"After Apply: {0} {1}, {2} {3}, {4} {5}.\n"
                    u"In the view now: {0} {6}, {2} {7}, {4} {8}.".format(
                        SV.word(SV.FAIL), n["missing"], SV.word(SV.WARN).lower(), n["partial"],
                        SV.word(SV.OK).lower(), n["covered"], now.get("missing", 0), now.get("partial", 0),
                        now.get("covered", 0)))
            if self.others_chk.IsChecked:
                rest += (u"\n{0} of those located only through other views (Note; click one to "
                         u"open its view).".format(now.get("elsewhere", 0))
                         if now.get("elsewhere") else u"\nAll located in this view.")
            else:
                rest += u"\nThis view alone: other views not counted."
            self._sum([SV.FAIL] * n["missing"] + [SV.WARN] * n["partial"] + [SV.OK] * n["covered"], rest)
        else:
            self.cover_sum.Text = u"Nothing this plan type requires is in the view."
        n_dims = len(self._far_sources()[1])
        self.copy_here_btn.Visibility = Visibility.Visible if n_dims else Visibility.Collapsed
        self.copy_here_btn.Content = u"Copy {0} dimension(s) and their tags here".format(n_dims)
        if snap.get("unsure"):
            self.cover_sum.Inlines.Add(Run(u" {0} element(s) of unknown discipline: set it below.".format(snap["unsure"])))
        self.unsure_btn.Visibility = Visibility.Visible if snap.get("unsure") else Visibility.Collapsed
        self.missing_btn.IsEnabled = bool(self.n_now.get("partial") or self.n_now.get("missing"))
        notes = list(snap.get("notes", []))
        if snap.get("spacing", 1.0) < 1.0:
            notes.insert(0, u"String spacing tightened to {0:.0%} to fit the title block.".format(snap["spacing"]))
        if snap.get("bleed"):
            notes.insert(0, u"{0} string(s) still past the title block edge.".format(snap["bleed"]))
        if snap.get("rotated"):
            notes.append(u"{0} element(s) rotated off the grids, not dimensioned.".format(snap["rotated"]))
        self.notes_text.Text = u"\n".join(notes[:12]) or u"None."

    def _summary(self):
        if self.mode == "tags":
            return self._summary_tags()
        snap = self.snap
        live = [p for p in snap["planned"] if p["id"] not in self.skip]
        edits = len(self.pending["clear"]) + len(self.pending["datum"]) + len(self.pending.get("hand") or []) + \
            len(self.pending.get("moves") or {})
        if self.hand_pick is not None:
            return self._hand_status()
        self._status(u"{0} string(s) to place{1}{2}{3}. Apply writes them as one undo.".format(
            len(live) + len(self.add), u", {0} left out".format(len(self.skip)) if self.skip else u"",
            u", {0} alternative(s) added".format(len(self.add)) if self.add else u"",
            u", {0} parameter edit(s)".format(edits) if edits else u""))
        self.apply_btn.Content = u"Apply ({0})".format(len(live) + len(self.add) + edits)
        live_ids = set(p["id"] for p in live)
        nsel = len([i for i in self.sel if i in live_ids])
        self.apply_sel_btn.IsEnabled = nsel > 0
        self.apply_sel_btn.Content = u"Apply selected ({0})".format(nsel) if nsel else u"Apply selected"

    def _banner(self, text):
        self.banner.Visibility = Visibility.Visible if text else Visibility.Collapsed
        self.banner_text.Text = text or u""

    # ------------------------------------------------------------------ drawing
    def draw(self):
        self.world.Children.Clear()
        self.overlay.Children.Clear()
        self.shapes, self.labels = [], []
        if not self.snap:
            if self.check is not None and self.check.get("snap"):
                self._draw_elev()
            return
        self.empty_text.Visibility = Visibility.Collapsed
        labels = dict((k, l) for k, l, _b, _o in self.snap.get("rows", []))
        labels.update({"lean_doors": u"Doors in partitions", "lean_columns": u"Columns",
                       "lean_walls": u"Walls", "lean_aisles": u"Clear aisles"})
        self.cover_rows, self.n_now, self.n_after = S.coverage(self.snap, self.skip, self.add,
                                                               others=bool(self.others_chk.IsChecked))
        snap = self.snap
        moves = self.pending.get("moves") or {}
        if moves:                     # strings dragged to another offset: drawn where they will go
            snap = dict(snap)
            snap["planned"] = [S.moved(d, moves.get(d["id"])) for d in self.snap["planned"]]
        self.layers = S.build(snap, self.skip, labels=labels, cover_rows=self.cover_rows, add=self.add,
                              show_alts=bool(self.show_alts.IsChecked and self.show_plan.IsChecked))
        self._draw_underlay()
        for layer in ("base", "emphasis", "purpose", "plan", "limits"):
            box = LAYER_BOX.get(layer)
            if box and not getattr(self, box).IsChecked:
                continue
            if self.mode == "tags" and (layer == "purpose" or (layer == "plan" and
                                                               not self.show_dims_in_tags.IsChecked)):
                continue
            for p in self.layers[layer]:
                if layer == "plan" and p.kind == "dim" and not self.show_plan.IsChecked:
                    continue
                if layer == "plan" and p.style == "dim_old" and not self.show_old.IsChecked:
                    continue
                self._add(p)
        if self.mode == "tags":
            self._draw_tags()
        elif LAYER_BOX.get("purpose") and getattr(self, LAYER_BOX["purpose"]).IsChecked:
            for o in self.snap.get("off_purpose") or []:        # review markers on dimensions that are not this plan's
                self._marker(o["pt"], o["r"], "warn", ("offdim", o["id"]), square=False,
                             tip=u"{0}\n{1}\nClick, then Remove this dimension.".format(o["label"], o["detail"]))
        if self.mode == "dims" and (self.sel or self.focus is not None):
            for p in self.layers.get("plan", []):
                if p.kind != "dim" or not p.key or p.key[0] not in ("dim", "alt"):
                    continue
                rec = self._record(p.key[1])
                if p.key[1] in self.sel or (self.focus is not None and rec and self.focus in rec.get("ids", [])):
                    self._add(S.Prim("dim", p.pts, "hand_pick", p.key, width=5.0, tip=p.tip))
        if self.hand_pick:
            on = set(self.hand_pick)
            for layer in ("base", "emphasis"):
                for p in self.layers.get(layer, []):
                    if p.key in on and p.kind != "text":
                        self._add(S.Prim(p.kind, p.pts, "hand_pick", p.key, width=4.0, size=p.size))
        self._apply_transform()

    def _geom(self, p):
        if p.kind in ("poly", "polyline", "dim", "line"):
            fig = PathFigure()
            fig.StartPoint = Point(p.pts[0][0], p.pts[0][1])
            seg = PolyLineSegment()
            for q in p.pts[1:]:
                seg.Points.Add(Point(q[0], q[1]))
            fig.Segments.Add(seg)
            fig.IsClosed = p.kind == "poly"
            g = PathGeometry()
            g.Figures.Add(fig)
            if p.kind == "dim":
                grp = GeometryGroup()
                grp.Children.Add(g)
                t = self._tick_len()
                for q in p.pts:          # architectural ticks, 45 degrees
                    grp.Children.Add(LineGeometry(Point(q[0] - t, q[1] - t), Point(q[0] + t, q[1] + t)))
                return grp
            return g
        if p.kind == "circle":
            c = p.pts[0]
            return EllipseGeometry(Point(c[0], c[1]), p.size, p.size)
        return None

    def _tick_len(self):
        snap = self.snap or (self.check or {}).get("snap") or {}
        return R.paper_to_model(1.0 / 16.0, snap.get("scale", 96))

    def _add(self, p):
        if p.kind == "text":
            tb = TextBlock()
            tb.Text = p.text
            tb.FontSize = p.size or 11
            tb.Foreground = _brush(self._pal(p.style)[0])
            if p.style == "grid_text":
                tb.FontWeight = FontWeights.SemiBold
            self.overlay.Children.Add(tb)
            self.labels.append((tb, p.pts[0], p.style))
            return
        g = self._geom(p)
        if g is None:
            return
        st, fl = self._pal(p.style)
        sh = Path()
        sh.Data = g
        sh.Stroke = _brush(st)
        if fl and p.kind in ("poly", "circle"):
            sh.Fill = _brush(fl)
        sh.StrokeStartLineCap = PenLineCap.Round
        sh.StrokeEndLineCap = PenLineCap.Round
        if p.dash:
            dc = DoubleCollection()
            dc.Add(4)
            dc.Add(3)
            sh.StrokeDashArray = dc
        if p.tip:
            sh.ToolTip = p.tip
        sh.Tag = p.key
        self.world.Children.Add(sh)
        self.shapes.append((sh, p.width))
        if p.kind in ("dim", "line") and p.key is not None:
            hit = Path()                 # a wider, invisible band so a thin line is easy to click
            hit.Data = g
            hit.Stroke = Brushes.Transparent
            hit.Tag = p.key
            if p.tip:
                hit.ToolTip = p.tip
            self.world.Children.Add(hit)
            self.shapes.append((hit, 9.0))
        if p.kind == "dim" and self.show_values.IsChecked and len(p.pts) >= 2:
            a, b = p.pts[0], p.pts[-1]
            tb = TextBlock()
            tb.Text = p.text
            tb.FontSize = 10
            tb.Foreground = _brush(self._pal("value")[0])
            self.overlay.Children.Add(tb)
            self.labels.append((tb, ((a[0] + b[0]) / 2.0, (a[1] + b[1]) / 2.0), "value"))

    def _apply_transform(self):
        m = Matrix(self.s, 0, 0, -self.s, self.tx, self.ty)
        self.world.RenderTransform = MatrixTransform(m)
        for sh, px in self.shapes:
            sh.StrokeThickness = px / self.s
        self._place_labels()

    def _place_labels(self):
        for tb, pt, kind in self.labels:
            x, y = self.s * pt[0] + self.tx, -self.s * pt[1] + self.ty
            tb.Measure(System.Windows.Size(1e4, 1e4))
            w, h = tb.DesiredSize.Width, tb.DesiredSize.Height
            Canvas.SetLeft(tb, x - w / 2.0)
            Canvas.SetTop(tb, y - h / 2.0 - (8 if kind == "value" else 0))

    def fit(self):
        if not self.layers:
            return
        prims = []
        for k in ("base", "emphasis", "plan"):
            prims += [p for p in self.layers.get(k, []) if p.kind != "text"]
        (x0, y0), (x1, y1) = S.bounds(prims)
        w, h = max(self.host.ActualWidth, 100), max(self.host.ActualHeight, 100)
        self.s = min(w / (x1 - x0), h / (y1 - y0))
        self.tx = (w - self.s * (x0 + x1)) / 2.0
        self.ty = (h + self.s * (y0 + y1)) / 2.0
        self._apply_transform()

    # ------------------------------------------------------------------ mouse
    def _on_wheel(self, sender, e):
        pos = e.GetPosition(self.host)
        k = 1.2 if e.Delta > 0 else 1.0 / 1.2
        mx, my = (pos.X - self.tx) / self.s, (self.ty - pos.Y) / self.s
        self.s *= k
        self.tx = pos.X - self.s * mx
        self.ty = pos.Y + self.s * my
        self._apply_transform()

    def _model(self, p):
        return ((p.X - self.tx) / self.s, (self.ty - p.Y) / self.s)

    def _ctrl(self):
        from System.Windows.Input import Keyboard, ModifierKeys
        return (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control

    def _on_down(self, sender, e):
        self.drag_from = e.GetPosition(self.host)
        self.drag_moved = False
        self.down_source = e.OriginalSource
        self.drag_mode = None
        key = getattr(e.OriginalSource, "Tag", None)
        if self.snap and self.mode == "dims" and self.hand_pick is None:
            if self._ctrl() and not (key and key[0] == "dim"):
                self.drag_mode = "box"              # Ctrl+drag: box an area
            elif key and key[0] == "dim" and key[1] in self.sel and len(self.sel) == 1:
                self.drag_mode = "dim"              # drag a selected string across its line
            self.drag_start_m = self._model(self.drag_from)
        self.host.CaptureMouse()

    def _on_move(self, sender, e):
        if self.drag_from is None or e.LeftButton != System.Windows.Input.MouseButtonState.Pressed:
            return
        p = e.GetPosition(self.host)
        dx, dy = p.X - self.drag_from.X, p.Y - self.drag_from.Y
        if not self.drag_moved and abs(dx) + abs(dy) < 4:
            return
        self.drag_moved = True
        if self.drag_mode == "box":
            self._draw_box(self.drag_start_m, self._model(p))
            return
        if self.drag_mode == "dim":
            d = self._record(list(self.sel)[0])
            if d is not None:
                off = S.drag_offset(d, self.drag_start_m, self._model(p))
                from System.Windows.Media import TranslateTransform
                for ch in self.world.Children:
                    if getattr(ch, "Tag", None) == ("dim", d["id"]):
                        ch.RenderTransform = TranslateTransform(off[0], off[1])
            return
        self.tx += dx
        self.ty += dy
        self.drag_from = p
        self._apply_transform()

    def _on_up(self, sender, e):
        self.host.ReleaseMouseCapture()
        moved, src, mode = self.drag_moved, self.down_source, self.drag_mode
        self.drag_from, self.down_source, self.drag_mode = None, None, None
        if moved and mode == "box":
            self._clear_box()
            ids = S.strings_in_box(self._live_records(), (self.drag_start_m, self._model(e.GetPosition(self.host))))
            self.sel = set(ids)
            self.draw()
            self._summary()
            self._status(u"{0} string(s) in the area selected: Apply selected places only them; Delete takes "
                         u"them out.".format(len(ids)))
            return
        if moved and mode == "dim":
            d = self._record(list(self.sel)[0])
            if d is not None:
                off = S.drag_offset(d, self.drag_start_m, self._model(e.GetPosition(self.host)))
                mv = self.pending.setdefault("moves", {})
                was = mv.get(d["id"], (0.0, 0.0))
                mv[d["id"]] = (was[0] + off[0], was[1] + off[1])
                self.draw()
                self._summary()
                self._status(u"String moved {0:.2f} ft (pending; Apply places it there).".format(
                    (off[0] ** 2 + off[1] ** 2) ** 0.5))
            return
        if moved or src is None:
            return
        key = getattr(src, "Tag", None)
        if not key:
            if self.snap and self.mode == "dims" and self.hand_pick is None:
                self._click_empty(self._model(e.GetPosition(self.host)))
            return
        kind = key[0]
        if self.check is not None and not self.snap and self.hand_pick is not None:
            if kind in ("wall", "grid", "item"):
                k = (kind, key[1])
                if k in self.hand_pick:
                    self.hand_pick.remove(k)
                else:
                    self.hand_pick.append(k)
                self._hand_status()
            return
        if self.check is not None and not self.snap:
            if kind == "dim":
                if key[1] in self.skip:
                    self.skip.discard(key[1])
                else:
                    self.skip.add(key[1])
                self.draw()
                self._status(u"{0} string(s) to place.".format(self._elev_count()))
            elif kind == "item":
                self._select([key[1]])
            return
        if self.hand_pick is not None:
            if kind in ("wall", "grid", "item"):
                k = (kind, key[1])
                if k in self.hand_pick:
                    self.hand_pick.remove(k)
                else:
                    self.hand_pick.append(k)
                self._hand_status()
                self.draw()
            return
        if kind == "alt":
            if key[1] in self.add:
                self.add.discard(key[1])
            else:
                self.add.add(key[1])
            self.draw()
            self._fill_right()
            self._summary()
        elif kind == "dim":
            if self._ctrl():
                self.sel.symmetric_difference_update([key[1]])
            else:
                self.sel = set([key[1]])
            self.focus = None
            self.draw()
            self._summary_sel()
        elif kind == "tag":
            if key[1] in self.tag_skip:
                self.tag_skip.discard(key[1])
            else:
                self.tag_skip.add(key[1])
            self.draw()
            self._fill_right()
            self._summary()
        elif kind == "room":
            self._toggle_room(key[1])
        elif kind == "offdim":
            for it in self.cover_list.Items:        # its line in the list: selecting it zooms Revit to it
                if it.Tag == key[1]:
                    self.cover_list.SelectedItem = it
                    it.BringIntoView()
        elif kind == "item":
            self.focus = key[1]
            n = len([d for d in self._live_records() if key[1] in d.get("ids", [])])
            self.draw()
            self._select([key[1]])
            self._status(u"{0} string(s) locate it (highlighted).".format(n) if n else
                         u"No planned string locates it: pick its row on the right, then Dimension it.")

    # ------------------------------------------------------------------ selection, box, corner
    def _record(self, did):
        snap = self.snap or {}
        for d in list(snap.get("planned", [])) + list(snap.get("alternates", [])):
            if d["id"] == did:
                return d
        return None

    def _live_records(self):
        return [d for d in (self.snap or {}).get("planned", []) if d["id"] not in self.skip]

    def _summary_sel(self):
        self._summary()
        if not self.sel:
            return
        if len(self.sel) == 1:
            did = list(self.sel)[0]
            d = self._record(did)
            refs = u", ".join((d or {}).get("refs") or [])
            self._status(u"Selected{0}. Delete: take it out / put it back. Drag it across its line to move it. "
                         u"{1}".format(u" (left out)" if did in self.skip else u"", (u"To: " + refs) if refs else u""))
        else:
            self._status(u"{0} strings selected. Delete: take them out / put them back. Apply selected places only "
                         u"them.".format(len(self.sel)))

    def _draw_box(self, a, b):
        from System.Windows.Media import RectangleGeometry
        from System.Windows import Rect
        self._clear_box()
        g = RectangleGeometry(Rect(min(a[0], b[0]), min(a[1], b[1]), abs(b[0] - a[0]), abs(b[1] - a[1])))
        sh = Path()
        sh.Data = g
        st, fl = self._pal("hand_pick")
        sh.Stroke = _brush(st)
        sh.Fill = _brush(fl)
        sh.StrokeThickness = 1.0 / self.s
        sh.IsHitTestVisible = False
        self.world.Children.Add(sh)
        self.box_shape = sh

    def _clear_box(self):
        if self.box_shape is not None:
            self.world.Children.Remove(self.box_shape)
            self.box_shape = None

    def _click_empty(self, pt):
        """A click on nothing: at a wall corner, the datum goes on both walls (pending); else the selection
        clears."""
        pair = S.corner_walls(self.snap.get("walls", []), pt, 8.0 / max(self.s, 1e-6))
        if pair:
            for wid in pair:
                self.pending["datum"][wid] = True
            self._status(u"Corner datum: both walls set as datums (pending). Replanning...")
            self.refresh()
            return
        if self.sel or self.focus is not None:
            self.sel, self.focus = set(), None
            self.draw()
            self._summary()

    # ------------------------------------------------------------------ Add string: picked by hand
    def _on_hand(self, sender, e):
        if self.hand_pick is None:
            elev = self.check is not None and not self.snap and (self.check or {}).get("snap")
            if not elev and (not self.snap or self.mode != "dims" or self.check):
                return
            self.hand_pick = []
            self.hand_btn.Content = u"Done"
            self._hand_status()
        else:
            self._hand_end(True)

    def _on_key(self, sender, e):
        from System.Windows.Input import Key
        if self.hand_pick is None:
            if not self.snap or self.mode != "dims" or not self.sel:
                return
            if isinstance(e.OriginalSource, System.Windows.Controls.TextBox):
                return                  # typing in a setting
            if e.Key == Key.Delete:
                live = set(d["id"] for d in self.snap.get("planned", []))
                ids = [i for i in self.sel if i in live]
                if ids and all(i in self.skip for i in ids):
                    self.skip.difference_update(ids)
                else:
                    self.skip.update(ids)
                self.draw()
                self._fill_right()
                self._summary_sel()
                e.Handled = True
            elif e.Key == Key.Escape:
                self.sel, self.focus = set(), None
                self.draw()
                self._summary()
                e.Handled = True
            return
        if e.Key in (Key.Enter, Key.Return):
            self._hand_end(True)
            e.Handled = True
        elif e.Key == Key.Escape:
            self._hand_end(False)
            e.Handled = True

    def _hand_status(self):
        n = len(self.hand_pick or [])
        self._status(u"Add string: click walls, grids, fixtures or doors in order ({0} picked; click again to "
                     u"drop one). Done or Enter adds it, Esc cancels.".format(n))

    def _hand_end(self, keep):
        picks, self.hand_pick = self.hand_pick, None
        self.hand_btn.Content = u"Add string"
        if keep and picks and self.check is not None and not self.snap:
            return self._elev_hand_end(picks)
        if keep and picks and len(picks) >= 2:
            self.pending.setdefault("hand", []).append(list(picks))
            self._status(u"Placing the picked string in the plan...")
            self.refresh()
            return
        if keep and picks:
            self._status(u"A string needs two or more picks: nothing added.")
        else:
            self._summary() if self.snap else None
        self.draw()

    def _elev_hand_end(self, picks):
        """Elevations / sections: the picked string is planned here (elev.hand_string), drawn, and placed with
        the others by Place."""
        from autodim import elev as EL
        snap = self.check["snap"]
        rec, why = EL.hand_string(picks, snap, R.paper_to_model(0.5, snap.get("scale", 48)))
        if rec is None:
            self._status(u"Nothing added: {0}.".format(why))
            self.draw()
            return
        self.elev_hand = list(getattr(self, "elev_hand", []) or []) + [rec]
        d = EL.dim_from(rec)
        did = u"hand|" + u",".join(u"{0}:{1}".format(r[0], r[1]) for r in d.refs)
        snap["planned"] = [p for p in snap.get("planned", []) if p["id"] != did] + \
            [S.planned_record(d, {"hand": "hand"}, lambda _d: did)]
        self.draw()
        self._status(u"String added ({0} references). {1} string(s) to place.".format(len(d.refs),
                                                                                  self._elev_count()))

    def _on_right(self, sender, e):
        src = e.OriginalSource
        key = getattr(src, "Tag", None)
        if key and key[0] == "wall":
            w = [x for x in self.snap["walls"] if x["id"] == key[1]]
            now = bool(w and w[0].get("datum"))
            if key[1] in self.pending["datum"]:
                del self.pending["datum"][key[1]]
            else:
                self.pending["datum"][key[1]] = not now
            self._status(u"Datum wall {0} (pending). Replanning...".format(u"off" if now else u"on"))
            self.refresh()

    def _toggle_room(self, rid):
        rm = [x for x in self.snap.get("rooms", []) if x["id"] == rid]
        if not rm:
            return
        rm = rm[0]
        if rm["clear"] and not rm["flagged"] and rid not in self.pending["clear"]:
            self._status(u"{0} is a CLEAR room by its name (egress / clearance); it always gets CLEAR.".format(
                rm["name"]))
            return
        if rid in self.pending["clear"]:
            del self.pending["clear"][rid]
        else:
            self.pending["clear"][rid] = not rm["flagged"]
        self.refresh()

    # ------------------------------------------------------------------ actions
    def _on_rule(self, sender, e):
        self.picked = [cb.Tag for cb in self.rules_panel.Children if cb.IsChecked]
        self.refresh()

    def _on_disc(self, sender, e):
        if getattr(self, "_quiet", False) or self.disc_combo.SelectedItem is None:
            return
        d = self.disc_combo.SelectedItem.Content
        if self.snap and d == self.snap.get("disc"):
            return
        self.disc = d
        self.picked = None
        self.skip = set()
        self.refresh()

    def _on_theme(self, sender, e):
        if getattr(self, "_quiet", False) or self.theme_combo.SelectedItem is None:
            return
        t = self.theme_combo.SelectedItem.Tag
        if t == self.theme:
            return
        self.theme = t
        self.skip, self.add = set(), set()
        self.refresh()

    def _on_discard(self, sender, e):
        self._hand_end(False)
        self.pending = {"clear": {}, "datum": {}}
        self.skip = set()
        self.add = set()
        self.sel = set()
        self.picked = None
        self.holder = None              # the settings go back to the project's preset
        self.refresh()

    def _on_apply_selected(self, sender, e):
        """Place only the selected strings (and the pending edits)."""
        if not self.snap or not self.sel:
            return
        live = [d["id"] for d in self.snap.get("planned", [])]
        self._on_apply(sender, e, skip=set(i for i in live if i not in self.sel) | set(self.skip), add=set())

    def _on_apply(self, sender, e, skip=None, add=None):
        if self.stale and not forms.alert(u"The model changed since this was read. Apply the plan anyway? "
                                          u"(Refresh first to plan from the model as it is now.)",
                                          title=u"ODI Auto Dimension", yes=True, no=True):
            return
        if self.check is not None and not self.snap:
            return self._apply_elevation()
        if not self.snap:
            return
        if self.mode == "tags":
            return self._apply_tags()
        from autodim import assist_io as AIO
        disc, keys = self.snap["disc"], list(self.picked or [])
        pending, theme = dict(self.pending), self.theme
        pending["reconcile"] = bool(self.reconcile_chk.IsChecked)
        skip = set(self.skip) if skip is None else skip
        add = set(self.add) if add is None else add
        vid = self.snap["view_id"]

        def work(uidoc):
            from autodim import revit_io as IO
            view = uidoc.ActiveView
            if IO.eid(view.Id) != vid:
                return [u"The active view changed since the preview: Refresh first."]
            return AIO.apply(uidoc.Document, view, disc, keys, pending, skip, theme, add)

        def done(lines):
            self.notes_text.Text = u"\n".join(lines)
            if lines and lines[0].startswith(u"Placed"):
                keep = self.pending.get("settings")
                self.pending = {"clear": {}, "datum": {}}
                if keep:
                    self.pending["settings"] = keep     # settings stay until saved or discarded
                self.skip = set()
                self.add = set()
                self.sel = set()
                self.refresh()
            self._status(lines[0] if lines else u"")
        self._in_revit(u"Placing the strings...", work, done)

    def _on_verify(self, sender, e):
        """Verify only: nothing is placed; the notes say what the view's dimensions locate and what is off."""
        if not self.snap:
            return
        from autodim import assist_io as AIO
        disc, keys, pending, theme = self.snap["disc"], list(self.picked or []), dict(self.pending), self.theme

        def work(uidoc):
            return AIO.verify(uidoc.Document, uidoc.ActiveView, disc, keys, pending, theme)

        def done(lines):
            self.notes_text.Text = u"\n".join(lines)
            self._status(lines[0] if lines else u"")
        self._in_revit(u"Verifying...", work, done)

    def _on_dim_it(self, sender, e):
        """The picked coverage row: its missing directions to the nearest grid (one undo)."""
        it = self.cover_list.SelectedItem
        if it is None or not (self.snap or self.check):
            return
        from autodim import assist_io as AIO
        disc = self.snap["disc"] if self.snap else self.check["disc"]
        iid = it.Tag

        def work(uidoc):
            return AIO.dimension_missing(uidoc.Document, uidoc.ActiveView, disc, only=[iid])

        def done(lines):
            self.notes_text.Text = u"\n".join(lines)
            self.refresh()
        self._in_revit(u"Dimensioning it...", work, done)

    # ------------------------------------------------------------------ raster underlay
    def _on_underlay(self, sender, e):
        if not self.show_underlay.IsChecked or self.underlay is not None or not self.snap:
            return self.draw()
        import tempfile
        folder = tempfile.gettempdir()

        def work(uidoc):
            from autodim import assist_io as AIO
            return AIO.underlay(uidoc.Document, uidoc.ActiveView, folder)

        def done(res):
            self.underlay = res
            self.draw()
            self._status(u"Raster underlay read.")
        self._in_revit(u"Reading the view as an image...", work, done)

    def _draw_underlay(self):
        if not self.show_underlay.IsChecked or not self.underlay or self.mode != "dims":
            return
        try:
            from System.Windows.Controls import Image
            from System.Windows.Media import ScaleTransform, Stretch
            from System.Windows.Media.Imaging import BitmapImage, BitmapCacheOption
            path, ((x0, y0), (x1, y1)) = self.underlay
            bmp = BitmapImage()
            bmp.BeginInit()
            bmp.CacheOption = BitmapCacheOption.OnLoad     # the file is not kept open
            bmp.UriSource = System.Uri(path)
            bmp.EndInit()
            img = Image()
            img.Source = bmp
            img.Width, img.Height = x1 - x0, y1 - y0
            img.Stretch = Stretch.Fill
            img.Opacity = 0.45
            img.IsHitTestVisible = False
            img.RenderTransformOrigin = Point(0.5, 0.5)
            img.RenderTransform = ScaleTransform(1, -1)    # the world is y-up; the image is y-down
            Canvas.SetLeft(img, x0)
            Canvas.SetTop(img, y0)
            self.world.Children.Insert(0, img)
        except Exception as ex:
            self._status(u"Could not show the underlay: {0}".format(ex))

    # ------------------------------------------------------------------ settings and presets
    def _fill_settings(self):
        """The Settings tab: every setting of the rule set in groups (ui.form), and the project's presets."""
        from autodim import presets as PS
        from odishared.ui import form as F
        disc = self.snap["disc"]
        store = self.store or PS.loads(None)
        act = PS.find(store, store.get("active")) if store.get("active") else None
        vals = dict((act or {}).get("values") or {})
        vals.update(self.pending.get("settings") or {})
        self.holder = PS.Holder(disc, vals)
        self.settings_panel.Children.Clear()
        self.form = F.Form(self, self.settings_panel, self._on_setting)

        def h():
            return self.holder
        for g in PS.GROUPS:
            self.form.cat(g, g)
            for grp, attr, label, kind, tip, choices in PS.FIELDS:
                if grp != g:
                    continue
                a = attr.replace(".", "__")
                if kind == PS.IN:
                    self.form.num(h, a, label + u" (in)", tip=tip, lo=0.0)
                elif kind == PS.RATIO:
                    self.form.num(h, a, label + u" (%)", tip=tip, k=0.01, lo=0.1, hi=1.0)
                elif kind == PS.BOOL:
                    self.form.check(h, a, label, tip=tip)
                elif kind == PS.CHOICE:
                    self.form.combo(h, a, label, choices, tip=tip)
                else:
                    self._text_row(a, label, tip)
        self.form.load()
        self._quiet = True
        self.preset_combo.Items.Clear()
        self.preset_combo.Items.Add(u"(rule set defaults)")
        for p in store.get("presets", []):
            self.preset_combo.Items.Add(p["name"])
        self.preset_combo.SelectedItem = store.get("active") or u"(rule set defaults)"
        self._quiet = False
        self.preset_hint.Text = (u"Edited, not saved: Save preset... keeps it." if self.pending.get("settings") else
                                 u"{0} rules. Every change replans the preview.".format(disc))

    def _text_row(self, attr, label, tip):
        from System.Windows.Controls import TextBox
        b = TextBox()
        self.form.row(label, b, tip)

        def load():
            b.Text = getattr(self.holder, attr) or u""

        def store():
            setattr(self.holder, attr, b.Text.strip())
        b.LostFocus += lambda s, e: self._on_setting()
        self.form.fields.append((load, store))

    def _on_setting(self):
        from autodim import presets as PS
        if self.form is None or not self.snap:
            return
        self.form.store()
        vals = PS.diff(self.snap["disc"], self.holder.values())
        if vals == (self.pending.get("settings") or {}):
            return
        self.pending["settings"] = vals
        self.preset_hint.Text = u"Edited, not saved: Save preset... keeps it."
        self.refresh()

    def _on_preset(self, sender, e):
        from autodim import presets as PS
        if getattr(self, "_quiet", False) or not self.snap or self.preset_combo.SelectedItem is None:
            return
        name = self.preset_combo.SelectedItem
        p = PS.find(self.store or {}, name)
        if p is None:
            self.pending.pop("settings", None)
            if self.store is not None:
                self.store["active"] = None
        else:
            self.pending["settings"] = dict(p.get("values") or {})
            rules = (p.get("rules") or {}).get(self.snap["disc"])
            if rules:
                self.picked = list(rules)
            w = p.get("window") or {}
            self.theme = w.get("theme", self.theme)
            self.others_chk.IsChecked = bool(w.get("others", True))
            self.show_underlay.IsChecked = bool(w.get("underlay", False))
            self.store["active"] = name
        self.holder = None
        self.refresh()

    def _on_preset_save(self, sender, e):
        from autodim import presets as PS
        if not self.snap or self.holder is None:
            return
        cur = self.preset_combo.SelectedItem
        name = forms.ask_for_string(default=cur if cur and cur != u"(rule set defaults)" else u"Office",
                                    prompt=u"Name of the preset (kept in this project):", title=u"Save preset")
        if not name:
            return
        if self.form is not None:
            self.form.store()
        disc = self.snap["disc"]
        store = self.store or PS.loads(None)
        old = PS.find(store, name) or {}
        rules = dict(old.get("rules") or {})
        rules[disc] = list(self.picked or [])
        pr = PS.new_preset(name, PS.diff(disc, self.holder.values()), rules,
                           {"theme": self.theme, "underlay": bool(self.show_underlay.IsChecked),
                            "others": bool(self.others_chk.IsChecked)})
        store = PS.put(store, pr)

        def work(uidoc):
            from autodim import presets_io as PSIO
            PSIO.save_in_transaction(uidoc.Document, store)
            return name

        def done(nm):
            self.store = store
            self.pending.pop("settings", None)
            self._fill_settings()
            self._status(u"Preset {0} saved in the project and in use (one undo).".format(nm))
        self._in_revit(u"Saving the preset...", work, done)

    def _on_preset_out(self, sender, e):
        from autodim import presets as PS
        name = self.preset_combo.SelectedItem
        if not name or name == u"(rule set defaults)" or not self.store:
            return
        if not forms.alert(u"Take preset {0} out of this project?".format(name), title=u"ODI Auto Dimension",
                           yes=True, no=True):
            return
        store = PS.take_out(dict(self.store), name)

        def work(uidoc):
            from autodim import presets_io as PSIO
            PSIO.save_in_transaction(uidoc.Document, store, u"take out preset")
            return name

        def done(nm):
            self.store = store
            self.pending.pop("settings", None)
            self.holder = None
            self._status(u"Preset {0} taken out (one undo).".format(nm))
            self.refresh()
        self._in_revit(u"Taking the preset out...", work, done)

    # ------------------------------------------------------------------ elevations and sections: check only
    # ------------------------------------------------------------------ dimension type
    def _load_types(self):
        """Read the project's linear dimension types, the one strings are placed with, and what the view's
        dimensions use; fill the picker and the Select others button."""
        disc = (self.snap or {}).get("disc") or (self.check or {}).get("disc")

        def work(uidoc):
            from autodim import revit_io as IO
            doc, view = uidoc.Document, uidoc.ActiveView
            rule = R.RULESETS[disc].dim_type if disc in R.RULESETS else u""
            return {"names": IO.linear_dim_types(doc), "chosen": IO.chosen_dim_type(doc),
                    "default": IO.default_dim_type_name(doc, rule),
                    "usage": dict((k, list(v)) for k, v in IO.dim_type_usage(doc, view).items())}
        self._in_revit(None, work, self._show_types, quiet=True)

    def _show_types(self, ty):
        self.types = ty
        self._filling_types = True
        try:
            self.dimtype_combo.Items.Clear()
            first = ComboBoxItem()
            first.Content = u"Default ({0})".format(ty["default"] or u"project")
            first.Tag = u""
            self.dimtype_combo.Items.Add(first)
            pick = first
            for nm in ty["names"]:
                it = ComboBoxItem()
                it.Content = nm
                it.Tag = nm
                self.dimtype_combo.Items.Add(it)
                if nm == ty["chosen"]:
                    pick = it
            self.dimtype_combo.SelectedItem = pick
        finally:
            self._filling_types = False
        self._show_type_usage()

    def _used_type(self):
        ty = self.types or {}
        return ty.get("chosen") or ty.get("default") or u""

    def _show_type_usage(self):
        ty = self.types or {}
        use = self._used_type()
        usage = ty.get("usage") or {}
        others = sorted((k, len(v)) for k, v in usage.items() if k != use)
        n = sum(c for _k, c in others)
        self.other_types_btn.Visibility = Visibility.Visible if n else Visibility.Collapsed
        self.other_types_btn.Content = u"Select {0} other".format(n)
        self.other_types_btn.ToolTip = (u"Dimensions here not in {0}: ".format(use) +
                                        u", ".join(u"{0} ({1})".format(k, c) for k, c in others) +
                                        u". Select them, then change their type in Revit's Properties.") if n             else u""
        here = u", ".join(u"{0} ({1})".format(k, len(v)) for k, v in sorted(usage.items()))
        self.dimtype_combo.ToolTip = u"Strings are placed with {0}. In this view: {1}.".format(
            use or u"the project default", here or u"no dimensions")

    def _on_dimtype(self, sender, e):
        if getattr(self, "_filling_types", False) or self.types is None:
            return
        it = self.dimtype_combo.SelectedItem
        name = getattr(it, "Tag", u"") or u""

        def work(uidoc):
            from autodim import revit_io as IO
            IO.choose_dim_type(uidoc.Document, name)
            return name

        def done(nm):
            self.types["chosen"] = nm
            self._show_type_usage()
            self._status(u"Strings will be placed with {0}.".format(nm or self.types.get("default") or
                                                                     u"the project default"))
        self._in_revit(None, work, done, quiet=True)

    def _select_other_types(self, sender, e):
        use = self._used_type()
        ids = [i for k, v in ((self.types or {}).get("usage") or {}).items() if k != use for i in v]
        if ids:
            self._select(ids)
            self._status(u"Selected {0} dimension(s) not in {1}: change their type in Properties.".format(
                len(ids), use))

    def _draw_elev(self):
        """An elevation / section: walls and items as outlines, levels and grids, the dimensions there, the planned
        strings (click one to leave it out), and each required item's status."""
        snap = self.check["snap"]
        self.empty_text.Visibility = Visibility.Collapsed
        self.layers = S.build(snap, self.skip, cover_rows=snap.get("coverage", []), show_alts=False)
        for layer in ("base", "emphasis", "purpose", "plan"):
            box = LAYER_BOX.get(layer)
            if box and not getattr(self, box).IsChecked:
                continue
            for p in self.layers[layer]:
                if layer == "plan" and p.style == "dim_old" and not self.show_old.IsChecked:
                    continue
                self._add(p)
        self._apply_transform()

    def _elev_count(self):
        n = len([p for p in self.check["snap"]["planned"] if p["id"] not in self.skip]) \
            if self.check.get("snap") else self.check.get("planned", 0)
        self.apply_btn.IsEnabled = n > 0
        self.apply_btn.Content = u"Place {0} string(s)".format(n)
        return n

    def _show_check(self, chk):
        """An elevation or section: what its type must dimension, what is located and what is missing. Auto
        Dimension plans strings on plans only, so here it is the check, a list to select from, and disciplines."""
        self.check = chk
        self.snap, self.tsnap = None, None
        self.cover_rows = []
        if self.mode_tabs.SelectedItem is not self.tab_dims:
            self.mode = "dims"
            self.mode_tabs.SelectedItem = self.tab_dims
        self.mode_tabs.IsEnabled = False
        self.world.Children.Clear()
        self.overlay.Children.Clear()
        self.view_title.Text = chk["view"]
        self.view_sub.Text = u"{0} rules, {1} scale, {2}: check only".format(chk["disc"], chk["tier"], chk["kind"])
        self.empty_text.Text = chk["report"]
        self.empty_text.Visibility = Visibility.Visible
        self.right_header.Text = u"Required items"
        self.cover_list.Items.Clear()
        for iid, label, need in chk["bad"]:
            li = self._row(SV.FAIL, label, u"{0} missing".format(need))
            li.Tag = iid
            self.cover_list.Items.Add(li)
        nn = chk["n"]
        if chk["has_reqs"]:
            self._sum([SV.FAIL] * nn["missing"] + [SV.WARN] * nn["partial"] + [SV.OK] * nn["covered"],
                      u"{0} {1}, {2} {3}, {4} {5}. Click an item to select it in Revit.".format(
                          SV.word(SV.FAIL), nn["missing"], SV.word(SV.WARN).lower(), nn["partial"],
                          SV.word(SV.OK).lower(), nn["covered"]))
        else:
            self.cover_sum.Text = u"No requirements for this view type yet."
        if chk["unsure"]:
            self.cover_sum.Inlines.Add(Run(u" {0} element(s) of unknown discipline: set it below.".format(chk["unsure"])))
        self.missing_btn.Visibility = Visibility.Visible
        self.missing_btn.IsEnabled = bool(chk["bad"])
        self.unsure_btn.Visibility = Visibility.Visible if chk["unsure"] else Visibility.Collapsed
        if chk.get("snap") and chk["snap"].get("view") != getattr(self, "_elev_view", None):
            self.skip = set()                       # a new view: nothing left out yet
            self.elev_hand = []
            self._elev_view = chk["snap"].get("view")
        elif chk.get("snap"):                       # the same view read again: the strings added by hand stay
            from autodim import elev as EL
            for rec in getattr(self, "elev_hand", None) or []:
                d = EL.dim_from(rec)
                did = u"hand|" + u",".join(u"{0}:{1}".format(r[0], r[1]) for r in d.refs)
                chk["snap"]["planned"].append(S.planned_record(d, {"hand": "hand"}, lambda _d, i=did: i))
        self._elev_count()
        if chk.get("snap"):
            self.draw()
            self.fit()
        rep = chk["report"]
        k = rep.find(u"Place strings adds")
        self.notes_text.Text = rep if chk.get("snap") else (rep[k:] if k >= 0 else u"")   # the drawing covers the report
        self._status(u"{0}: {1} item(s) to dimension.".format(chk["view"], len(chk["bad"])))

    def _apply_elevation(self):
        """Elevations / sections: place the planned strings (levels, openings, heights, across) in one undo."""
        disc = self.check["disc"]
        skip = set(self.skip)
        from autodim import elev as EL
        hand = []
        for rec in getattr(self, "elev_hand", None) or []:
            d = EL.dim_from(rec)
            if u"hand|" + u",".join(u"{0}:{1}".format(r[0], r[1]) for r in d.refs) not in skip:
                hand.append(rec)

        def work(uidoc):
            from Autodesk.Revit.DB import Transaction
            from autodim import check as CK
            doc, view = uidoc.Document, uidoc.ActiveView
            t = Transaction(doc, u"ODI Auto Dimension (elevation)")
            t.Start()
            try:
                _dims, lines = CK.elevation_strings(doc, view, disc, write=True, skip=skip, hand=hand)
                t.Commit()
            except Exception:
                if t.HasStarted() and not t.HasEnded():
                    t.RollBack()
                raise
            return lines

        def done(lines):
            self.notes_text.Text = u"\n".join(lines)
            self._status(lines[0] if lines else u"")
            self.elev_hand = []                     # placed
            self.refresh()
        self._in_revit(u"Placing the strings...", work, done)

    def _on_unsure(self, sender, e):
        """Ask which discipline each unsure family belongs to (Dimension Check's question), then re-read."""
        disc = self.disc

        def work(uidoc):
            from autodim import check as CK
            doc, view = uidoc.Document, uidoc.ActiveView
            d, _ask, tier, kind = CK.profile(doc, view, disc)
            data = CK.run_check(doc, view, d, tier, kind)
            return CK.mark_unsure(doc, data["unsure"]) or [u"Nothing changed."]

        def done(lines):
            self.notes_text.Text = u"\n".join(lines)
            self.refresh()
        self._in_revit(u"Asking for disciplines...", work, done)

    def _on_missing(self, sender, e):
        if not self.snap and not self.check:
            return
        from autodim import assist_io as AIO
        disc = self.snap["disc"] if self.snap else self.check["disc"]

        def work(uidoc):
            return AIO.dimension_missing(uidoc.Document, uidoc.ActiveView, disc)

        def done(lines):
            self.notes_text.Text = u"\n".join(lines)
            self.refresh()
        self._in_revit(u"Dimensioning the missing...", work, done)

    def _on_remove_dim(self, sender, e):
        """Remove the picked flagged dimension from the view: the user's click, one undo."""
        it = self.cover_list.SelectedItem
        if it is None or it.Tag not in getattr(self, "off_rows", {}):
            return
        did = it.Tag
        from autodim import assist_io as AIO

        def work(uidoc):
            return AIO.remove_dimension(uidoc.Document, uidoc.ActiveView, did)

        def done(lines):
            self.notes_text.Text = u"\n".join(lines)
            self.refresh()
        self._in_revit(u"Removing the dimension...", work, done)

    def _on_cover_pick(self, sender, e):
        it = self.cover_list.SelectedItem
        if it is None:
            return
        c = [x for x in self.cover_rows if x["id"] == it.Tag] if self.mode != "tags" else \
            ([{"pt": self.tag_rows[it.Tag]}] if it.Tag in self.tag_rows else [])
        off = getattr(self, "off_rows", {}).get(it.Tag) if self.mode != "tags" else None
        self.remove_dim_btn.Visibility = Visibility.Visible if off else Visibility.Collapsed
        need = self.mode != "tags" and not off and (
            any(x.get("status") != "covered" for x in c) or (self.check is not None and not self.snap))
        self.dim_it_btn.Visibility = Visibility.Visible if need else Visibility.Collapsed
        if off:
            c = [off]
        self._show_far(c[0] if c and c[0].get("where") else None)
        self._select([it.Tag], c[0]["pt"] if c else None)     # Revit zooms to it; the preview stays

    # ------------------------------------------------------------------ located in other views
    def _on_others(self, sender, e):
        if self.snap and self.mode != "tags":
            self._show_far(None)
            self.draw()
            self._fill_right()

    def _show_far(self, row):
        """The Open view button for an item another view locates (first view when several)."""
        self.far_pick = row
        if row is None:
            self.open_view_btn.Visibility = Visibility.Collapsed
            return
        name = row["where"][0][0]
        self.open_view_btn.Content = u"Open {0}".format(name if len(name) <= 48 else name[:45] + u"...")
        self.open_view_btn.ToolTip = u"Open the view, zoom to {0} and select the dimension{1}.".format(
            row["label"], u"" if len(row["where"]) == 1 else
            u" (also located in: " + u"; ".join(w[0] for w in row["where"][1:]) + u")")
        self.open_view_btn.Visibility = Visibility.Visible

    def _far_sources(self):
        """What other views locate this view's items with, whether or not they count now: ({view id: [dimension
        ids]}, all dimension ids, item ids)."""
        rows, _a, _b = S.coverage(self.snap, self.skip, self.add, others=True) if self.snap else ([], 0, 0)
        src, dims, items = {}, set(), set()
        for r in rows:
            for _nm, vid, dids in r.get("where") or []:
                src.setdefault(vid, set()).update(dids)
                dims.update(dids)
                items.add(r["id"])
        return dict((k, sorted(v)) for k, v in src.items()), dims, items

    def _copy_here(self, sender, e):
        sources, dims, items = self._far_sources()
        if not dims:
            return
        if not forms.alert(u"Copy {0} dimension(s) from {1} other view(s) into this view, with the tags those views "
                           u"have for its items? One undo.".format(len(dims), len(sources)),
                           title=u"ODI Auto Dimension", yes=True, no=True):
            return
        vid = self.snap["view_id"]

        def work(uidoc):
            from Autodesk.Revit.DB import Transaction
            from autodim import check as CK
            from autodim import revit_io as IO
            doc = uidoc.Document
            view = doc.GetElement(IO.to_id(vid))
            t = Transaction(doc, u"ODI Auto Dimension: copy from other views")
            t.Start()
            try:
                out = CK.copy_from_views(doc, view, sources, items)
                t.Commit()
            except Exception:
                t.RollBack()
                raise
            return out

        def done(out):
            nd, nt, notes = out
            self.others_chk.IsChecked = False       # this view now stands on its own
            self._status(u"Copied {0} dimension(s) and {1} tag(s) into this view (Ctrl+Z undoes it). "
                         u"Run Clean Up to space them.".format(nd, nt))
            if notes:
                self.notes_text.Text = u"\n".join(notes)
            self.refresh()
        self._in_revit(u"Copying from other views...", work, done)

    def _open_other_view(self, sender, e):
        row = self.far_pick
        if row is None:
            return
        _name, vid, dids = row["where"][0]
        pt, iid = row["pt"], row["id"]

        def work(uidoc):
            from System.Collections.Generic import List
            from Autodesk.Revit.DB import ElementId
            from autodim import revit_io as IO
            from autodim import cleanup as CU
            doc = uidoc.Document
            view = doc.GetElement(IO.to_id(vid))
            if view is None:
                raise Exception(u"That view is gone; Refresh.")
            ids = [IO.to_id(i) for i in dids] + [IO.to_id(iid)]
            box = CU.zoom_box(view, (pt[0], pt[1], pt[0], pt[1]))
            for i in dids:                          # the zoom takes in the dimension too
                d = doc.GetElement(IO.to_id(i))
                bb = d.get_BoundingBox(view) if d is not None else None
                if bb is not None:
                    box = (min(box[0], bb.Min.X), min(box[1], bb.Min.Y), max(box[2], bb.Max.X), max(box[3], bb.Max.Y))
            uidoc.ActiveView = view
            if not CU.zoom_to(uidoc, view, box):
                uidoc.ShowElements(List[ElementId](ids))
            uidoc.Selection.SetElementIds(List[ElementId](ids))
            return view.Name

        def done(nm):
            self._status(u"Opened {0}: the dimension and {1} are selected. Refresh here to read that view."
                         .format(nm, row["label"]))
        self._in_revit(u"Opening the view...", work, done)

    def _point_of(self, i):
        """Where an element is on the preview (coverage, marks, openings), or None."""
        snap = self.snap or ((self.check or {}).get("snap")) or {}
        for r in list(self.cover_rows or []) + list(snap.get("marks", [])):
            if r.get("id") == i and r.get("pt"):
                return r["pt"]
        for op in snap.get("openings", []):
            if op.get("id") == i and op.get("span"):
                a, b = op["span"][0], op["span"][-1]
                return ((a[0] + b[0]) / 2.0, (a[1] + b[1]) / 2.0)
        return None

    def _select(self, ids, pt=None):
        """Select the elements in Revit and zoom Revit to them (the sheet, when the view is on the active sheet)."""
        if pt is None and len(ids) == 1:
            pt = self._point_of(ids[0])
        vid = (self.snap or self.tsnap or ((self.check or {}).get("snap")) or {}).get("view_id")

        def work(uidoc):
            from System.Collections.Generic import List
            from Autodesk.Revit.DB import ElementId
            from autodim import revit_io as IO
            from autodim import cleanup as CU
            lst = List[ElementId]([IO.to_id(i) for i in ids if i < IO.LINK_BASE])
            zoomed, why = None, None
            view = uidoc.Document.GetElement(IO.to_id(vid)) if vid is not None else None
            if view is not None:
                try:
                    if pt is not None:
                        box = (pt[0], pt[1], pt[0], pt[1])
                    else:
                        box = IO.elements_box(uidoc.Document, view, ids)
                    if box is not None:
                        zoomed = CU.zoom_to(uidoc, view, CU.zoom_box(view, box))
                    else:
                        why = u"not shown in the view"
                except Exception as ex:
                    why = u"{0}".format(ex)
            if not zoomed and lst.Count:            # Revit's own zoom
                try:
                    uidoc.ShowElements(lst)
                    zoomed = "show"
                except Exception as ex:
                    why = why or u"{0}".format(ex)
            if any(i >= IO.LINK_BASE for i in ids):  # linked elements: selected by their link references
                from Autodesk.Revit.DB import Reference
                refs = List[Reference]()
                for i in ids:
                    e = IO.element(uidoc.Document, i)
                    if e is None:
                        continue
                    refs.Add(e.ref(Reference(e.elem)) if IO.is_linked(e) else Reference(e))
                try:
                    uidoc.Selection.SetReferences(refs)
                except Exception as ex:
                    why = why or u"{0}".format(ex)
            else:
                uidoc.Selection.SetElementIds(lst)
            return len(ids), zoomed, why

        def done(out):
            n, zoomed, why = out
            if self.snap:
                self._summary()
            if zoomed in ("sheet", "view"):
                self._status(u"Selected {0} and zoomed to it{1}.".format(
                    u"{0} element(s)".format(n) if n != 1 else u"it", u" on the sheet" if zoomed == "sheet" else u""))
            elif zoomed == "show":
                self._status(u"Selected; Revit's Show Elements zoomed{0}.".format(u" ({0})".format(why) if why else u""))
            else:
                self._status(u"Selected, but could not zoom: {0}".format(why or u"no view"))
        self._in_revit(u"Selecting in Revit...", work, done)

    # ------------------------------------------------------------------ tags
    def _on_tab(self, sender, e):
        if getattr(e, "OriginalSource", None) is not self.mode_tabs:
            return                      # a combo or list inside the tab changed, not the tab
        if self.check is not None:
            return                      # elevation / section: the check only
        mode = "tags" if self.mode_tabs.SelectedItem is self.tab_tags else "dims"
        if mode == self.mode:
            return
        self.mode = mode
        self.cover_list.Items.Clear()
        self.draw()
        if self.snap:
            self._fill_right()
            self._summary()

    def _tag_plan(self):
        """{rule key: (to_tag, missing, tagged)} for the rules on, the user's left-outs taken off."""
        from autodim import tags as TG
        ts = self.tsnap or {}
        rules = [TG.RULE_BY_KEY[k] for k in (self.tag_keys or []) if k in TG.RULE_BY_KEY]
        return TG.plan(rules, ts.get("targets", {}), self.tag_skip)

    def _fill_tags(self):
        from autodim import tags as TG
        self.tags_panel.Children.Clear()
        ts = self.tsnap or {}
        if ts.get("error"):
            self.tags_hint.Text = u"Could not read the tags: " + ts["error"].strip().splitlines()[-1]
            return
        for key, label, on, miss, done, note in ts.get("rows", []):
            cb = CheckBox()
            cb.Content = u"{0}  ({1} missing, {2} tagged)".format(label, miss, done) if (miss or done) else label
            if note:
                cb.Content = u"{0}  ({1})".format(label, note)
            cb.IsChecked = bool(on and not note)
            cb.IsEnabled = not note
            cb.Margin = Thickness(0, 2, 0, 2)
            cb.Tag = key
            cb.Click += self._on_tag_rule
            self.tags_panel.Children.Add(cb)
        self.tags_hint.Text = u"{0} plan: the rules on are what this plan type tags. Missing = no tag of that kind " \
            u"in this view.".format((ts.get("purpose") or u"").capitalize())
        if self.tags_legend.Children.Count == 0:
            for slot, text in (("bad", u"To fix: missing, will be tagged"), ("skip", u"Missing: left out"),
                               ("ok", u"Met: already tagged")):
                tb = TextBlock()
                tb.Text = u"\u25A0  " + text
                tb.Foreground = _brush(self._pal(slot)[0])
                self.tags_legend.Children.Add(tb)

    def _on_tag_rule(self, sender, e):
        self.tag_keys = [cb.Tag for cb in self.tags_panel.Children if cb.IsChecked]
        self.draw()
        self._fill_right()
        self._summary()

    def _on_tags_all(self, sender, e):
        self.tag_skip = set()
        self.draw()
        self._fill_right()
        self._summary()

    def _on_tags_none(self, sender, e):
        from autodim import tags as TG
        ts = self.tsnap or {}
        rules = [TG.RULE_BY_KEY[k] for k in (self.tag_keys or []) if k in TG.RULE_BY_KEY]
        for todo, _m, _d in TG.plan(rules, ts.get("targets", {})).values():
            self.tag_skip.update(t.eid for t in todo)
        self.draw()
        self._fill_right()
        self._summary()

    def _marker(self, pt, r, slot, key, square=True, tip=None, hollow=False):
        from System.Windows.Media import RectangleGeometry
        from System.Windows import Rect
        g = RectangleGeometry(Rect(pt[0] - r, pt[1] - r, 2 * r, 2 * r)) if square else \
            EllipseGeometry(Point(pt[0], pt[1]), r, r)
        st, fl = self._pal(slot)
        sh = Path()
        sh.Data = g
        sh.Stroke = _brush(st)
        if not hollow:
            sh.Fill = _brush(fl or st)
        sh.Tag = key
        if tip:
            sh.ToolTip = tip
        self.world.Children.Add(sh)
        self.shapes.append((sh, 1.5))

    def _draw_tags(self):
        from autodim import tags as TG
        ts = self.tsnap or {}
        if not ts.get("targets"):
            return
        scale = self.snap.get("scale", 96)
        r = R.paper_to_model(0.05, scale)
        plan = self._tag_plan()
        on = set(self.tag_keys or [])
        for key in on:
            rule = TG.RULE_BY_KEY.get(key)
            if rule is None:
                continue
            todo = set(t.eid for t in plan.get(key, ([], 0, 0))[0])
            for t in ts["targets"].get(key, []):
                pt = list(t.room_pts.values())[0] if (t.room_pts and rule.mode == TG.TYPE_ROOM) else t.pt
                if t.eid in todo and rule.mode == TG.TYPE_ROOM and not t.tagged:
                    continue            # drawn per room below
                if t.tagged:
                    if self.show_tagged.IsChecked:
                        self._marker(pt, r * 0.6, "ok", None, square=False, tip=u"{0}: {1} (tagged)".format(
                            rule.label, t.label))
                elif t.eid in todo:
                    self._marker(pt, r, "bad", ("tag", t.eid), tip=u"{0}: {1}\nClick to leave it out".format(
                        rule.label, t.label))
                elif t.eid in self.tag_skip:
                    self._marker(pt, r, "skip", ("tag", t.eid), hollow=True,
                                 tip=u"{0}: {1} (left out)\nClick to put it back".format(rule.label, t.label))
            if rule.mode == TG.TYPE_ROOM:
                for t in plan.get(key, ([], 0, 0))[0]:
                    pt = t.room_pts.get(t.tag_room) or t.pt
                    self._marker(pt, r, "bad", ("tag", t.eid), tip=u"{0}: {1}\nClick to leave it out".format(
                        rule.label, t.label))

    def _fill_right_tags(self):
        from autodim import tags as TG
        self.right_header.Text = u"Missing tags"
        self.missing_btn.Visibility = Visibility.Collapsed
        self.unsure_btn.Visibility = Visibility.Collapsed
        self.cover_list.Items.Clear()
        self.tag_rows = {}
        ts = self.tsnap or {}
        plan = self._tag_plan()
        n = 0
        for key in (self.tag_keys or []):
            rule = TG.RULE_BY_KEY.get(key)
            todo = plan.get(key, ([], 0, 0))[0]
            for t in todo:
                lab = t.label if len(t.members or ()) < 2 else u"{0}  x{1} TYP.".format(t.label, len(t.members))
                li = self._row(SV.FAIL, lab, rule.label if rule else key, 250)
                li.Tag = t.eid
                self.cover_list.Items.Add(li)
                self.tag_rows[t.eid] = t.pt
                n += 1
        rest = (u"{0} tag(s) to place. Click a row to find the element; click its marker on the drawing to leave "
                u"it out.".format(n) if n else u"Nothing missing for the rules on.")
        if self.tag_skip:
            rest += u" {0} left out.".format(len(self.tag_skip))
        done = sum(v[2] for k, v in plan.items() if k in (self.tag_keys or []))
        self._sum([SV.FAIL] * n + [SV.OK] * done, rest)

    def _summary_tags(self):
        n = sum(len(v[0]) for v in self._tag_plan().values())
        self._status(u"{0} tag(s) to place{1}. Apply places them and moves each clear (one undo).".format(
            n, u", {0} left out".format(len(self.tag_skip)) if self.tag_skip else u""))
        self.apply_btn.Content = u"Apply tags ({0})".format(n)

    def _apply_tags(self):
        from autodim import tags_io as TGI
        disc, keys, skip = self.snap["disc"], list(self.tag_keys or []), set(self.tag_skip)
        vid = self.snap["view_id"]

        def work(uidoc):
            from autodim import revit_io as IO
            view = uidoc.ActiveView
            if IO.eid(view.Id) != vid:
                return [u"The active view changed since the preview: Refresh first."]
            return TGI.apply(uidoc.Document, view, disc, keys, skip)

        def done(lines):
            self.notes_text.Text = u"\n".join(lines)
            if lines and lines[0].startswith(u"Placed"):
                self.tag_skip = set()
                self.refresh()
            self._status(lines[0] if lines else u"")
        self._in_revit(u"Placing the tags...", work, done)

    # ------------------------------------------------------------------ Revit events
    def on_view_changed(self, sender, args):
        def show():
            if self.snap or self.check:
                self._banner(u"The active view changed: Refresh to work on it.")
        self._ui(show)


def show():
    if forms.activate_open_window(ENVVAR_KEY):
        return
    w = AssistantWindow()
    script.set_envvar(ENVVAR_KEY, w)
    try:
        events.handle("view-activated")(w.on_view_changed)
    except Exception:
        pass
    w.show(modal=False)
    w.refresh()
