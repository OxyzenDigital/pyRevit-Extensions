# -*- coding: utf-8 -*-
"""Clean Up Annotations window: a preview of every move over the active view, then Apply (one undo).

The view is read once (tidy_io.read); the plan is worked out again whenever an option changes (pure, quick).
Nothing is written until Apply. The window is modeless: Apply writes in Revit's API context and the window stays
open on the result; Refresh reads the active view again. Clicking a move in the list or on the preview zooms Revit
to it and selects it. Dragging an item on the preview moves it in Revit (one undo each); Clean Up then leaves it
where it was put."""

import os
import traceback

import clr
import System
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.Windows import Point
from System.Windows.Controls import ComboBoxItem, ListBoxItem, TextBlock, Canvas
from System.Windows.Media import BrushConverter, DoubleCollection, PathFigure, PathGeometry, PolyLineSegment
from System.Windows.Shapes import Path

from pyrevit import forms, revit, script, HOST_APP
from pyrevit.revit import events

from autodim import tidy_io as TI
from autodim import textfit as TF

try:
    import odi_theme
except Exception:
    odi_theme = None

_bc = BrushConverter()
COLORS = {
    False: {"model": "#D1D5DB", "line_old": "#A3A3A3", "line_new": "#2563EB", "text_ok": "#16A34A",
            "text_bad": "#DC2626", "text_model": "#D97706", "ann_old": "#A3A3A3", "ann_new": "#C026D3",
            "arrow": "#C026D3"},
    True: {"model": "#4B5563", "line_old": "#737373", "line_new": "#60A5FA", "text_ok": "#4ADE80",
           "text_bad": "#F87171", "text_model": "#FBBF24", "ann_old": "#737373", "ann_new": "#E879F9",
           "arrow": "#E879F9"},
}
SPACINGS = ((u'1/4"', 0.25), (u'3/8"', 0.375), (u'1/2"', 0.5))
ENVVAR_KEY = "ODI_CLEANUP_ANNOTATIONS"
WINDOW_POS_KEY = "ODI_CleanUpAnnotations"
ZOOM_PAD_IN = 1.5           # paper inches around an item when zooming Revit to it
ZOOM_MIN_IN = 4.0           # the zoomed area is at least this wide on paper, so the item reads at a sensible size


def _ui_doc():
    try:
        return HOST_APP.uiapp.ActiveUIDocument
    except Exception:
        return None


def _labels(data):
    """Names for the moves list (Revit API: call in API context). {("annot", id) | ("text", key) | ("string", id):
    text}."""
    out = {}
    for i, e in data["tags"].items():
        t = u""
        for attr in ("TagText", "Text"):
            try:
                t = getattr(e, attr)
                break
            except Exception:
                continue
        t = (t or u"").replace(u"\r", u" ").replace(u"\n", u" ").strip()
        try:
            cat = e.Category.Name
        except Exception:
            cat = u"Annotation"
        out[("annot", i)] = u"{0}: {1}".format(cat, t[:40]) if t else cat
    for st in data["strings"]:
        vals = []
        for t in st.texts:
            fr = data["frames"].get(t.key)
            v = u""
            try:
                v = fr[0].ValueString if fr else u""
            except Exception:
                pass
            out[("text", t.key)] = u"Dimension text " + (v or u"")
            vals.append(v)
        out[("string", st.id)] = u"Dimension string " + u", ".join(x for x in vals[:3] if x) + \
            (u", ..." if len(vals) > 3 else u"")
    return out

BODY = u"""
    <Grid Background="{DynamicResource WindowBrush}">
        <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
        <Grid.ColumnDefinitions><ColumnDefinition Width="260"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
        <Border Grid.Row="0" Grid.ColumnSpan="2" Background="{DynamicResource ToolbarBrush}"
                BorderBrush="{DynamicResource BorderBrush}" BorderThickness="0,0,0,1" Padding="12,8">
            <StackPanel Orientation="Horizontal">
                <TextBlock x:Name="view_title" FontSize="15" FontWeight="SemiBold"/>
                <TextBlock x:Name="view_sub" Margin="12,3,0,0" Foreground="{DynamicResource TextLightBrush}"/>
            </StackPanel>
        </Border>
        <Border Grid.Row="1" Grid.Column="0" BorderBrush="{DynamicResource BorderBrush}" BorderThickness="0,0,1,0">
            <ScrollViewer VerticalScrollBarVisibility="Auto" Padding="12,0,12,12">
                <StackPanel>
                    <TextBlock Style="{StaticResource Header}" Text="Clean up"/>
                    <CheckBox x:Name="do_space" Content="Space parallel dimension strings" IsChecked="True" Margin="0,2"/>
                    <StackPanel Orientation="Horizontal" Margin="20,2,0,4">
                        <TextBlock Text="Spacing on paper:" VerticalAlignment="Center" Margin="0,0,6,0"/>
                        <ComboBox x:Name="spacing_combo" Width="70"/>
                    </StackPanel>
                    <CheckBox x:Name="do_text" Content="Dimension text clear" IsChecked="True" Margin="0,2"/>
                    <CheckBox x:Name="do_annots" Content="Tags and text notes clear" IsChecked="True" Margin="0,2"/>
                    <CheckBox x:Name="only_sel" Content="Only the selected elements" IsChecked="False" Margin="0,8,0,2"/>
                    <TextBlock Style="{StaticResource Header}" Text="Result"/>
                    <TextBlock x:Name="summary" Style="{StaticResource Hint}"/>
                    <TextBlock Style="{StaticResource Header}" Text="Moves - click one to zoom to it in Revit"/>
                    <ListBox x:Name="moves_list" MaxHeight="260" Background="{DynamicResource ControlBrush}"
                             BorderBrush="{DynamicResource BorderBrush}" Foreground="{DynamicResource TextBrush}"
                             ScrollViewer.HorizontalScrollBarVisibility="Disabled"/>
                    <TextBlock Style="{StaticResource Header}" Text="Legend"/>
                    <StackPanel x:Name="legend_panel"/>
                    <TextBlock Style="{StaticResource Header}" Text="Rules"/>
                    <TextBlock Style="{StaticResource Hint}" Text="Pinned elements never move.&#x0a;Strings over the same stretch are stacked out from what they measure, nearest one first.&#x0a;Text goes clear of other text and lines, and of walls and fixtures where a spot allows.&#x0a;A tag moved far from its element gets a leader.&#x0a;Wheel: zoom. Drag empty space: pan.&#x0a;Click an item: zoom Revit to it.&#x0a;Drag an item: move it in Revit; Clean Up then leaves it there."/>
                </StackPanel>
            </ScrollViewer>
        </Border>
        <Border x:Name="host" Grid.Row="1" Grid.Column="1" ClipToBounds="True" Background="{DynamicResource ControlBrush}">
            <Canvas x:Name="world"/>
        </Border>
        <Border Grid.Row="2" Grid.ColumnSpan="2" Background="{DynamicResource FooterBrush}"
                BorderBrush="{DynamicResource BorderBrush}" BorderThickness="0,1,0,0" Padding="12,8">
            <DockPanel>
                <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                    <Button x:Name="refresh_btn" Content="Refresh" Margin="0,0,8,0"
                            ToolTip="Read the active view again (after editing it, or to work on another view)"/>
                    <Button x:Name="cancel_btn" Content="Close" Margin="0,0,8,0"/>
                    <Button x:Name="apply_btn" Content="Apply" Style="{StaticResource PrimaryButtonStyle}" MinWidth="110"/>
                </StackPanel>
                <TextBlock x:Name="status_text" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
            </DockPanel>
        </Border>
    </Grid>
</Window>
"""


def _xaml():
    """The Auto Dimension window's resources (brushes, styles) with this window's body."""
    src = open(os.path.join(os.path.dirname(__file__), "assistant.xaml"), "rb").read().decode("utf-8")
    head = src[:src.index(u"</Window.Resources>") + len(u"</Window.Resources>")]
    head = head.replace(u'Title="ODI Auto Dimension"', u'Title="ODI Clean Up Annotations"')
    head = head.replace(u'Width="1280"', u'Width="1100"').replace(u'Height="800"', u'Height="720"')
    return head + BODY


def _brush(h):
    return _bc.ConvertFromString(h)


class CleanupWindow(forms.WPFWindow):

    def apply_contrast_foregrounds(self):
        """Off: our brushes are set by the theme."""

    def __init__(self, doc, view, data, selection):
        forms.WPFWindow.__init__(self, _xaml(), literal_string=True, handle_esc=True, set_owner=True)
        self.doc, self.view, self.data, self.selection = doc, view, data, selection
        self.view_id = view.Id
        self.doc_title = doc.Title
        self.labels = _labels(data)
        self.closing = False
        self.busy = False
        self.picked = None              # the item clicked: highlighted in the preview
        self.down_at = None             # (point, item key or None) where the mouse went down
        self.drag_key = None            # the item being dragged, and its offset (model feet)
        self.drag_off = (0.0, 0.0)
        self.fixed = set()              # items placed by hand: Clean Up leaves them
        self._mark_fixed(data)
        self.res = None
        self.opts = {}
        self.dark = False
        if odi_theme is not None:
            try:
                self.dark = bool(odi_theme.resolve_is_dark(u"Auto"))
                odi_theme.apply_window_theme(self, self.dark)
            except Exception:
                pass
        self.s, self.tx, self.ty = 1.0, 0.0, 0.0
        self.drag = None
        self._titles()
        for label, v in SPACINGS:
            it = ComboBoxItem()
            it.Content = label
            it.Tag = v
            self.spacing_combo.Items.Add(it)
        self.spacing_combo.SelectedIndex = 1
        self.only_sel.IsEnabled = bool(selection)
        self.only_sel.IsChecked = bool(selection)
        self._legend()
        for cb in (self.do_space, self.do_text, self.do_annots, self.only_sel):
            cb.Click += self._changed
        self.spacing_combo.SelectionChanged += self._changed
        self.apply_btn.Click += self._apply
        self.refresh_btn.Click += self._refresh
        self.cancel_btn.Click += lambda s, e: self.Close()
        self.moves_list.SelectionChanged += self._on_list
        self.Closed += self._on_closed
        try:
            script.restore_window_position(self, WINDOW_POS_KEY)
        except Exception:
            pass
        self.host.SizeChanged += lambda s, e: self._fit_and_draw()
        self.host.MouseWheel += self._wheel
        self.host.MouseLeftButtonDown += self._down
        self.host.MouseMove += self._move
        self.host.MouseLeftButtonUp += self._up
        self._compute()

    def _titles(self):
        self.view_title.Text = self.view.Name
        self.view_sub.Text = u"{0} dimension strings, {1} tags and notes, 1:{2}".format(
            len(self.data["strings"]), len(self.data["annots"]), self.view.Scale)

    def _on_closed(self, sender, args):
        self.closing = True
        try:
            script.save_window_position(self, WINDOW_POS_KEY)
        except Exception:
            pass
        try:
            script.set_envvar(ENVVAR_KEY, None)
        except Exception:
            pass

    # ---------------------------------------------------------------- Revit context
    def _ui(self, fn):
        if self.closing:
            return
        if self.Dispatcher.CheckAccess():
            fn()
        else:
            self.Dispatcher.BeginInvoke(System.Action(fn))

    def _in_revit(self, label, work, done=None):
        """Run work(uidoc) in Revit's API context, then done(result) on the window thread."""
        if self.busy:
            self.status_text.Text = u"Busy - one moment."
            return
        self.busy = True
        self.status_text.Text = label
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
                if err:
                    self.status_text.Text = u"Failed: " + err.strip().splitlines()[-1]
                    self.apply_btn.IsEnabled = bool(self.res and self._n_moves())
                elif done:
                    done(res)
                else:
                    self.apply_btn.IsEnabled = bool(self.res and self._n_moves())
            self._ui(back)
        if not events.execute_in_revit_context(run):
            self.busy = False
            self.status_text.Text = u"Revit is busy - finish the current command and try again."
            self.apply_btn.IsEnabled = bool(self.res and self._n_moves())

    def _same_doc(self, uidoc):
        if uidoc.Document.Title != self.doc_title:
            raise Exception(u"Switch back to {0} first (or Refresh to work on this one).".format(self.doc_title))
        return uidoc.Document

    def _n_moves(self):
        r = self.res
        return len(r["strings"]) + len(r["texts"]) + len(r["annots"])

    # ---------------------------------------------------------------- plan
    def _changed(self, sender, e):
        self._compute()
        self._draw()

    def _compute(self):
        it = self.spacing_combo.SelectedItem
        self.opts = {"space": bool(self.do_space.IsChecked), "text": bool(self.do_text.IsChecked),
                     "annots": bool(self.do_annots.IsChecked),
                     "spacing_in": it.Tag if it is not None else 0.375}
        self.data["only"] = set(self.selection) if (self.only_sel.IsChecked and self.selection) else None
        self.res = TI.plan(self.data, self.opts)
        r = self.res
        n = len(r["strings"]) + len(r["texts"]) + len(r["annots"])
        lines = [u"Overlaps: {0} now, {1} after.".format(r["before"], r["after"]),
                 u"Strings moved apart: {0}".format(len(r["strings"])),
                 u"Dimension texts moved: {0}".format(len(r["texts"])),
                 u"Tags and notes moved: {0}".format(len(r["annots"]))]
        if r["on_model"]:
            lines.append(u"On a wall or fixture (no clear spot): {0}".format(len(r["on_model"])))
        if r["stuck"]:
            lines.append(u"No clear spot, left where they are: {0}".format(len(r["stuck"])))
        self.summary.Text = u"\n".join(lines)
        self.status_text.Text = (u"{0} move(s). Nothing changes in Revit until Apply.".format(n) if n
                                 else u"Nothing to move.")
        self.apply_btn.IsEnabled = n > 0 and not self.busy
        self._fill_moves()

    def _fill_moves(self):
        """The moves list: what moves, then what has no clear spot (worth a look)."""
        r = self.res
        self.moves_list.Items.Clear()
        rows = []
        for i in r["annots"]:
            rows.append((("annot", i), u""))
        for k in r["texts"]:
            rows.append((("text", k), u""))
        for i in r["strings"]:
            rows.append((("string", i), u""))
        seen = set(k for k, _p in rows)
        for k in r["on_model"]:
            key = ("text", k) if ("text", k) in self.labels else ("annot", k)
            if key not in seen:
                rows.append((key, u"On a wall or fixture: "))
                seen.add(key)
        for k in r["stuck"]:
            key = ("text", k) if ("text", k) in self.labels else ("annot", k)
            if key not in seen:
                rows.append((key, u"No clear spot: "))
                seen.add(key)
        for key, pre in rows:
            it = ListBoxItem()
            it.Content = pre + self.labels.get(key, u"{0} {1}".format(key[0], key[1]))
            it.Tag = key
            self.moves_list.Items.Add(it)

    # ---------------------------------------------------------------- drawing
    def _legend(self):
        c = COLORS[self.dark]
        for key, text in (("model", u"Walls, fixtures, doors"), ("line_old", u"Before (where it is now)"),
                          ("line_new", u"Dimension line after"), ("text_ok", u"Dimension text after"),
                          ("text_model", u"Text on a wall or fixture"), ("text_bad", u"No clear spot"),
                          ("ann_new", u"Tag or note after")):
            tb = TextBlock()
            tb.Text = u"■  " + text
            tb.Foreground = _brush(c[key])
            self.legend_panel.Children.Add(tb)

    def _bounds(self):
        xs, ys = [], []
        for s in self.data["strings"]:
            b = s.line_box()
            xs += [b[0], b[2]]
            ys += [b[1], b[3]]
        for a in self.data["annots"]:
            xs += [a.box[0], a.box[2]]
            ys += [a.box[1], a.box[3]]
        if not xs:
            return None
        return min(xs), min(ys), max(xs), max(ys)

    def _fit_and_draw(self):
        bb = self._bounds()
        w, h = self.host.ActualWidth, self.host.ActualHeight
        if bb is None or w <= 0 or h <= 0:
            return
        dx, dy = max(bb[2] - bb[0], 1.0), max(bb[3] - bb[1], 1.0)
        self.s = 0.92 * min(w / dx, h / dy)
        self.tx = (w - self.s * (bb[0] + bb[2])) / 2.0
        self.ty = (h + self.s * (bb[1] + bb[3])) / 2.0
        self._draw()

    def _p(self, x, y):
        return Point(self.s * x + self.tx, -self.s * y + self.ty)

    def _poly(self, pts, color, closed=True, thick=1.0, dash=False, fill=None):
        fig = PathFigure()
        fig.StartPoint = self._p(*pts[0])
        seg = PolyLineSegment()
        for q in pts[1:]:
            seg.Points.Add(self._p(*q))
        fig.Segments.Add(seg)
        fig.IsClosed = closed
        g = PathGeometry()
        g.Figures.Add(fig)
        p = Path()
        p.Data = g
        p.Stroke = _brush(color)
        p.StrokeThickness = thick
        if fill:
            p.Fill = _brush(fill)
        if dash:
            p.StrokeDashArray = DoubleCollection([3.0, 3.0])
        self.world.Children.Add(p)

    def _box(self, b, color, thick=1.0, dash=False, fill=None):
        self._poly([(b[0], b[1]), (b[2], b[1]), (b[2], b[3]), (b[0], b[3])], color, True, thick, dash, fill)

    def _draw(self):
        if self.res is None:
            return
        c = COLORS[self.dark]
        self.world.Children.Clear()
        bb = self._bounds()
        for b in self.data["soft"]:
            if bb is None or TF.overlap(b, (bb[0], bb[1], bb[2], bb[3])):
                self._box(b, c["model"], 0.6)
        r = self.res
        stuck, on_model = set(r["stuck"]), set(r["on_model"])
        for s in self.data["strings"]:
            mv = r["strings"].get(s.id)
            ob = s.line_box()
            if mv:
                self._box(ob, c["line_old"], 1.0, dash=True)
                self._box((ob[0] + mv[0], ob[1] + mv[1], ob[2] + mv[0], ob[3] + mv[1]), c["line_new"], 1.6)
            else:
                self._box(ob, c["line_old"], 1.0)
            for t in s.texts:
                if t.key in r["texts"]:
                    self._box(t.box(), c["line_old"], 0.8, dash=True)
                    nb = t.box(r["texts"][t.key])
                    col = c["text_model"] if t.key in on_model else c["text_ok"]
                    self._box(nb, col, 1.4)
                elif mv:
                    self._box(t.box((t.c[0] + mv[0], t.c[1] + mv[1])), c["text_ok"], 1.0)
                else:
                    self._box(t.box(), c["text_bad"] if t.key in stuck else c["line_old"], 1.0)
        for a in self.data["annots"]:
            mv = r["annots"].get(a.id)
            if mv:
                self._box(a.box, c["ann_old"], 0.8, dash=True)
                nb = (a.box[0] + mv[0], a.box[1] + mv[1], a.box[2] + mv[0], a.box[3] + mv[1])
                self._box(nb, c["ann_new"], 1.6)
                ca = ((a.box[0] + a.box[2]) / 2.0, (a.box[1] + a.box[3]) / 2.0)
                self._poly([ca, (ca[0] + mv[0], ca[1] + mv[1])], c["arrow"], closed=False, thick=1.0)
            else:
                self._box(a.box, c["text_bad"] if a.id in stuck else c["ann_old"], 1.0)
        # the item clicked, and the one being dragged (where it will land)
        for key, col, off in ((self.picked, c["line_new"], (0.0, 0.0)),
                              (self.drag_key if self.drag_key and self.drag_key[0] != "pan" else None,
                               c["arrow"], self.drag_off)):
            if key is None:
                continue
            b0, b1 = self._boxes(key)
            b = b1 or b0
            if b is not None:
                self._box((b[0] + off[0], b[1] + off[1], b[2] + off[0], b[3] + off[1]), col, 2.4)

    def _wheel(self, sender, e):
        p = e.GetPosition(self.host)
        k = 1.2 if e.Delta > 0 else 1.0 / 1.2
        self.tx = p.X - k * (p.X - self.tx)
        self.ty = p.Y - k * (p.Y - self.ty)
        self.s *= k
        self._draw()

    def _down(self, sender, e):
        p = e.GetPosition(self.host)
        self.down_at = (p, self._hit(p.X, p.Y))
        self.drag = p
        self.drag_key, self.drag_off = None, (0.0, 0.0)
        self.host.CaptureMouse()

    def _move(self, sender, e):
        if self.drag is None or self.down_at is None:
            return
        p = e.GetPosition(self.host)
        p0, key = self.down_at
        if self.drag_key is None and abs(p.X - p0.X) + abs(p.Y - p0.Y) < 4:
            return                      # not a drag yet: may still be a click
        if key is not None and not self.busy:
            self.drag_key = key         # an item: drag it
            self.drag_off = ((p.X - p0.X) / self.s, -(p.Y - p0.Y) / self.s)
            self._draw()
            return
        self.drag_key = ("pan",)        # empty canvas: pan
        self.tx += p.X - self.drag.X
        self.ty += p.Y - self.drag.Y
        self.drag = p
        self._draw()

    def _up(self, sender, e):
        self.host.ReleaseMouseCapture()
        down, key, off = self.down_at, self.drag_key, self.drag_off
        self.drag, self.down_at, self.drag_key, self.drag_off = None, None, None, (0.0, 0.0)
        if down is None:
            return
        if key is None:                 # a click
            if down[1] is not None:
                self._go_to(down[1])
            return
        if key[0] != "pan":
            self._drop(key, off)

    # ---------------------------------------------------------------- moving by hand
    def _mark_fixed(self, data):
        """Items placed by hand stay put: tags and notes, strings, a string's texts."""
        for a in data["annots"]:
            if ("annot", a.id) in self.fixed:
                a.movable = False
        for st in data["strings"]:
            if ("string", st.id) in self.fixed:
                st.movable = False
            if ("texts", st.id) in self.fixed:
                st.texts_fixed = True

    def _drop(self, key, off):
        """Move the dragged item in Revit: from where the preview shows it (after Clean Up's plan) by the drag."""
        r, data = self.res, self.data
        one = {"strings": {}, "texts": {}, "annots": {}, "leader": {}}
        kind = key[0]
        if kind == "annot":
            a = [x for x in data["annots"] if x.id == key[1]]
            if not a or not a[0].movable and ("annot", key[1]) not in self.fixed:
                self.status_text.Text = u"That one is pinned in Revit - unpin it to move it."
                self._draw()
                return
            mv = r["annots"].get(key[1], (0.0, 0.0))
            one["annots"][key[1]] = (mv[0] + off[0], mv[1] + off[1])
            one["leader"][key[1]] = bool(a[0].leader)
            fix = ("annot", key[1])
        elif kind == "string":
            st = [x for x in data["strings"] if x.id == key[1]][0]
            if not st.movable and ("string", st.id) not in self.fixed:
                self.status_text.Text = u"That string is pinned in Revit - unpin it to move it."
                self._draw()
                return
            k = off[0] * st.n[0] + off[1] * st.n[1]          # a string moves across itself only
            mv = r["strings"].get(st.id, (0.0, 0.0))
            one["strings"][st.id] = (mv[0] + k * st.n[0], mv[1] + k * st.n[1])
            fix = ("string", st.id)
        else:
            st = [x for x in data["strings"] if any(t.key == key[1] for t in x.texts)][0]
            t = [x for x in st.texts if x.key == key[1]][0]
            if getattr(st, "texts_fixed", False) and ("texts", st.id) not in self.fixed:
                self.status_text.Text = u"Revit does not let this dimension's text move."
                self._draw()
                return
            mv = r["strings"].get(st.id, (0.0, 0.0))
            c = r["texts"].get(t.key, (t.c[0] + mv[0], t.c[1] + mv[1]))
            if st.id in r["strings"]:
                one["strings"][st.id] = mv            # its string's planned move comes along
            one["texts"][t.key] = (c[0] + off[0], c[1] + off[1])
            fix = ("texts", st.id)
        name = self.labels.get(key, u"")

        def work(uidoc):
            doc = self._same_doc(uidoc)
            TI.write(doc, data, one, self.opts, name=u"ODI Clean Up: move by hand")
            view = doc.GetElement(self.view_id)
            fresh = TI.read(doc, view)
            return fresh, _labels(fresh), view

        def done(out):
            fresh, labels, view = out
            self.fixed.add(fix)
            self._mark_fixed(fresh)
            self.data, self.labels, self.view = fresh, labels, view
            self.picked = key
            self._compute()
            self._draw()
            self.status_text.Text = (u"Moved " + name + u" in Revit (Ctrl+Z undoes it). Clean Up leaves it there. "
                                     u"{0} other move(s) still to Apply.".format(self._n_moves()))
        self._in_revit(u"Moving it in Revit...", work, done)

    # ---------------------------------------------------------------- find, zoom, select
    def _boxes(self, key):
        """(box now, box after) of an item in model feet."""
        r, kind = self.res, key[0]
        if kind == "annot":
            a = [x for x in self.data["annots"] if x.id == key[1]]
            if not a:
                return None, None
            b, mv = a[0].box, r["annots"].get(key[1])
            return b, ((b[0] + mv[0], b[1] + mv[1], b[2] + mv[0], b[3] + mv[1]) if mv else None)
        for st in self.data["strings"]:
            mv = r["strings"].get(st.id)
            if kind == "string" and st.id == key[1]:
                b = st.line_box()
                return b, ((b[0] + mv[0], b[1] + mv[1], b[2] + mv[0], b[3] + mv[1]) if mv else None)
            if kind == "text":
                for t in st.texts:
                    if t.key == key[1]:
                        if t.key in r["texts"]:
                            return t.box(), t.box(r["texts"][t.key])
                        if mv:
                            return t.box(), t.box((t.c[0] + mv[0], t.c[1] + mv[1]))
                        return t.box(), None
        return None, None

    def _element_id(self, key):
        return key[1][0] if key[0] == "text" else key[1]

    def _hit(self, px, py):
        """The item under a click on the preview: tags and notes first, then dimension text, then strings."""
        x, y = (px - self.tx) / self.s, (self.ty - py) / self.s
        pad = 4.0 / self.s
        best = None
        keys = [("annot", a.id) for a in self.data["annots"]]
        keys += [("text", t.key) for st in self.data["strings"] for t in st.texts]
        keys += [("string", st.id) for st in self.data["strings"]]
        for rank, key in enumerate(keys):
            for b in self._boxes(key):
                if b is None:
                    continue
                if b[0] - pad <= x <= b[2] + pad and b[1] - pad <= y <= b[3] + pad:
                    area = (b[2] - b[0]) * (b[3] - b[1])
                    order = 0 if key[0] == "annot" else (1 if key[0] == "text" else 2)
                    if best is None or (order, area) < best[0]:
                        best = ((order, area), key)
        return best[1] if best else None

    def _on_list(self, sender, e):
        it = self.moves_list.SelectedItem
        if it is not None and it.Tag is not None:
            self._go_to(it.Tag, from_list=True)

    def _go_to(self, key, from_list=False):
        """Highlight the item, centre the preview on it, and zoom Revit to it (now and after) with it selected."""
        b0, b1 = self._boxes(key)
        if b0 is None:
            return
        bs = [b for b in (b0, b1) if b is not None]
        box = (min(b[0] for b in bs), min(b[1] for b in bs), max(b[2] for b in bs), max(b[3] for b in bs))
        self.picked = key
        if not from_list:
            for it in self.moves_list.Items:
                if it.Tag == key:
                    self.moves_list.SelectionChanged -= self._on_list
                    self.moves_list.SelectedItem = it
                    self.moves_list.ScrollIntoView(it)
                    self.moves_list.SelectionChanged += self._on_list
                    break
        w, h = self.host.ActualWidth, self.host.ActualHeight
        if w > 0 and h > 0:
            span = max(box[2] - box[0], box[3] - box[1], 1e-6)
            self.s = max(self.s, min(w, h) / (span * 4.0))
            cx, cy = (box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0
            self.tx = w / 2.0 - self.s * cx
            self.ty = h / 2.0 + self.s * cy
        self._draw()
        eid = self._element_id(key)
        ft = self.view.Scale / 12.0             # model feet per paper inch
        pad = ZOOM_PAD_IN * ft
        half = ZOOM_MIN_IN * ft / 2.0
        cx, cy = (box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0
        x0, x1 = min(box[0] - pad, cx - half), max(box[2] + pad, cx + half)
        y0, y1 = min(box[1] - pad, cy - half), max(box[3] + pad, cy + half)
        name = self.labels.get(key, u"")

        def work(uidoc):
            from System.Collections.Generic import List
            from Autodesk.Revit.DB import ElementId, XYZ
            from autodim import revit_io as IO
            doc = self._same_doc(uidoc)
            view = doc.GetElement(self.view_id)
            if uidoc.ActiveView.Id != self.view_id:
                uidoc.ActiveView = view
            for uv in uidoc.GetOpenUIViews():
                if uv.ViewId == self.view_id:
                    uv.ZoomAndCenterRectangle(XYZ(x0, y0, 0), XYZ(x1, y1, 0))
                    break
            uidoc.Selection.SetElementIds(List[ElementId]([IO.to_id(eid)]))
            return True

        self._in_revit(u"Zooming to it in Revit...", work,
                       lambda _r: self._done_status(u"Zoomed to " + name + u" (selected in Revit)."))

    def _done_status(self, text):
        self.status_text.Text = text
        self.apply_btn.IsEnabled = bool(self.res and self._n_moves())

    # ---------------------------------------------------------------- apply, refresh
    def _apply(self, sender, e):
        res, opts, data = self.res, dict(self.opts), self.data
        only = data.get("only")

        def work(uidoc):
            doc = self._same_doc(uidoc)
            n = TI.write(doc, data, res, opts)
            view = doc.GetElement(self.view_id)
            fresh = TI.read(doc, view)
            return n, fresh, _labels(fresh), view

        def done(out):
            n, fresh, labels, view = out
            self.data, self.labels, self.view = fresh, labels, view
            self.picked = None
            self._titles()
            self._compute()
            self._draw()
            self.status_text.Text = (u"Applied: {0} string(s), {1} dimension text(s), {2} tag(s) / note(s) moved; "
                                     u"{3} leader(s) added. Ctrl+Z in Revit undoes it. Still to move: {4}.".format(
                                         n["strings"], n["texts"], n["annots"], n["leaders"], self._n_moves()))
        self._in_revit(u"Applying in Revit...", work, done)

    def _refresh(self, sender, e):
        def work(uidoc):
            doc = uidoc.Document
            view = doc.ActiveView
            from Autodesk.Revit.DB import ViewType
            if view.ViewType in (ViewType.ThreeD, ViewType.Schedule, ViewType.DrawingSheet,
                                 ViewType.ProjectBrowser):
                raise Exception(u"Open a plan, section, elevation or detail view first.")
            sel = [i.Value for i in uidoc.Selection.GetElementIds()]
            fresh = TI.read(doc, view)
            return doc, view, fresh, _labels(fresh), sel

        def done(out):
            doc, view, fresh, labels, sel = out
            self.doc, self.view, self.data, self.labels, self.selection = doc, view, fresh, labels, sel
            self.view_id, self.doc_title = view.Id, doc.Title
            self.picked = None
            self.only_sel.IsEnabled = bool(sel)
            self.only_sel.IsChecked = bool(sel) and bool(self.only_sel.IsChecked)
            self._titles()
            self._compute()
            self._fit_and_draw()
        self._in_revit(u"Reading the view...", work, done)


def show():
    if forms.activate_open_window(ENVVAR_KEY):
        return
    doc = revit.doc
    view = doc.ActiveView
    try:
        from Autodesk.Revit.DB import ViewType
        if view.ViewType in (ViewType.ThreeD, ViewType.Schedule, ViewType.DrawingSheet, ViewType.ProjectBrowser):
            forms.alert(u"Open a plan, section, elevation or detail view first.")
            return
    except Exception:
        pass
    sel = [i.Value for i in revit.uidoc.Selection.GetElementIds()]
    data = TI.read(doc, view)
    if not data["strings"] and not data["annots"]:
        forms.alert(u"No dimensions, tags or text notes in this view.")
        return
    w = CleanupWindow(doc, view, data, sel)
    script.set_envvar(ENVVAR_KEY, w)
    w.show(modal=False)
