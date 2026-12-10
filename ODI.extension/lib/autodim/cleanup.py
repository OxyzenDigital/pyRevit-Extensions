# -*- coding: utf-8 -*-
"""Clean Up Annotations window: a preview of every move over the active view, then Apply (one undo).

The view is read once (tidy_io.read); the plan is worked out again whenever an option changes (pure, quick).
Nothing is written until Apply. The window is modal: Apply closes it and writes in the command's own context."""

import os
import traceback

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.Windows import Point
from System.Windows.Controls import ComboBoxItem, TextBlock, Canvas
from System.Windows.Media import BrushConverter, DoubleCollection, PathFigure, PathGeometry, PolyLineSegment
from System.Windows.Shapes import Path

from pyrevit import forms, revit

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
                    <TextBlock Style="{StaticResource Header}" Text="Legend"/>
                    <StackPanel x:Name="legend_panel"/>
                    <TextBlock Style="{StaticResource Header}" Text="Rules"/>
                    <TextBlock Style="{StaticResource Hint}" Text="Pinned elements never move.&#x0a;Strings over the same stretch are stacked out from what they measure, nearest one first.&#x0a;Text goes clear of other text and lines, and of walls and fixtures where a spot allows.&#x0a;A tag moved far from its element gets a leader.&#x0a;Wheel: zoom. Drag: pan."/>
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
                    <Button x:Name="cancel_btn" Content="Cancel" Margin="0,0,8,0"/>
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
        self.ok = False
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
        self.view_title.Text = view.Name
        self.view_sub.Text = u"{0} dimension strings, {1} tags and notes, 1:{2}".format(
            len(data["strings"]), len(data["annots"]), view.Scale)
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
        self.cancel_btn.Click += lambda s, e: self.Close()
        self.host.SizeChanged += lambda s, e: self._fit_and_draw()
        self.host.MouseWheel += self._wheel
        self.host.MouseLeftButtonDown += self._down
        self.host.MouseMove += self._move
        self.host.MouseLeftButtonUp += self._up
        self._compute()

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
        self.apply_btn.IsEnabled = n > 0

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

    def _wheel(self, sender, e):
        p = e.GetPosition(self.host)
        k = 1.2 if e.Delta > 0 else 1.0 / 1.2
        self.tx = p.X - k * (p.X - self.tx)
        self.ty = p.Y - k * (p.Y - self.ty)
        self.s *= k
        self._draw()

    def _down(self, sender, e):
        self.drag = e.GetPosition(self.host)
        self.host.CaptureMouse()

    def _move(self, sender, e):
        if self.drag is None:
            return
        p = e.GetPosition(self.host)
        self.tx += p.X - self.drag.X
        self.ty += p.Y - self.drag.Y
        self.drag = p
        self._draw()

    def _up(self, sender, e):
        self.drag = None
        self.host.ReleaseMouseCapture()

    def _apply(self, sender, e):
        self.ok = True
        self.Close()


def show():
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
    w.ShowDialog()
    if not w.ok or w.res is None:
        return
    try:
        n = TI.write(doc, w.data, w.res, w.opts)
    except Exception:
        forms.alert(u"Clean up failed; nothing was changed.\n\n" + traceback.format_exc())
        return
    msg = (u"Moved {0} string(s), {1} dimension text(s), {2} tag(s) / note(s); {3} leader(s) added. "
           u"Ctrl+Z undoes it.".format(n["strings"], n["texts"], n["annots"], n["leaders"]))
    try:
        forms.toast(msg, title=u"Clean Up Annotations")
    except Exception:
        forms.alert(msg)
