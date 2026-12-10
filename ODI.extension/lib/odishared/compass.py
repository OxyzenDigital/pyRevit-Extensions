# -*- coding: utf-8 -*-
"""The waste-water compass: one WPF control for every tool that builds a drain.

Drawn as the Revit view shows the plan (up = up on the screen in Revit). Click one of the eight points to point
there; drag the arrow round (a rotary slider) for any direction, Shift snaps to 5 degrees; or type the bearing. Auto
leaves the choice to the tool. The value is a bearing (clockwise from the view's up) or None for Auto; flow.py turns
it into the model's direction and the unit's terms.

    cp = Compass(host_panel, on_change=lambda bearing: ...)
    cp.set(90.0)            # or None
    cp.value                # bearing or None
(WPF / IronPython.)"""

import math

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Windows import Point, TextWrapping, Thickness, VerticalAlignment
from System.Windows.Controls import Canvas, CheckBox, Orientation, StackPanel, TextBlock, TextBox
from System.Windows.Input import Cursors, Key, Keyboard, ModifierKeys, Mouse
from System.Windows.Media import PointCollection, SolidColorBrush
from System.Windows.Media import Color as WColor
from System.Windows.Shapes import Ellipse, Line as WLine, Polygon

from odishared import flow as F

SIZE = 112.0
INK = (31, 41, 55)
FAINT = (156, 163, 175)
WATER = (37, 99, 235)


def _brush(rgb, a=255):
    return SolidColorBrush(WColor.FromArgb(a, rgb[0], rgb[1], rgb[2]))


class Compass(object):
    def __init__(self, host, on_change=None, title=u"Waste water flows toward"):
        self.on_change = on_change
        self.value = None
        self._drag = False
        self._quiet = False
        root = StackPanel()
        root.Margin = Thickness(0, 2, 0, 2)
        t = TextBlock()
        t.Text = title
        t.Margin = Thickness(0, 0, 0, 2)
        root.Children.Add(t)
        row = StackPanel()
        row.Orientation = Orientation.Horizontal
        self.cv = Canvas()
        self.cv.Width = self.cv.Height = SIZE
        self.cv.Background = _brush((255, 255, 255), 1)     # hit-testable everywhere
        self.cv.Cursor = Cursors.Hand
        self.cv.MouseLeftButtonDown += self._down
        self.cv.MouseMove += self._move
        self.cv.MouseLeftButtonUp += self._up
        row.Children.Add(self.cv)
        side = StackPanel()
        side.Margin = Thickness(10, 0, 0, 0)
        side.VerticalAlignment = VerticalAlignment.Center
        self.chk_auto = CheckBox()
        self.chk_auto.Content = u"Auto (the tool decides)"
        self.chk_auto.IsChecked = True
        self.chk_auto.Click += self._auto_clicked
        side.Children.Add(self.chk_auto)
        r2 = StackPanel()
        r2.Orientation = Orientation.Horizontal
        r2.Margin = Thickness(0, 6, 0, 0)
        lb = TextBlock()
        lb.Text = u"Bearing "
        lb.VerticalAlignment = VerticalAlignment.Center
        r2.Children.Add(lb)
        self.tb = TextBox()
        self.tb.Width = 46
        self.tb.KeyDown += self._typed
        self.tb.LostFocus += self._typed
        r2.Children.Add(self.tb)
        u = TextBlock()
        u.Text = u" °"
        u.VerticalAlignment = VerticalAlignment.Center
        r2.Children.Add(u)
        side.Children.Add(r2)
        self.txt = TextBlock()
        self.txt.Margin = Thickness(0, 6, 0, 0)
        self.txt.Foreground = _brush((75, 85, 99))
        self.txt.TextWrapping = TextWrapping.Wrap
        self.txt.MaxWidth = 170
        side.Children.Add(self.txt)
        hint = TextBlock()
        hint.Text = u"Click a point, or drag the arrow round (Shift: 5° steps). Up is up in the Revit view."
        hint.TextWrapping = TextWrapping.Wrap
        hint.MaxWidth = 170
        hint.FontSize = 10.5
        hint.Foreground = _brush((107, 114, 128))
        hint.Margin = Thickness(0, 6, 0, 0)
        side.Children.Add(hint)
        row.Children.Add(side)
        root.Children.Add(row)
        host.Children.Add(root)
        self.root = root
        self.draw()

    # -- value ---------------------------------------------------------------------------------------
    def set(self, bearing, notify=False):
        self.value = None if bearing is None else F.norm(bearing)
        self._quiet = True
        try:
            self.chk_auto.IsChecked = self.value is None
            self.tb.Text = u"" if self.value is None else u"{0:g}".format(round(self.value, 1))
        finally:
            self._quiet = False
        self.draw()
        if notify and self.on_change is not None:
            self.on_change(self.value)

    def note(self, text):
        """A line under the bearing: what the tool makes of the direction (the wall, the row end, the turn)."""
        self.txt.Text = text or u""

    @property
    def enabled(self):
        return self.root.IsEnabled

    @enabled.setter
    def enabled(self, on):
        self.root.IsEnabled = bool(on)

    # -- input ---------------------------------------------------------------------------------------
    def _auto_clicked(self, sender, args):
        if self._quiet:
            return
        self.set(None if sender.IsChecked else (self.value if self.value is not None else 0.0), notify=True)

    def _typed(self, sender, args):
        if self._quiet or (hasattr(args, "Key") and args.Key != Key.Enter):
            return
        try:
            b = float(self.tb.Text.replace(u"°", u"").strip())
        except ValueError:
            self.set(self.value)
            return
        if self.value is None or abs(F.signed(b - self.value)) > 1e-6:
            self.set(b, notify=True)

    def _bearing_at(self, p):
        c = SIZE / 2.0
        dx, dy = p.X - c, c - p.Y
        if dx * dx + dy * dy < 36.0:
            return None
        return F.norm(math.degrees(math.atan2(dx, dy)))

    def _down(self, sender, args):
        b = self._bearing_at(args.GetPosition(self.cv))
        if b is None:
            return
        r = math.hypot(args.GetPosition(self.cv).X - SIZE / 2.0, args.GetPosition(self.cv).Y - SIZE / 2.0)
        if r > SIZE / 2.0 - 16.0:                    # on the ring of points: the nearest point
            b = round(b / 45.0) * 45.0
            self.set(b, notify=True)
            args.Handled = True
            return
        self._drag = True
        self.cv.CaptureMouse()
        self._drag_to(args.GetPosition(self.cv), notify=False)
        args.Handled = True

    def _move(self, sender, args):
        if self._drag:
            self._drag_to(args.GetPosition(self.cv), notify=False)

    def _up(self, sender, args):
        if self._drag:
            self._drag = False
            self.cv.ReleaseMouseCapture()
            self._drag_to(args.GetPosition(self.cv), notify=True)

    def _drag_to(self, p, notify):
        b = self._bearing_at(p)
        if b is None:
            return
        step = 5.0 if Keyboard.Modifiers & ModifierKeys.Shift else 1.0
        self.set(round(b / step) * step, notify=notify)

    # -- drawing -------------------------------------------------------------------------------------
    def draw(self):
        cv = self.cv
        cv.Children.Clear()
        c = SIZE / 2.0
        R = c - 4.0
        ring = Ellipse()
        ring.Width = ring.Height = 2 * R
        ring.Stroke = _brush(FAINT)
        ring.StrokeThickness = 1.0
        ring.Fill = _brush((248, 250, 252))
        ring.IsHitTestVisible = False
        Canvas.SetLeft(ring, c - R)
        Canvas.SetTop(ring, c - R)
        cv.Children.Add(ring)

        def at(b, r):
            a = math.radians(b)
            return Point(c + r * math.sin(a), c - r * math.cos(a))

        for k, n in enumerate(F.NAMES):
            b = 45.0 * k
            on = self.value is not None and abs(F.signed(self.value - b)) < 0.05
            p = at(b, R - 9.0)
            dot = Ellipse()
            big = 15.0 if len(n) == 1 else 13.0
            dot.Width = dot.Height = big
            dot.Fill = _brush(WATER if on else (255, 255, 255))
            dot.Stroke = _brush(WATER if on else FAINT)
            dot.IsHitTestVisible = False
            Canvas.SetLeft(dot, p.X - big / 2.0)
            Canvas.SetTop(dot, p.Y - big / 2.0)
            cv.Children.Add(dot)
            tb = TextBlock()
            tb.Text = n
            tb.FontSize = 8.5 if len(n) == 2 else 9.5
            tb.Foreground = _brush((255, 255, 255) if on else INK)
            tb.IsHitTestVisible = False
            Canvas.SetLeft(tb, p.X - (5.0 if len(n) == 2 else 3.0))
            Canvas.SetTop(tb, p.Y - 6.5)
            cv.Children.Add(tb)
        if self.value is None:
            t = TextBlock()
            t.Text = u"AUTO"
            t.FontSize = 10
            t.Foreground = _brush(FAINT)
            t.IsHitTestVisible = False
            Canvas.SetLeft(t, c - 13.0)
            Canvas.SetTop(t, c - 7.0)
            cv.Children.Add(t)
            return
        tip, tail = at(self.value, R - 20.0), at(self.value + 180.0, R - 30.0)
        ln = WLine()
        ln.X1, ln.Y1, ln.X2, ln.Y2 = tail.X, tail.Y, tip.X, tip.Y
        ln.Stroke = _brush(WATER)
        ln.StrokeThickness = 3.0
        ln.IsHitTestVisible = False
        cv.Children.Add(ln)
        head = PointCollection()
        a = math.radians(self.value)
        ux, uy = math.sin(a), -math.cos(a)               # screen direction of the arrow
        px, py = -uy, ux
        for p in (tip, Point(tip.X - ux * 11 + px * 6, tip.Y - uy * 11 + py * 6),
                  Point(tip.X - ux * 11 - px * 6, tip.Y - uy * 11 - py * 6)):
            head.Add(p)
        pg = Polygon()
        pg.Points = head
        pg.Fill = _brush(WATER)
        pg.IsHitTestVisible = False
        cv.Children.Add(pg)
        hub = Ellipse()
        hub.Width = hub.Height = 8
        hub.Fill = _brush(WATER)
        hub.IsHitTestVisible = False
        Canvas.SetLeft(hub, c - 4)
        Canvas.SetTop(hub, c - 4)
        cv.Children.Add(hub)
