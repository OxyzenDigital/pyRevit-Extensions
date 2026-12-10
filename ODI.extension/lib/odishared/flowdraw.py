# -*- coding: utf-8 -*-
"""Where the waste water goes, on a plan Canvas: the drain as a blue line with arrows in the direction of flow, and
the leg out of the building ending in an arrow and "TO SEWER". Used by the restroom and kitchen plan drawings.
(WPF / IronPython.)"""

import math

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Windows import Point
from System.Windows.Controls import Canvas, TextBlock
from System.Windows.Media import DoubleCollection, PointCollection, SolidColorBrush
from System.Windows.Media import Color as WColor
from System.Windows.Shapes import Polygon, Polyline

WATER = (37, 99, 235)
EVERY = 70.0                 # px between the arrows along a run


def _brush(rgb, a=255):
    return SolidColorBrush(WColor.FromArgb(a, rgb[0], rgb[1], rgb[2]))


def _head(cv, tip, ux, uy, size, rgb):
    px, py = -uy, ux
    pc = PointCollection()
    for p in (tip, Point(tip.X - ux * size + px * size * 0.55, tip.Y - uy * size + py * size * 0.55),
              Point(tip.X - ux * size - px * size * 0.55, tip.Y - uy * size - py * size * 0.55)):
        pc.Add(p)
    pg = Polygon()
    pg.Points = pc
    pg.Fill = _brush(rgb)
    pg.IsHitTestVisible = False
    cv.Children.Add(pg)


def _line(cv, pts, rgb, thick, dash=None, alpha=255):
    pc = PointCollection()
    for p in pts:
        pc.Add(p)
    pl = Polyline()
    pl.Points = pc
    pl.Stroke = _brush(rgb, alpha)
    pl.StrokeThickness = thick
    if dash:
        pl.StrokeDashArray = DoubleCollection(dash)
    pl.IsHitTestVisible = False
    cv.Children.Add(pl)


def draw(cv, runs, out=None, label=u"TO SEWER", rgb=WATER):
    """runs: [[Point, ...]] screen points, each in the direction of flow (arrows along them); out: [Point, ...] the
    leg out of the building, ending in a big arrow and the label."""
    for pts in runs:
        if len(pts) < 2:
            continue
        _line(cv, pts, rgb, 2.0, [6.0, 3.0], 200)
        for a, b in zip(pts, pts[1:]):
            dx, dy = b.X - a.X, b.Y - a.Y
            n = math.hypot(dx, dy)
            if n < 18.0:
                continue
            ux, uy = dx / n, dy / n
            k = max(1, int(n / EVERY))
            for i in range(k):
                t = (i + 0.5) / k
                _head(cv, Point(a.X + dx * t + ux * 4.0, a.Y + dy * t + uy * 4.0), ux, uy, 7.0, rgb)
    if out and len(out) >= 2:
        _line(cv, out, rgb, 3.0)
        a, b = out[-2], out[-1]
        n = math.hypot(b.X - a.X, b.Y - a.Y) or 1.0
        ux, uy = (b.X - a.X) / n, (b.Y - a.Y) / n
        _head(cv, Point(b.X + ux * 6.0, b.Y + uy * 6.0), ux, uy, 13.0, rgb)
        tb = TextBlock()
        tb.Text = label
        tb.FontSize = 10
        tb.Foreground = _brush(rgb)
        tb.Background = _brush((255, 255, 255), 215)
        tb.IsHitTestVisible = False
        w = len(label) * 6.0
        Canvas.SetLeft(tb, b.X + ux * 22.0 - w / 2.0)
        Canvas.SetTop(tb, b.Y + uy * 22.0 - 7.0)
        cv.Children.Add(tb)
