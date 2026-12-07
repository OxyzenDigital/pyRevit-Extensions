# -*- coding: utf-8 -*-
"""The cooler plan drawn on a WPF Canvas: seen from the sales floor, the display doors at the bottom.

Walls, display doors, entry door, Camshelving, back-wall shelving, ceiling lights, the aisle and the proposed unit
cooler with its air throw, plus overall dimensions; for a placed cooler also the condensing unit and the pipes. Click an item to select it (callback with its key).
(WPF / IronPython; the geometry is layout.Plan.)"""

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Windows import Point, Thickness
from System.Windows.Controls import Canvas, TextBlock
from System.Windows.Media import DoubleCollection, SolidColorBrush
from System.Windows.Media import Color as WColor
from System.Windows.Shapes import Line, Rectangle

from walkincooler.viewmodel import format_feet_inches

MARGIN = 36.0


def _brush(hexstr, a=255):
    h = hexstr.lstrip("#")
    return SolidColorBrush(WColor.FromArgb(a, int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)))


STYLE = {   # kind: (fill, stroke, stroke width, dashed)
    "wall": ("#9AA3AD", "#5B6570", 1.0, False),
    "mullions": (None, "#2F5F8A", 1.0, False),
    "door": ("#CFE6F7", "#2F5F8A", 1.0, False),
    "entry": ("#FFFFFF", "#5B6570", 1.0, False),
    "shelf": ("#E9E4D8", "#8A7F66", 1.0, False),
    "light": ("#FFF3B0", "#B08F00", 1.0, False),
    "evap": ("#DCEBFF", "#1F6FD1", 1.5, True),
    "aisle": (None, "#3E9C5A", 1.0, True),
    "throw": ("#1F6FD1", None, 0.0, False),
    "cu": (None, "#7A3E9D", 1.5, True),
}
SELECT = "#F28C28"
PIPES = {"suction": "#1F6FD1", "liquid": "#B45309", "condensate": "#3E9C5A"}


class PlanCanvas(object):
    def __init__(self, canvas, on_click):
        self.cv = canvas
        self.on_click = on_click
        self.plan = None
        self.selected = None
        self.s = 1.0
        self.x0 = self.y0 = 0.0
        canvas.SizeChanged += lambda s, e: self.draw()
        canvas.MouseLeftButtonDown += self._clicked

    # -- frame ------------------------------------------------------------------------------------
    def _fit(self):
        p = self.plan
        w = max(50.0, self.cv.ActualWidth - 2 * MARGIN)
        h = max(50.0, self.cv.ActualHeight - 2 * MARGIN)
        self.s = min(w / p.ext_w, h / p.ext_d)
        self.x0 = MARGIN + (w - p.ext_w * self.s) / 2.0
        self.y0 = MARGIN + (h - p.ext_d * self.s) / 2.0

    def _xy(self, u, v):
        return self.x0 + u * self.s, self.y0 + (self.plan.ext_d - v) * self.s

    def _uv(self, x, y):
        return (x - self.x0) / self.s, self.plan.ext_d - (y - self.y0) / self.s

    # -- drawing ----------------------------------------------------------------------------------
    def set_plan(self, plan, selected=None):
        self.plan = plan
        self.selected = selected
        self.draw()

    def select(self, key):
        self.selected = key
        self.draw()

    def draw(self):
        cv = self.cv
        cv.Children.Clear()
        p = self.plan
        if p is None or not p.ok or cv.ActualWidth < 20:
            if p is not None and p.message:
                self._text(p.message, 12, 12, "#6B6B6B", 12)
            return
        self._fit()
        order = ("aisle", "shelf", "light", "evap", "throw", "wall", "mullions", "door", "entry", "cu")
        for kind in order:
            for it in p.items:
                if it.kind == kind:
                    self._item(it)
        for system, (u0, v0), (u1, v1) in p.pipes:
            self._line(*(self._xy(u0, v0) + self._xy(u1, v1) + (PIPES[system], 2.0)))
        self._dims()

    def _item(self, it):
        fill, stroke, sw, dashed = STYLE.get(it.kind, ("#EEEEEE", "#888888", 1.0, False))
        r = it.rect
        x0, y1 = self._xy(r.u0, r.v0)
        x1, y0 = self._xy(r.u1, r.v1)
        sel = self.selected is not None and it.key == self.selected
        if it.kind == "throw":
            ln = Line()
            if it.extra.get("vertical"):
                ln.X1, ln.Y1 = (x0 + x1) / 2.0, y0
                ln.X2, ln.Y2 = (x0 + x1) / 2.0, y1
            else:
                ln.X1, ln.Y1 = x0, (y0 + y1) / 2.0
                ln.X2, ln.Y2 = x1, (y0 + y1) / 2.0
            ln.Stroke = _brush(SELECT if sel else "#1F6FD1")
            ln.StrokeThickness = 1.5
            ln.StrokeDashArray = DoubleCollection([4.0, 3.0])
            self.cv.Children.Add(ln)
            return
        rect = Rectangle()
        rect.Width = max(1.0, x1 - x0)
        rect.Height = max(1.0, y1 - y0)
        if fill:
            rect.Fill = _brush(fill)
        if stroke or sel:
            rect.Stroke = _brush(SELECT if sel else stroke)
            rect.StrokeThickness = 2.5 if sel else sw
        if dashed and not (it.kind == "evap" and it.extra.get("built")):
            rect.StrokeDashArray = DoubleCollection([4.0, 3.0])
        rect.ToolTip = it.label
        Canvas.SetLeft(rect, x0)
        Canvas.SetTop(rect, y0)
        self.cv.Children.Add(rect)
        if it.kind == "aisle" and self.plan.aisle_in is not None and rect.Height > 14:
            self._text(u"Aisle {0:.0f}\"".format(self.plan.aisle_in), x0 + 6, (y0 + y1) / 2.0 - 8, "#3E9C5A", 11)

    def _text(self, txt, x, y, color, size=11):
        tb = TextBlock()
        tb.Text = txt
        tb.FontSize = size
        tb.Foreground = _brush(color)
        Canvas.SetLeft(tb, x)
        Canvas.SetTop(tb, y)
        self.cv.Children.Add(tb)
        return tb

    def _line(self, x1, y1, x2, y2, color="#6B6B6B", width=1.0):
        ln = Line()
        ln.X1, ln.Y1, ln.X2, ln.Y2 = x1, y1, x2, y2
        ln.Stroke = _brush(color)
        ln.StrokeThickness = width
        self.cv.Children.Add(ln)

    def _dims(self):
        p = self.plan
        xa, yb = self._xy(0, 0)
        xb, ya = self._xy(p.ext_w, p.ext_d)
        y = yb + 14
        self._line(xa, y, xb, y)
        self._line(xa, y - 4, xa, y + 4)
        self._line(xb, y - 4, xb, y + 4)
        self._text(format_feet_inches(p.ext_w) + u"  exterior  ·  " + format_feet_inches(p.clear_w) + u" clear",
                   xa + 4, y + 1, "#3C3C3C")
        x = xa - 14
        self._line(x, ya, x, yb)
        self._line(x - 4, ya, x + 4, ya)
        self._line(x - 4, yb, x + 4, yb)
        tb = self._text(format_feet_inches(p.ext_d), 2, (ya + yb) / 2.0 - 8, "#3C3C3C")
        tb.Margin = Thickness(0)
        self._text(u"Display doors (sales floor)", xa, yb + 30, "#2F5F8A", 11)

    # -- input ------------------------------------------------------------------------------------
    def _clicked(self, sender, args):
        if self.plan is None or not self.plan.ok:
            return
        pt = args.GetPosition(self.cv)
        u, v = self._uv(pt.X, pt.Y)
        key = self.plan.hit(u, v)
        self.selected = key
        self.draw()
        if self.on_click is not None:
            self.on_click(key)
