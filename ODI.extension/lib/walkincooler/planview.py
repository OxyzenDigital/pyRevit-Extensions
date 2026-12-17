# -*- coding: utf-8 -*-
"""The cooler plan drawn on a WPF Canvas: seen from the sales floor, the display doors at the bottom.

Walls, display doors, entry door, Camshelving, back-wall shelving, ceiling lights, the aisle and the proposed unit
cooler with its air throw, plus overall dimensions; for a placed cooler also the condensing unit and the pipes. Click an item to select it (callback with its key).
(WPF / IronPython; the geometry is layout.Plan.)"""

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Windows import Size, TextWrapping, Thickness
from System.Windows.Controls import Canvas, TextBlock
from System.Windows.Media import DoubleCollection
from System.Windows.Shapes import Line, Rectangle, Shape

from walkincooler.viewmodel import format_feet_inches
from odishared.ui import review as UR
from odishared.ui import theme as UT

MARGIN = 36.0
MARGIN_L = 56.0                  # an L has dimensions on every side


def _brush(hexstr, a=255):
    return UT.brush(hexstr, a)


def _paint(el, prop, color):
    """A drawing colour ("#RRGGBB"), or a kit brush by name ("KitText"): text and dimension lines follow the theme."""
    if color.startswith("Kit"):
        el.SetResourceReference(prop, color)
    else:
        el.SetValue(prop, _brush(color))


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
    "beside": ("#D5D9DE", "#5B6570", 1.0, True),      # the edge of a unit standing against this one
    "sink": ("#BFE3D0", "#2E7D5B", 1.5, False),       # the floor sink the drain runs to
}
SELECT = "#F28C28"
ROOM_SIDES = {   # style: (color, width, dashed, tip)
    "ref": ("KitText", 6.0, False, u"The wall the cooler's back stands against"),
    "wall": ("#6B7280", 4.0, False, u"Room wall. Click it to stand the cooler's back there."),
    "open": ("#6B7280", 1.5, True, u"Open side (room separation line)"),
    "moved": ("#B45309", 4.0, True, u"Where this wall goes when the cooler is placed"),
}
PIPES = {"suction": "#1F6FD1", "liquid": "#B45309", "condensate": "#3E9C5A"}


class PlanCanvas(object):
    def __init__(self, canvas, on_click, win=None, on_mark=None):
        """win: the window, for the review markers' theme; on_mark(item key, tag): a marker was clicked."""
        self.cv = canvas
        self.on_click = on_click
        self.win, self.on_mark = win, on_mark
        self.marks = []                  # (item key, severity, tooltip, tag): odishared.ui.review markers
        self.plan = None
        self.selected = None
        self.s = 1.0
        self.x0 = self.y0 = 0.0
        canvas.SizeChanged += lambda s, e: self.draw()
        canvas.MouseLeftButtonDown += self._clicked

    # -- frame ------------------------------------------------------------------------------------
    def _fit(self, top=0.0):
        """top: height a message takes above the plan."""
        p = self.plan
        m = MARGIN_L if p.is_l else MARGIN
        mx = m if not p.is_l or p.wings[0].inside else 2 * m    # wing 2's label is beside the box
        w = max(50.0, self.cv.ActualWidth - 2 * mx)
        low = m if p.is_l or not p.ok else max(m, 48.0)         # the length and "Display doors" under a rectangle
        top = max(m, top)
        h = max(50.0, self.cv.ActualHeight - top - low)
        u0, v0, u1, v1 = p.room["extent"] if p.room else p.extent()
        for it in p.items:                                  # what stands round the box is on the plan too
            if it.kind in ("sink", "beside"):
                u0, v0 = min(u0, it.rect.u0), min(v0, it.rect.v0)
                u1, v1 = max(u1, it.rect.u1), max(v1, it.rect.v1)
        self.s = min(w / (u1 - u0), h / (v1 - v0))
        self.x0 = mx + (w - (u1 - u0) * self.s) / 2.0 - u0 * self.s
        self.y0 = top + (h - (v1 - v0) * self.s) / 2.0 - (p.ext_d - v1) * self.s

    def _xy(self, u, v):
        return self.x0 + u * self.s, self.y0 + (self.plan.ext_d - v) * self.s

    def _uv(self, x, y):
        return (x - self.x0) / self.s, self.plan.ext_d - (y - self.y0) / self.s

    # -- drawing ----------------------------------------------------------------------------------
    def set_plan(self, plan, selected=None, marks=None):
        self.plan = plan
        self.selected = selected
        self.marks = list(marks or ())
        self.draw()

    def select(self, key):
        self.selected = key
        self.draw()

    def draw(self):
        cv = self.cv
        cv.Children.Clear()
        p = self.plan
        if p is None or not p.ok or cv.ActualWidth < 20:
            high = 0.0
            if p is not None and p.message:
                t = self._text(p.message, 12, 12, "KitText" if p.room else "KitTextLight", 12)
                t.TextWrapping, t.MaxWidth = TextWrapping.Wrap, max(60.0, cv.ActualWidth - 24)
                t.Measure(Size(t.MaxWidth, 1e4))
                high = t.DesiredSize.Height + 24.0
            if p is not None and p.room and cv.ActualWidth >= 20:       # no cooler fits it
                self._fit(high)
                self._room(p.room)
            return
        self._fit()
        if p.room:
            self._room(p.room)
        order = ("beside", "aisle", "shelf", "light", "evap", "throw", "wall", "mullions", "door", "entry", "cu", "sink")
        for kind in order:
            for it in p.items:
                if it.kind == kind and (kind != "sink" or self._on_canvas(it)):
                    self._item(it)
        for it in p.items:
            if it.kind == "aisle":
                self._aisle_text(it)
        for system, (u0, v0), (u1, v1) in p.pipes:
            self._line(*(self._xy(u0, v0) + self._xy(u1, v1) + (PIPES[system], 2.0)))
        self._dims()
        self._marks()

    def _on_canvas(self, it):
        """Is the item's middle on the canvas."""
        x, y = self._xy(0.5 * (it.rect.u0 + it.rect.u1), 0.5 * (it.rect.v0 + it.rect.v1))
        return 0.0 <= x <= self.cv.ActualWidth and 0.0 <= y <= self.cv.ActualHeight

    def _marks(self):
        """A round marker at the top right corner of every item a failing or doubtful check is about, one beside the
        other when an item has more; the tooltip says what is wrong. A click calls on_mark."""
        n = {}
        for key, sev, tip, tag in self.marks:
            it = self.plan.item(key)
            if it is None:
                continue
            (xa, ya), (xb, yb) = self._xy(it.rect.u0, it.rect.v0), self._xy(it.rect.u1, it.rect.v1)
            k = n.get(key, 0)
            n[key] = k + 1
            m = UR.marker(self.win, sev, tip=tip, on_click=lambda key=key, tag=tag: self._mark_hit(key, tag))
            m.MouseLeftButtonDown += self._swallow                  # not a click on the plan under it
            UR.put(self.cv, m, max(xa, xb) - k * (UR.SIZE + 2.0), min(ya, yb))

    @staticmethod
    def _swallow(sender, args):
        args.Handled = True

    def _mark_hit(self, key, tag):
        if self.on_mark is not None:
            self.on_mark(key, tag)

    def _room(self, room):
        for r, name, ok in room["zones"]:
            self._box(r, "#3E9C5A" if ok else "#B91C1C", name[:1].upper() + name[1:], 28)
        for r, name in room["things"]:
            self._box(r, "#7A6A55", name, 70)
        for i, a, b, style in room["sides"]:
            color, width, dash, tip = ROOM_SIDES[style]
            ln = self._line(*(self._xy(*a) + self._xy(*b) + (color, width)))
            if dash:
                ln.StrokeDashArray = DoubleCollection([3.0, 2.0])
            ln.ToolTip = tip

    def _box(self, r, color, tip, alpha):
        x0, y1 = self._xy(r[0], r[1])
        x1, y0 = self._xy(r[2], r[3])
        q = Rectangle()
        q.Width, q.Height = max(1.0, x1 - x0), max(1.0, y1 - y0)
        q.Fill, q.Stroke = _brush(color, alpha), _brush(color)
        q.StrokeThickness = 1.0
        q.StrokeDashArray = DoubleCollection([4.0, 3.0])
        q.ToolTip = tip
        Canvas.SetLeft(q, x0)
        Canvas.SetTop(q, y0)
        self.cv.Children.Add(q)

    def _room_side(self, x, y):
        """Index of the room wall at canvas point (x, y), or None."""
        best = None
        for i, a, b, style in self.plan.room["sides"] if self.plan.room else ():
            if style == "moved":
                continue
            (ax, ay), (bx, by) = self._xy(*a), self._xy(*b)
            n = (bx - ax) ** 2 + (by - ay) ** 2
            t = 0.0 if n < 1e-9 else max(0.0, min(1.0, ((x - ax) * (bx - ax) + (y - ay) * (by - ay)) / n))
            d = ((x - ax - t * (bx - ax)) ** 2 + (y - ay - t * (by - ay)) ** 2) ** 0.5
            if d <= 6.0 and (best is None or d < best[0]):
                best = (d, i)
        return best[1] if best else None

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

    def _aisle_text(self, it):
        wide = it.extra.get("aisle_in", self.plan.aisle_in)
        (x0, y1), (x1, y0) = self._xy(it.rect.u0, it.rect.v0), self._xy(it.rect.u1, it.rect.v1)
        if wide is not None and y1 - y0 > 14:
            upright = y1 - y0 > x1 - x0                         # wing 2 of an L: clear of the other wing's aisle
            self._text(u"Aisle {0:.0f}\"".format(wide), x0 + 6, y0 + (0.65 if upright else 0.5) * (y1 - y0) - 8, "#3E9C5A")

    def _text(self, txt, x, y, color, size=11):
        tb = TextBlock()
        tb.Text = txt
        tb.FontSize = size
        _paint(tb, TextBlock.ForegroundProperty, color)
        Canvas.SetLeft(tb, x)
        Canvas.SetTop(tb, y)
        self.cv.Children.Add(tb)
        return tb

    def _line(self, x1, y1, x2, y2, color="KitTextLight", width=1.0):
        ln = Line()
        ln.X1, ln.Y1, ln.X2, ln.Y2 = x1, y1, x2, y2
        _paint(ln, Shape.StrokeProperty, color)
        ln.StrokeThickness = width
        self.cv.Children.Add(ln)
        return ln

    def _dim(self, a, b, at, off, text):
        """Dimension text from a to b on the canvas. at: x of an upright line or y of a level one, off: which side of
        it the text goes (-1 left or above, 1 right or below); a, b: ((x, y), (x, y))."""
        (x0, y0), (x1, y1) = a, b
        if abs(x0 - x1) > abs(y0 - y1):
            self._line(x0, at, x1, at)
            for x in (x0, x1):
                self._line(x, at - 4, x, at + 4)
            self._text(text, min(x0, x1) + 4, at + (1 if off > 0 else -17), "KitText")
        else:
            self._line(at, y0, at, y1)
            for y in (y0, y1):
                self._line(at - 4, y, at + 4, y)
            self._text(text, at + 4 if off > 0 else max(2, at - 46), (y0 + y1) / 2.0 - 8, "KitText")

    def _dims_l(self, p):
        """Overall lengths along the outer sides, depths at the ends, and what each wing is."""
        one, two = p.wings
        u0, v0, u1, v1 = p.extent()
        fmt = format_feet_inches
        (xa, yb), (xb, ya) = self._xy(u0, v0), self._xy(u1, v1)
        left, top = one.corner == "Left", one.inside            # the sides with the corner
        y, x = (ya - 14, -1) if top else (yb + 14, 1), (xa - 14, -1) if left else (xb + 14, 1)
        self._dim((xa, yb), (xb, yb), y[0], y[1], fmt(one.length))
        self._dim((xa, yb), (xa, ya), x[0], x[1], fmt(two.length))
        for w in (one, two):
            e = w.length if w.far == "Right" else 0.0
            a, b = self._xy(*w.to_uv(e, 0.0)), self._xy(*w.to_uv(e, w.depth))
            if w is one:
                self._dim(a, b, (xb + 14) if left else (xa - 14), 1 if left else -1, fmt(w.depth))
            else:
                self._dim(a, b, (yb + 14) if top else (ya - 14), 1 if top else -1, fmt(w.depth))
            mid = 0.5 * (w.bank0 + w.bank1)
            x, y = self._xy(*w.to_uv(mid, 0.0))
            t = self._text(u"Wing {0}: {1} doors".format(w.i + 1, w.door_n), 0, 0, "KitPrimaryLine")
            out = (-w.B[0], -w.B[1])                            # toward the customers
            past = 0 if w.inside else 12                        # doors outside: past the dimension line
            Canvas.SetLeft(t, x - 45 if not out[0] else (x + 8 + past if out[0] > 0 else x - 98 - past))
            beside = y - 8 if w.inside else (ya + yb) / 2.0 + 8     # doors outside: under the dimension text
            Canvas.SetTop(t, y + 4 + past if out[1] else beside)

    def _dims(self):
        p = self.plan
        if p.is_l:
            self._dims_l(p)
            return
        xa, yb = self._xy(0, 0)
        xb, ya = self._xy(p.ext_w, p.ext_d)
        y = yb + 14
        self._line(xa, y, xb, y)
        self._line(xa, y - 4, xa, y + 4)
        self._line(xb, y - 4, xb, y + 4)
        self._text(format_feet_inches(p.ext_w) + u"  exterior  ·  " + format_feet_inches(p.clear_w) + u" clear",
                   xa + 4, y + 1, "KitText")
        x = xa - 14
        self._line(x, ya, x, yb)
        self._line(x - 4, ya, x + 4, ya)
        self._line(x - 4, yb, x + 4, yb)
        tb = self._text(format_feet_inches(p.ext_d), max(2, x - 46), (ya + yb) / 2.0 - 8, "KitText")
        tb.Margin = Thickness(0)
        self._text(u"Display doors (sales floor)", xa, yb + 30, "KitPrimaryLine", 11)

    # -- input ------------------------------------------------------------------------------------
    def _clicked(self, sender, args):
        if self.plan is None or not (self.plan.ok or self.plan.room):
            return
        pt = args.GetPosition(self.cv)
        u, v = self._uv(pt.X, pt.Y)
        key = self.plan.hit(u, v)
        if key is None:
            side = self._room_side(pt.X, pt.Y)
            if side is not None:
                key = "room:{0}".format(side)
        self.selected = key
        self.draw()
        if self.on_click is not None:
            self.on_click(key)
