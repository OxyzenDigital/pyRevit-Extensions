# -*- coding: utf-8 -*-
"""Drawing of a planned coffee station on a WPF Canvas: the elevation the customer sees (wall finish, cabinets, top,
machines, outlets, lights, pipes behind) over the plan (wall at the top, the counter, the floor sink, the clear floor
in front). Items a failing check is about are outlined red. (WPF / IronPython.)"""

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Windows import FontWeights, TextAlignment, TextWrapping
from System.Windows.Input import Cursors
from System.Windows.Controls import Canvas, TextBlock
from System.Windows.Media import DoubleCollection, SolidColorBrush
from System.Windows.Media import Color as WColor
from System.Windows.Shapes import Line as WLine, Rectangle

from coffeestation import catalog as C

INK, GREY, RED, SEL = (31, 41, 55), (107, 114, 128), (220, 38, 38), (37, 99, 235)
NET = {"indirect": (13, 148, 136), "cw": (37, 99, 235)}
CAB = {"doors": (214, 204, 190), "drawers": (200, 186, 168), "utility": (236, 240, 244), "trash": (190, 196, 204),
       "filler": (214, 204, 190)}
TOP = {"solid": (236, 234, 228), "quartz": (150, 152, 156), "steel": (192, 196, 200), "laminate": (205, 196, 180)}
WALL = {"frp": (247, 247, 243), "tile": (238, 236, 228)}


def brush(rgb, a=255):
    return SolidColorBrush(WColor.FromArgb(a, rgb[0], rgb[1], rgb[2]))


def light(rgb, k=0.55):
    return tuple(int(c + (255 - c) * k) for c in rgb)


class Preview(object):
    def __init__(self, canvas, picked=None):
        self.cv = canvas
        self.st, self.bad, self.pipes = None, set(), True
        self.sel = None                    # the slot of the selected item
        self.picked = picked               # picked(inst or None): an item of the counter's row was clicked
        canvas.SizeChanged += lambda s, e: self.draw()
        canvas.MouseLeftButtonDown += self._off

    def show(self, st, bad=(), pipes=True, sel=None):
        self.st, self.bad, self.pipes, self.sel = st, set(bad), pipes, sel
        self.draw()

    def _off(self, s, e):
        if e.OriginalSource is self.cv and self.picked is not None:
            self.picked(None)

    def _hit(self, r, inst):
        """Clicking the rectangle picks the item."""
        if inst.slot is None or self.picked is None:
            return
        r.Cursor = Cursors.Hand
        r.ToolTip = inst.eq.label
        r.MouseLeftButtonDown += lambda s, e: self.picked(inst)

    def _edge(self, i):
        """(stroke, thickness) of an item's outline."""
        if i.slot is not None and i.slot == self.sel:
            return SEL, 2.6
        if i.key in self.bad:
            return RED, 2.0
        return i.eq.rgb, 1.2

    # -- primitives ---------------------------------------------------------------------------------------------------
    def _rect(self, x0, y0, x1, y1, fill=None, stroke=INK, t=1.0, dash=None, a=255):
        r = Rectangle()
        r.Width, r.Height = max(abs(x1 - x0), 0.5), max(abs(y1 - y0), 0.5)
        if fill is not None:
            r.Fill = brush(fill, a)
        if stroke is not None:
            r.Stroke = brush(stroke)
            r.StrokeThickness = t
            if dash:
                d = DoubleCollection()
                for v in dash:
                    d.Add(v)
                r.StrokeDashArray = d
        Canvas.SetLeft(r, min(x0, x1))
        Canvas.SetTop(r, min(y0, y1))
        self.cv.Children.Add(r)
        return r

    def _line(self, x0, y0, x1, y1, rgb=INK, t=1.0, dash=None):
        ln = WLine()
        ln.X1, ln.Y1, ln.X2, ln.Y2 = x0, y0, x1, y1
        ln.Stroke = brush(rgb)
        ln.StrokeThickness = t
        if dash:
            d = DoubleCollection()
            for v in dash:
                d.Add(v)
            ln.StrokeDashArray = d
        self.cv.Children.Add(ln)

    def _text(self, x, y, text, size=10.0, rgb=INK, bold=False, centre=False, width=None):
        tb = TextBlock()
        tb.Text = text
        tb.FontSize = size
        tb.Foreground = brush(rgb)
        tb.IsHitTestVisible = False
        if bold:
            tb.FontWeight = FontWeights.SemiBold
        if width:
            tb.Width = width
            tb.TextAlignment = TextAlignment.Center
            tb.TextWrapping = TextWrapping.Wrap
            x -= width / 2.0
        Canvas.SetLeft(tb, x)
        Canvas.SetTop(tb, y)
        self.cv.Children.Add(tb)

    # -- drawing ------------------------------------------------------------------------------------------------------
    def draw(self):
        cv, st = self.cv, self.st
        cv.Children.Clear()
        W, H = cv.ActualWidth, cv.ActualHeight
        if st is None or W < 80 or H < 80:
            return
        cfg = st.cfg
        top_h = min(max(cfg.wall_h, cfg.light_h + 10.0 if cfg.lights == "pendant" else 0.0), 132.0)
        plan_d = cfg.counter_d + min(cfg.aisle, 72.0) + 18.0
        pad = 34.0
        s = min((W - 2 * pad) / st.L, (H - 3 * pad) / (top_h + 14.0 + plan_d))
        ox = (W - st.L * s) / 2.0
        floor = pad + top_h * s                           # elevation: the floor line
        py = floor + 14.0 * s + pad                        # plan: the wall face

        def ex(x):
            return ox + x * s

        def ez(z):
            return floor - z * s

        def pyy(y):
            return py + y * s

        # ---- elevation
        self._text(ox, pad - 26.0, u"Elevation, as the customer sees it", 11.0, GREY)
        self._rect(ex(0), ez(min(cfg.wall_h, top_h)), ex(st.L), ez(0), WALL[cfg.finish], GREY, 0.8)
        if cfg.finish == "tile":
            z = 6.0
            while z < min(cfg.wall_h, top_h):
                self._line(ex(0), ez(z), ex(st.L), ez(z), (222, 220, 212), 0.5)
                z += 6.0
        self._text(ex(st.L) - 150.0, ez(min(cfg.wall_h, top_h)) + 3.0, u"{0} to {1}".format(
            C.FINISH_NAMES[cfg.finish].split(u",")[0], C.fmt_ft_in(cfg.wall_h)), 9.5, GREY)
        self._line(ex(0) - 12.0, ez(0), ex(st.L) + 12.0, ez(0), INK, 1.5)
        for c in st.cabs:
            self._rect(ex(c.x0), ez(cfg.cab_h), ex(c.x1), ez(0), CAB[c.kind], INK, 0.8,
                       dash=(3, 2) if c.kind == "utility" else None)
            if c.kind == "drawers":
                for k in range(1, 4):
                    z = C.TOE_H + (cfg.cab_h - C.TOE_H) * k / 4.0
                    self._line(ex(c.x0), ez(z), ex(c.x1), ez(z), INK, 0.6)
            elif c.kind in ("doors", "trash") and c.w > 21.0:
                self._line(ex(c.x), ez(cfg.cab_h), ex(c.x), ez(C.TOE_H), INK, 0.6)
            if c.kind == "utility":
                self._text(ex(c.x), ez(C.TOE_H) - 12.0, u"open bay", 9.0, GREY, width=c.w * s + 10.0)
        self._rect(ex(0), ez(cfg.counter_h), ex(st.L), ez(cfg.cab_h), TOP[cfg.top_mat], INK, 1.0)
        if cfg.splash_h > 0:
            self._rect(ex(0), ez(cfg.counter_h + cfg.splash_h), ex(st.L), ez(cfg.counter_h), light(TOP[cfg.top_mat], 0.3),
                       GREY, 0.5)
        if self.pipes:
            for n in st.nets:
                for a, b, _d in n.edges:
                    self._line(ex(a[0]), ez(a[2]), ex(b[0]), ez(b[2]), NET[n.system], 1.4)
        for i in st.items:
            m = i.eq.mount
            red = i.key in self.bad
            if m == C.FLOORSINK:
                self._rect(ex(i.x0), ez(0) + 1.0, ex(i.x1), ez(-8.0), light(i.eq.rgb), RED if red else i.eq.rgb, 1.2)
            elif m == C.UNDER:
                self._rect(ex(i.x0), ez(i.z + i.h), ex(i.x1), ez(i.z), light(i.eq.rgb), i.eq.rgb, 1.0)
            elif m == C.WALL:
                self._rect(ex(i.x0), ez(i.z + i.h), ex(i.x1), ez(i.z), (253, 224, 71), (161, 98, 7), 0.8)
            elif m == C.ABOVE:
                self._rect(ex(i.x0), ez(i.z + i.h), ex(i.x1), ez(i.z), (253, 224, 71), (161, 98, 7), 0.8)
                self._line(ex(i.x), ez(i.z + i.h), ex(i.x), ez(top_h), GREY, 0.5, (2, 2))
            elif m == C.SPACE:
                on = i.slot == self.sel
                self._hit(self._rect(ex(i.x0), ez(i.z + 7.0), ex(i.x1), ez(i.z), (255, 255, 255), SEL if on else GREY,
                                     2.6 if on else 0.8, (3, 2), a=120), i)
            elif m == C.INCOUNTER:
                col, t = self._edge(i)
                self._hit(self._rect(ex(i.x0), ez(i.z + 5.0), ex(i.x1), ez(i.z), light(i.eq.rgb, 0.3), col, t), i)
                self._text(ex(i.x), ez(i.z + 5.0) - 14.0, i.label, 9.0, INK, width=max(i.w * s, 44.0))
            else:
                col, t = self._edge(i)
                self._hit(self._rect(ex(i.x0), ez(i.z + i.h), ex(i.x1), ez(i.z), light(i.eq.rgb), col, t), i)
                tall = i.h * s >= 30.0
                self._text(ex(i.x), (ez(i.z + i.h / 2.0) - 12.0) if tall else (ez(i.z + i.h) - 14.0), i.name, 9.0, INK,
                           tall, width=max(i.w * s + 10.0, 48.0))
        self._text(ex(0) - 30.0, ez(cfg.counter_h) - 7.0, C.fmt_ft_in(cfg.counter_h), 9.5, GREY)
        self._line(ex(0), floor + 9.0, ex(st.L), floor + 9.0, GREY, 0.6)
        self._text(ex(st.L / 2.0), floor + 11.0, C.fmt_ft_in(st.L), 10.5, INK, True, width=90.0)

        # ---- plan
        self._text(ox, py - 30.0, u"Plan", 11.0, GREY)
        self._rect(ex(0), py - 7.0, ex(st.L), py, (120, 120, 120) if cfg.backing != "half" else (170, 170, 170), INK, 0.8)
        self._text(ex(st.L) - 190.0, py - 22.0, dict(C.BACKINGS)[cfg.backing], 9.5, GREY)
        for z in st.zones:
            col = (37, 99, 235) if z.kind == "ada" else (22, 163, 74)
            self._rect(ex(z.x0), pyy(z.y0), ex(z.x1), pyy(min(z.y1, plan_d - 4.0)), col, col, 0.8, (4, 3), a=18)
        self._rect(ex(0), pyy(0), ex(st.L), pyy(cfg.counter_d), TOP[cfg.top_mat], INK, 1.0)
        for c in st.cabs:
            self._line(ex(c.x1), pyy(cfg.chase), ex(c.x1), pyy(cfg.counter_d - cfg.overhang), GREY, 0.5, (2, 2))
        self._line(ex(0), pyy(cfg.chase), ex(st.L), pyy(cfg.chase), GREY, 0.5, (2, 2))
        if self.pipes:
            for n in st.nets:
                for a, b, _d in n.edges:
                    self._line(ex(a[0]), pyy(a[1]), ex(b[0]), pyy(b[1]), NET[n.system], 1.2)
        for i in st.items:
            m = i.eq.mount
            red = i.key in self.bad
            if m == C.ABOVE:
                self._rect(ex(i.x0), pyy(i.y), ex(i.x1), pyy(i.front), None, (161, 98, 7), 0.8, (3, 2))
            elif m == C.WALL:
                self._rect(ex(i.x0), pyy(0), ex(i.x1), pyy(1.5), (253, 224, 71), (161, 98, 7), 0.6)
            elif m == C.FLOORSINK:
                self._rect(ex(i.x0), pyy(i.y), ex(i.x1), pyy(i.front), light(i.eq.rgb), RED if red else i.eq.rgb, 1.4)
                self._line(ex(i.x0), pyy(i.y), ex(i.x1), pyy(i.front), i.eq.rgb, 0.8)
            elif m == C.SPACE:
                on = i.slot == self.sel
                self._hit(self._rect(ex(i.x0), pyy(1.0), ex(i.x1), pyy(i.front - 1.0), (255, 255, 255),
                                     SEL if on else GREY, 2.6 if on else 0.8, (3, 2), a=120), i)
            elif m == C.UNDER:
                self._rect(ex(i.x0), pyy(i.y), ex(i.x1), pyy(i.front), light(i.eq.rgb), i.eq.rgb, 1.0, (3, 2))
            else:
                col, t = self._edge(i)
                self._hit(self._rect(ex(i.x0), pyy(i.y), ex(i.x1), pyy(i.front), light(i.eq.rgb), col, t), i)
        self._text(ex(st.L / 2.0), pyy(cfg.counter_d + min(cfg.aisle, 72.0) / 2.0) - 7.0,
                   u"{0} clear".format(C.fmt_ft_in(cfg.aisle)), 10.5, GREY, width=120.0)
        self._text(ex(0), pyy(plan_d) - 4.0, u"pipes: indirect waste green, cold water blue; dashed: under the counter, "
                   u"above, clear floor", 9.0, GREY)
