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
from coffeestation import rules as R
from odishared.ui import review, theme
from odishared.ui import severity as S

INK, GREY, RED, SEL = (31, 41, 55), (107, 114, 128), (220, 38, 38), (37, 99, 235)
NET = {"indirect": (13, 148, 136), "cw": (37, 99, 235)}
CAB = {"doors": (214, 204, 190), "drawers": (200, 186, 168), "utility": (236, 240, 244), "trash": (190, 196, 204),
       "filler": (214, 204, 190), "corner": (226, 220, 210)}
TOP = {"solid": (236, 234, 228), "quartz": (150, 152, 156), "steel": (192, 196, 200), "laminate": (205, 196, 180)}
WALL = {"frp": (247, 247, 243), "tile": (238, 236, 228)}


def brush(rgb, a=255):
    return SolidColorBrush(WColor.FromArgb(a, rgb[0], rgb[1], rgb[2]))


def light(rgb, k=0.55):
    return tuple(int(c + (255 - c) * k) for c in rgb)


class Preview(object):
    def __init__(self, canvas, picked=None, win=None):
        self.cv, self.win = canvas, win
        self.st, self.bad, self.pipes = None, set(), True
        self.zones, self.checks = True, ()         # layers: clear floor; the checks that get a marker at their items
        self.ink, self.grey = INK, GREY            # what is drawn on the canvas itself follows the theme
        self.spots = {}                            # {id(Inst): (x, y)}: where each item's marker goes in the elevation
        self.sel = None                    # the selected item's place (layout.Inst.sel)
        self.picked = picked               # picked(inst or None): an item of the counter's row was clicked
        canvas.SizeChanged += lambda s, e: self.draw()
        canvas.MouseLeftButtonDown += self._off

    def show(self, st, bad=(), pipes=True, sel=None, zones=True, checks=()):
        self.st, self.bad, self.pipes, self.sel = st, set(bad), pipes, sel
        self.zones, self.checks = zones, list(checks or ())
        self.draw()

    def _marks(self):
        """A round marker at every item a failing or doubtful check is about (odishared.ui.review); a click picks it."""
        n = {}
        for c in sorted(self.checks, key=S.rank):
            if S.of(c) not in (S.FAIL, S.WARN):
                continue
            for inst in R.items_of(self.st, c):          # on the run the check is about
                if id(inst) not in self.spots:
                    continue
                x, y = self.spots[id(inst)]
                k = n.get(id(inst), 0)
                n[id(inst)] = k + 1
                m = review.marker(self.win, S.of(c), tip=u"{0}\n{1}".format(c.text, c.ref),
                                  on_click=(lambda i=inst: self.picked(i)) if self.picked is not None else None)
                review.put(self.cv, m, x + k * (review.SIZE + 2.0), y)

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
        if i.sel is not None and i.sel == self.sel:
            return SEL, 2.6
        if id(i) in self.bad:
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
        dark = theme.is_dark(self.win) if self.win is not None else False
        self.ink, self.grey = ((229, 231, 235), (163, 168, 176)) if dark else (INK, GREY)
        self.spots = {}
        legs = st.phys                                     # from the customer's left: the elevation is unfolded
        top_h = min(max(cfg.wall_h, cfg.light_h + 10.0 if cfg.lights == "pendant" else 0.0), 132.0)
        aisle = min(cfg.aisle, 72.0)
        gap = 18.0                                         # between the two elevations of an L
        total = sum(g.L for g in legs) + gap * (len(legs) - 1)

        def to_main(g, x, y):
            return g.leg.pt(x, y) if g.leg is not None else (x, y)
        pts = []
        for g in legs:                                     # the plan's extent: counters, wall, clear floor
            for x, y in ((g.wall[0], -8.0), (g.wall[1], -8.0), (0.0, 0.0), (g.L, g.D), (g.front[0], g.D + aisle),
                         (g.front[1], g.D + aisle)):
                pts.append(to_main(g, x, y))
        px0, px1 = min(p[0] for p in pts), max(p[0] for p in pts)
        py0, py1 = min(p[1] for p in pts), max(p[1] for p in pts)
        plan_w, plan_d = px1 - px0, py1 - py0 + 14.0
        pad = 34.0
        s = min((W - 2 * pad) / max(total, plan_w), (H - 3 * pad) / (top_h + 14.0 + plan_d))
        floor = pad + top_h * s                           # elevation: the floor line
        ox_p = (W - plan_w * s) / 2.0 - px0 * s
        oy_p = floor + 14.0 * s + pad - (py0 + 8.0) * s    # plan: the main run's wall face

        def ez(z):
            return floor - z * s

        # ---- elevation, one run after the other
        ox = (W - total * s) / 2.0
        self._text(ox, pad - 26.0, u"Elevation, as the customer sees it" + (
            u": the two runs side by side" if len(legs) > 1 else u""), 11.0, self.grey)
        for g in legs:
            self._elevation(g, ox, s, ez, top_h, floor, len(legs) > 1)
            ox += (g.L + gap) * s

        # ---- plan
        self._text(ox_p + px0 * s, oy_p + (py0 + 8.0) * s - 30.0, u"Plan", 11.0, self.grey)
        for g in legs:
            self._plan(g, lambda x, y, g=g: (ox_p + to_main(g, x, y)[0] * s, oy_p + to_main(g, x, y)[1] * s), aisle, s)
        self._text(ox_p + px1 * s - 190.0, oy_p - 22.0 - (8.0 * s if cfg.ell == "out" else 0.0),
                   dict(C.BACKINGS)[cfg.backing], 9.5, self.grey)
        f0, f1 = st.front
        self._text(ox_p + (f0 + f1) / 2.0 * s, oy_p + (st.D + aisle / 2.0) * s - 7.0,
                   u"{0} clear".format(C.fmt_ft_in(cfg.aisle)), 10.5, self.grey, width=120.0)
        self._text(ox_p + px0 * s, oy_p + (py1 + 2.0) * s, u"pipes: indirect waste green, cold water blue; dashed: "
                   u"under the counter, above, clear floor", 9.0, self.grey)
        if self.checks:
            self._marks()

    def _elevation(self, st, ox, s, ez, top_h, floor, named):
        cfg = st.cfg

        def ex(x):
            return ox + x * s
        w0, w1 = max(st.wall[0], 0.0), min(st.wall[1], st.L)
        if w1 > w0:
            self._rect(ex(w0), ez(min(cfg.wall_h, top_h)), ex(w1), ez(0), WALL[cfg.finish], GREY, 0.8)
            if cfg.finish == "tile":
                z = 6.0
                while z < min(cfg.wall_h, top_h):
                    self._line(ex(w0), ez(z), ex(w1), ez(z), (222, 220, 212), 0.5)
                    z += 6.0
        if st.leg is None:
            self._text(ex(st.L) - 150.0, ez(min(cfg.wall_h, top_h)) + 3.0, u"{0} to {1}".format(
                C.FINISH_NAMES[cfg.finish].split(u",")[0], C.fmt_ft_in(cfg.wall_h)), 9.5, GREY)
        if named:
            self._text(ex(0) + 4.0, ez(min(cfg.wall_h, top_h)) + 3.0, u"Return" if st.leg is not None else u"Main run",
                       9.5, GREY, True)
        self._line(ex(0) - 12.0, ez(0), ex(st.L) + 12.0, ez(0), self.ink, 1.5)
        for c in st.cabs:
            self._rect(ex(c.x0), ez(cfg.cab_h), ex(c.x1), ez(0), CAB[c.kind], INK, 0.8,
                       dash=(3, 2) if c.kind in ("utility", "corner") else None)
            if c.kind == "drawers":
                for k in range(1, 4):
                    z = C.TOE_H + (cfg.cab_h - C.TOE_H) * k / 4.0
                    self._line(ex(c.x0), ez(z), ex(c.x1), ez(z), INK, 0.6)
            elif c.kind in ("doors", "trash") and c.w > 21.0:
                self._line(ex(c.x), ez(cfg.cab_h), ex(c.x), ez(C.TOE_H), INK, 0.6)
            if c.kind == "utility":
                self._text(ex(c.x), ez(C.TOE_H) - 12.0, u"open bay", 9.0, GREY, width=c.w * s + 10.0)
            elif c.kind == "corner":
                self._text(ex(c.x), ez(C.TOE_H) - 24.0, u"corner" if getattr(c, "deep", False) else u"blind corner",
                           9.0, GREY, width=c.w * s + 10.0)
        self._rect(ex(0), ez(cfg.counter_h), ex(st.L), ez(cfg.cab_h), TOP[cfg.top_mat], INK, 1.0)
        if cfg.splash_h > 0 and w1 > w0:
            self._rect(ex(w0), ez(cfg.counter_h + cfg.splash_h), ex(w1), ez(cfg.counter_h), light(TOP[cfg.top_mat], 0.3),
                       GREY, 0.5)
        for c in (st.corner[0] and (0.0, st.corner[0]), st.corner[1] and (st.L - st.corner[1], st.L)):
            if c:                                          # the corner of the top: nothing stands there
                self._rect(ex(c[0]), ez(cfg.counter_h + 7.0), ex(c[1]), ez(cfg.counter_h), (255, 255, 255), GREY, 0.8,
                           (1, 3), a=90)
        if self.pipes:
            for n in st.nets:
                for a, b, _d in n.edges:
                    self._line(ex(a[0]), ez(a[2]), ex(b[0]), ez(b[2]), NET[n.system], 1.4)
        for i in st.items:
            m = i.eq.mount
            red = id(i) in self.bad
            if m in (C.COUNTER, C.INCOUNTER, C.FLOORSINK):         # where a check's marker goes: its top corner
                self.spots[id(i)] = (ex(i.x0) + 9.0, (ez(i.z + i.h) + 9.0) if m == C.COUNTER else ez(i.z) - 2.0)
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
                on = i.sel == self.sel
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
        if st.leg is None or not named:
            self._text(ex(0) - 30.0, ez(cfg.counter_h) - 7.0, C.fmt_ft_in(cfg.counter_h), 9.5, self.grey)
        self._line(ex(0), floor + 9.0, ex(st.L), floor + 9.0, self.grey, 0.6)
        self._text(ex(st.L / 2.0), floor + 11.0, C.fmt_ft_in(st.L), 10.5, self.ink, True, width=90.0)

    def _plan(self, st, at, aisle, s):
        """One run in plan. at(x, y): the run's frame to the canvas (a return is turned a quarter)."""
        cfg = st.cfg

        def rect(x0, y0, x1, y1, *a, **k):
            p, q = at(x0, y0), at(x1, y1)
            return self._rect(p[0], p[1], q[0], q[1], *a, **k)

        def line(x0, y0, x1, y1, *a, **k):
            p, q = at(x0, y0), at(x1, y1)
            self._line(p[0], p[1], q[0], q[1], *a, **k)
        if st.wall[1] > st.wall[0]:
            rect(st.wall[0], -7.0, st.wall[1], 0.0, (120, 120, 120) if cfg.backing != "half" else (170, 170, 170), INK, 0.8)
        for z in (st.zones if self.zones else ()):
            col = (37, 99, 235) if z.kind == "ada" else (22, 163, 74)
            rect(z.x0, z.y0, z.x1, min(z.y1, st.D + aisle), col, col, 0.8, (4, 3), a=18)
        rect(0.0, 0.0, st.L, cfg.counter_d, TOP[cfg.top_mat], INK, 1.0)
        for c in st.cabs:
            y0 = 0.0 if getattr(c, "deep", False) else cfg.chase
            line(c.x1, y0, c.x1, cfg.counter_d - cfg.overhang, GREY, 0.5, (2, 2))
            if c.kind == "corner":                         # nothing stands on the corner
                rect(c.x0, 0.0, c.x1, cfg.counter_d, (255, 255, 255), GREY, 0.8, (1, 3), a=90)
                line(c.x0, 0.0, c.x1, cfg.counter_d, GREY, 0.5, (1, 3))
        line(max(st.wall[0], 0.0), cfg.chase, min(st.wall[1], st.L), cfg.chase, GREY, 0.5, (2, 2))
        if self.pipes:
            for n in st.nets:
                for a, b, _d in n.edges:
                    line(a[0], a[1], b[0], b[1], NET[n.system], 1.2)
        for i in st.items:
            m = i.eq.mount
            red = id(i) in self.bad
            if m == C.ABOVE:
                rect(i.x0, i.y, i.x1, i.front, None, (161, 98, 7), 0.8, (3, 2))
            elif m == C.WALL:
                rect(i.x0, 0.0, i.x1, 1.5, (253, 224, 71), (161, 98, 7), 0.6)
            elif m == C.FLOORSINK:
                rect(i.x0, i.y, i.x1, i.front, light(i.eq.rgb), RED if red else i.eq.rgb, 1.4)
                line(i.x0, i.y, i.x1, i.front, i.eq.rgb, 0.8)
            elif m == C.SPACE:
                on = i.sel == self.sel
                self._hit(rect(i.x0, 1.0, i.x1, i.front - 1.0, (255, 255, 255), SEL if on else GREY,
                               2.6 if on else 0.8, (3, 2), a=120), i)
            elif m == C.UNDER:
                rect(i.x0, i.y, i.x1, i.front, light(i.eq.rgb), i.eq.rgb, 1.0, (3, 2))
            else:
                col, t = self._edge(i)
                self._hit(rect(i.x0, i.y, i.x1, i.front, light(i.eq.rgb), col, t), i)
