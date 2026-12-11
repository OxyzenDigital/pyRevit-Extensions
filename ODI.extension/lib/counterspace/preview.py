# -*- coding: utf-8 -*-
"""Drawing of a planned counter space on a WPF Canvas: the elevation the customer sees (the back bar's shelving
behind, the front counter with its showcases and what stands on it) over the plan (the wall behind at the top, the
back bar, the cashiers' aisle, the front counter, the customers' floor). What a failing check is about is outlined
red. (WPF / IronPython.)"""

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Windows import FontWeights, TextAlignment, TextWrapping
from System.Windows.Controls import Canvas, TextBlock
from System.Windows.Media import DoubleCollection, SolidColorBrush
from System.Windows.Media import Color as WColor
from System.Windows.Shapes import Line as WLine, Rectangle

from counterspace import catalog as C

INK, GREY, RED = (31, 41, 55), (107, 114, 128), (220, 38, 38)
TOP = {"solid": (236, 234, 228), "quartz": (150, 152, 156), "steel": (192, 196, 200), "laminate": (205, 196, 180)}
BASE = {"showcase": (214, 232, 240), "cabinet": (200, 186, 168), "filler": (200, 186, 168), "back_base": (214, 204, 190),
        "back_safe": (150, 156, 166), "back_sink": (200, 216, 224), "back_filler": (214, 204, 190)}
PART = {"tobacco": (226, 214, 200), "novelty": (200, 216, 232), "gate": (160, 124, 96), "end_panel": (160, 124, 96),
        "dt_shelf": (192, 196, 200), "dt_window": (170, 210, 235)}
SEG = {"pos": (71, 85, 105), "landing": (34, 139, 84), "lottery": (202, 138, 4), "display": (59, 130, 196),
       "food": (217, 119, 6), "pickup": (34, 139, 84), "gate": (120, 84, 60)}


def brush(rgb, a=255):
    return SolidColorBrush(WColor.FromArgb(a, rgb[0], rgb[1], rgb[2]))


def light(rgb, k=0.55):
    return tuple(int(c + (255 - c) * k) for c in rgb)


def colour(p):
    return p.item.rgb if p.item is not None else PART.get(p.key, GREY)


class Preview(object):
    def __init__(self, canvas):
        self.cv = canvas
        self.sp, self.bad, self.zones = None, set(), True
        canvas.SizeChanged += lambda s, e: self.draw()

    def show(self, sp, bad=(), zones=True):
        self.sp, self.bad, self.zones = sp, set(bad), zones
        self.draw()

    # -- primitives ---------------------------------------------------------------------------------------------------
    def _rect(self, x0, y0, x1, y1, fill=None, stroke=INK, t=1.0, dash=None, a=255, tip=None):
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
        if tip:
            r.ToolTip = tip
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

    def _text(self, x, y, text, size=10.0, rgb=INK, bold=False, width=None):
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

    def _edge(self, key, rgb):
        return (RED, 2.0) if key in self.bad else (rgb, 1.0)

    # -- drawing ------------------------------------------------------------------------------------------------------
    def draw(self):
        cv, sp = self.cv, self.sp
        cv.Children.Clear()
        W, H = cv.ActualWidth, cv.ActualHeight
        if sp is None or W < 80 or H < 80:
            return
        cfg = sp.cfg
        top_h = min(max(cfg.back_h + 12.0, 96.0), 132.0)
        plan_d = cfg.yf + min(cfg.queue, 96.0) + 10.0
        pad = 34.0
        s = min((W - 2 * pad) / (sp.L + 8.0), (H - 3.4 * pad) / (top_h + 14.0 + plan_d))
        ox = (W - sp.L * s) / 2.0
        floor = pad + top_h * s                           # elevation: the floor line
        py = floor + 14.0 * s + 1.4 * pad                  # plan: the face of the wall behind

        def ex(x):
            return ox + x * s

        def ez(z):
            return floor - z * s

        def pyy(y):
            return py + y * s

        # ---- elevation
        self._text(ox, pad - 26.0, u"Elevation, as the customer sees it", 11.0, GREY)
        self._rect(ex(0), ez(top_h), ex(sp.L), ez(0), (247, 247, 243), GREY, 0.8)
        self._line(ex(0) - 12.0, ez(0), ex(sp.L) + 12.0, ez(0), INK, 1.5)
        behind = [p for p in sp.parts if p.y1 <= cfg.ya + 0.01 and p.face in ("+y", "-y")]
        for p in behind:                                   # the back bar, seen over the counter
            col, t = self._edge(p.key, GREY)
            rgb = colour(p)
            self._rect(ex(p.x0), ez(p.z1), ex(p.x1), ez(p.z0), light(rgb, 0.2) if p.key in PART else light(rgb), col, t,
                       tip=p.name)
            if p.key == "tobacco":
                z = p.z0 + C.SHELF_PITCH
                while z < p.z1 - 6.0:
                    self._line(ex(p.x0), ez(z), ex(p.x1), ez(z), (170, 160, 150), 0.5)
                    z += C.SHELF_PITCH
                self._rect(ex(p.x0), ez(p.z1), ex(p.x1), ez(p.z1 - 6.0), (150, 40, 40), None)
            elif p.key == "novelty":
                z = p.z0 + 12.0
                while z < p.z1:
                    self._line(ex(p.x0), ez(z), ex(p.x1), ez(z), (150, 170, 190), 0.5)
                    z += 12.0
            if p.key in ("tobacco", "novelty", "dt_window") and (p.x1 - p.x0) * s > 44.0:
                self._text(ex(p.x), ez(p.z1) - 13.0, p.label, 9.0, GREY, width=(p.x1 - p.x0) * s)
        for t_ in sp.tops:
            if t_.row == "back":
                self._rect(ex(t_.x0), ez(t_.h), ex(t_.x1), ez(t_.h - cfg.top_t), light(TOP[cfg.top_mat], 0.3), GREY, 0.5)
        for b in sp.bases:
            if b.row != "front":
                continue
            col, t = self._edge(b.kind, INK)
            self._rect(ex(b.x0), ez(b.h), ex(b.x1), ez(0), BASE[b.kind], col, 0.8 if col is INK else t,
                       tip=C.BASE_NAMES[b.kind])
            if b.kind == "showcase":
                for k in (1, 2):
                    z = C.TOE_H + 4.0 + (b.h - C.TOE_H - 5.0) * k / 3.0
                    self._line(ex(b.x0) + 2.0, ez(z), ex(b.x1) - 2.0, ez(z), (150, 170, 180), 0.6)
                self._rect(ex(b.x0), ez(C.TOE_H + 4.0), ex(b.x1), ez(0), (200, 186, 168), INK, 0.6)
        for t_ in sp.tops:
            if t_.row == "front":
                self._rect(ex(t_.x0), ez(t_.h), ex(t_.x1), ez(t_.h - cfg.top_t), TOP[cfg.top_mat], INK, 1.0)
        for p in sp.parts:
            if p in behind or p.key == "recept":
                continue
            rgb = colour(p)
            col, t = self._edge(p.key, rgb)
            if p.face in ("+x", "-x"):                     # seen end on: the closed end
                if p.key == "dt_window":
                    continue
                self._rect(ex(p.x0), ez(p.z1), ex(p.x1), ez(p.z0), light(rgb), col, t, (3, 2), tip=p.name)
                continue
            self._rect(ex(p.x0), ez(p.z1), ex(p.x1), ez(p.z0), light(rgb), col, max(t, 1.2), tip=p.name)
            if (p.x1 - p.x0) * s > 30.0 and p.key != "impulse":
                self._text(ex(p.x), ez(p.z1) - 13.0, p.name, 9.0, INK, width=max((p.x1 - p.x0) * s + 26.0, 60.0))
        for g in sp.segs:
            if g.ada:
                self._text(ex(g.x), ez(g.h) - 14.0, u"accessible, {0:g}\"".format(g.h), 9.0, SEG["landing"], True,
                           width=g.w * s + 30.0)
        self._text(ex(0) - 32.0, ez(cfg.counter_h) - 7.0, C.fmt_ft_in(cfg.counter_h), 9.5, GREY)
        self._text(ex(0) - 32.0, ez(cfg.back_h) - 7.0, C.fmt_ft_in(cfg.back_h), 9.5, GREY)
        self._line(ex(0), floor + 9.0, ex(sp.L), floor + 9.0, GREY, 0.6)
        self._text(ex(sp.L / 2.0), floor + 11.0, C.fmt_ft_in(sp.L), 10.5, INK, True, width=90.0)

        # ---- plan
        self._text(ox, py - 30.0, u"Plan", 11.0, GREY)
        self._rect(ex(0), py - 7.0, ex(sp.L), py, (120, 120, 120), INK, 0.8)
        self._text(ex(sp.L) - 190.0, py - 22.0, dict(C.BACKINGS)[cfg.backing], 9.5, GREY)
        if self.zones:
            for z in sp.zones:
                col = (37, 99, 235) if z.kind == "ada" else (22, 163, 74)
                self._rect(ex(z.x0), pyy(z.y0), ex(z.x1), pyy(min(z.y1, plan_d - 4.0)), col, col, 0.8, (4, 3), a=18,
                           tip=u"{0} ({1})".format(z.name, z.code))
        for t_ in sp.tops:
            self._rect(ex(t_.x0), pyy(t_.y0), ex(t_.x1), pyy(t_.y0 + t_.d), TOP[cfg.top_mat], INK, 1.0)
        for b in sp.bases:
            self._line(ex(b.x1), pyy(b.y0), ex(b.x1), pyy(b.y0 + b.d), GREY, 0.5, (2, 2))
            if b.kind == "showcase":
                self._line(ex(b.x0) + 1.0, pyy(b.y0 + b.d - 0.5), ex(b.x1) - 1.0, pyy(b.y0 + b.d - 0.5), (90, 150, 190), 2.0)
            elif b.kind in ("back_safe", "back_sink"):
                self._rect(ex(b.x - 8.0), pyy(b.y0 + 4.0), ex(b.x + 8.0), pyy(b.y0 + b.d - 3.0), BASE[b.kind], GREY, 0.8,
                           tip=C.BASE_NAMES[b.kind])
        for g in sp.segs:
            rgb = SEG[g.kind]
            if g.kind != "gate":
                self._rect(ex(g.x0) + 1.0, pyy(cfg.yc) + 1.0, ex(g.x1) - 1.0, pyy(cfg.yf) - 1.0, rgb, None, a=26)
            self._text(ex(g.x), pyy(cfg.yf) + 3.0, u"{0}\n{1}".format(g.name, C.fmt_ft_in(g.w)), 9.0, rgb,
                       g.ada, width=max(g.w * s, 40.0))
        for p in sp.parts:
            rgb = colour(p)
            col, t = self._edge(p.key, rgb)
            if p.key == "recept":
                self._rect(ex(p.x0) - 1.0, pyy(p.y0) - 1.0, ex(p.x1) + 1.0, pyy(p.y1) + 1.0, (253, 224, 71), (161, 98, 7), 0.6)
            elif p.key in ("tobacco", "novelty"):
                self._rect(ex(p.x0), pyy(p.y0), ex(p.x1), pyy(p.y1), light(rgb, 0.2), col, t, (3, 2), tip=p.name)
            else:
                self._rect(ex(p.x0), pyy(p.y0), ex(p.x1), pyy(p.y1), light(rgb), col, max(t, 1.2), tip=p.name)
        for b in sp.bays:
            if b.w * s > 40.0:
                self._text(ex(b.x), pyy(cfg.back_d / 2.0) - 6.0, b.name, 9.0, GREY, width=b.w * s)
        self._text(ex(sp.L / 2.0), pyy((cfg.ya + cfg.yc) / 2.0) - 7.0, u"cashiers' aisle {0}".format(
            C.fmt_ft_in(cfg.aisle)), 10.0, GREY, width=180.0)
        self._text(ex(sp.L / 2.0), pyy(cfg.yf + min(cfg.queue, 96.0)) - 16.0, u"customers' floor {0} clear".format(
            C.fmt_ft_in(cfg.queue)), 10.5, GREY, width=200.0)
        self._text(ex(0) - 32.0, pyy(cfg.yf) - 12.0, C.fmt_ft_in(cfg.yf), 9.5, GREY)
