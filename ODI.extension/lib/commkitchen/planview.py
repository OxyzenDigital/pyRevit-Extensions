# -*- coding: utf-8 -*-
"""Plan drawing of a kitchen scene on a WPF Canvas: walls, door and its approach, the hood (dashed), every
item as a coloured sprite with its short name, keep-clear zones, floor sinks, ceiling devices, splash guards.
Items a failing check is about are outlined red; the selected item shows its work aisle. Back (hood) wall at
the top, door wall at the bottom. Open sides are dashed, counter sides hatched. In an update preview new items are
outlined blue, resized ones too. Wheel: zoom; right / middle drag: pan; double-click: zoom to fit. Clicking an item
calls on_click(inst), clicking beside one on_click(None). (WPF / IronPython.)"""

import math

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Windows import FontWeights, Point, Size
from System.Windows.Controls import Canvas, TextBlock
from System.Windows.Input import Cursors, Key, Keyboard, ModifierKeys, Mouse, MouseButton, MouseButtonState
from System.Windows.Media import DoubleCollection, PointCollection, SolidColorBrush
from System.Windows.Media import Color as WColor
from System.Windows.Shapes import Ellipse, Line as WLine, Polyline, Rectangle

from commkitchen import catalog as C
from commkitchen import layout as L
from commkitchen import sprites as S

WALL_T = 6.0
RED = (220, 38, 38)
SEL = (234, 88, 12)
INK = (31, 41, 55)
NEW = (6, 150, 215)
ZOOM_MIN, ZOOM_MAX = 0.3, 12.0


def brush(rgb, a=255):
    return SolidColorBrush(WColor.FromArgb(a, rgb[0], rgb[1], rgb[2]))


def light(rgb, k=0.6):
    return tuple(int(c + (255 - c) * k) for c in rgb)


def dashes(*v):
    d = DoubleCollection()
    for x in v:
        d.Add(x)
    return d


NET_RGB = {"grease": (146, 64, 14), "san": (21, 128, 61), "vent": (100, 116, 139), "indirect": (13, 148, 136),
           "cw": (37, 99, 235), "hw": (220, 38, 38), "gas": (202, 138, 4), "exhaust": (30, 41, 59),
           "mua": (8, 145, 178), "cool_sup": (96, 165, 250), "cool_ret": (147, 51, 234)}


ARROWS = {Key.Left: ("u", -1), Key.Right: ("u", 1), Key.Up: ("v", 1), Key.Down: ("v", -1)}


class PlanCanvas(object):
    def __init__(self, canvas, on_click=None, on_move=None, can_move=None):
        """on_move(d, inch): an arrow beside the selected item (can_move(inst)) or an arrow key; d = -1 / +1 along its wall,
        inch: Shift held, 1\" instead of changing places."""
        self.cv = canvas
        self.on_click = on_click
        self.on_move, self.can_move = on_move, can_move
        if on_move is not None:
            canvas.Focusable = True
            canvas.FocusVisualStyle = None
            canvas.KeyDown += self._key
        self.sc = None
        self.checks = []
        self.selected = None
        self.wall_t = WALL_T
        self._mates = set()                           # what moves as one with the selected item
        self.show_mep = True
        self.show_top = False                         # ceiling and roof items over the plan
        self.zoom, self.pan, self._drag = 1.0, (0.0, 0.0), None
        canvas.SizeChanged += lambda s, e: self.draw()
        canvas.MouseWheel += self._wheel
        canvas.MouseDown += self._down
        canvas.MouseMove += self._move
        canvas.MouseUp += self._up

    # -- zoom / pan -----------------------------------------------------------
    def zoom_fit(self):
        self.zoom, self.pan = 1.0, (0.0, 0.0)
        self.draw()

    def zoom_by(self, f, at=None):
        cx, cy = self.cv.ActualWidth / 2.0, self.cv.ActualHeight / 2.0
        mx, my = (at.X, at.Y) if at is not None else (cx, cy)
        z1, z2 = self.zoom, min(max(self.zoom * f, ZOOM_MIN), ZOOM_MAX)
        bx, by = cx + (mx - cx - self.pan[0]) / z1, cy + (my - cy - self.pan[1]) / z1
        self.zoom = z2
        self.pan = (mx - cx - z2 * (bx - cx), my - cy - z2 * (by - cy))
        self.draw()

    def _wheel(self, s, e):
        self.zoom_by(1.2 if e.Delta > 0 else 1.0 / 1.2, e.GetPosition(self.cv))
        e.Handled = True

    def mates(self, insts):
        """Outline what moves as one with the selected item."""
        m = set([(i.key, i.wall, round(i.along, 1)) for i in insts])
        if m != self._mates:
            self._mates = m
            self.draw()

    def _movable(self):
        return self.on_move is not None and self.selected is not None and self.can_move(self.selected)

    def _key(self, s, e):
        a = ARROWS.get(e.Key)
        if a is None or not self._movable():
            return
        e.Handled = True
        if (a[0] == "u") == (S.horiz(self.selected.wall)):
            self.on_move(a[1], (Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)

    def _arrows(self, it):
        """The two round buttons in front of the selected item."""
        side = S.horiz(it.wall)
        for d, t in ((-1, u"\u25C0" if side else u"\u25BC"), (1, u"\u25B6" if side else u"\u25B2")):
            u, v = S.wall_point(it.wall, it.along, it.y0 + it.d, self.sc.W, self.sc.D)
            nu, nv = S.wall_normal(it.wall)
            du, dv = S.wall_dir(it.wall)
            x = self.ox + u * self.k + nu * 17.0 + du * d * 15.0
            y = self.oy - v * self.k - nv * 17.0 - dv * d * 15.0
            s = Ellipse()
            s.Width = s.Height = 24.0
            s.Fill, s.Stroke, s.StrokeThickness = brush((255, 255, 255)), brush(SEL), 1.5
            s.Cursor = Cursors.Hand
            s.ToolTip = u"Change places with the next item (arrow key). Shift: move 1\""

            def go(_s, e, d=d):
                e.Handled = True
                self.cv.Focus()
                self.on_move(d, (Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)
            s.MouseLeftButtonDown += go
            Canvas.SetLeft(s, x - 12.0)
            Canvas.SetTop(s, y - 12.0)
            self.cv.Children.Add(s)
            tb = TextBlock()
            tb.Text, tb.FontSize, tb.Foreground, tb.IsHitTestVisible = t, 10.0, brush(SEL), False
            tb.Measure(Size(50.0, 50.0))
            Canvas.SetLeft(tb, x - tb.DesiredSize.Width / 2.0)
            Canvas.SetTop(tb, y - tb.DesiredSize.Height / 2.0)
            self.cv.Children.Add(tb)

    def _down(self, s, e):
        if e.ChangedButton in (MouseButton.Right, MouseButton.Middle):
            self._drag = (e.GetPosition(self.cv), self.pan)
            self.cv.CaptureMouse()
            self.cv.Cursor = Cursors.SizeAll
            e.Handled = True
        elif e.ClickCount == 2:
            self.zoom_fit()
        elif self.on_click is not None and self.sc is not None:
            self.on_click(None)

    def _move(self, s, e):
        if self._drag is None:
            return
        if Mouse.RightButton != MouseButtonState.Pressed and Mouse.MiddleButton != MouseButtonState.Pressed:
            self._up(s, e)
            return
        p0, p = self._drag[0], e.GetPosition(self.cv)
        self.pan = (self._drag[1][0] + p.X - p0.X, self._drag[1][1] + p.Y - p0.Y)
        self._drag = (p, self.pan)
        self.draw()

    def _up(self, s, e):
        if self._drag is None:
            return
        self._drag = None
        self.cv.ReleaseMouseCapture()
        self.cv.Cursor = None

    def show(self, sc, checks=(), selected=None):
        self.sc = sc
        self.checks = list(checks or [])
        self.selected = selected
        self.draw()

    def select(self, inst):
        self.selected = inst
        self.draw()

    # ------------------------------------------------------------------
    def _clicked(self, sender, args):
        if sender.Tag is not None and self.on_click is not None:
            if self.on_move is not None:
                self.cv.Focus()
            self.on_click(sender.Tag)
            args.Handled = True

    def draw(self):
        cv = self.cv
        cv.Children.Clear()
        sc = self.sc
        if sc is None or cv.ActualWidth < 60 or cv.ActualHeight < 60:
            return
        t = self.wall_t
        # fitted to the room and the door swing; the interceptor and the roof units: zoom out
        u0, v0, u1, v1 = -t - 16.0, -t - 16.0, sc.W + t + 16.0, sc.D + t + 16.0
        if sc.door is not None and not sc.door.opening and sc.door.swing != "in":
            d = sc.door
            r = S.wall_rect(d.wall, d.lo, d.hi, -t - d.leaf / d.leaves - 4.0, 0.0, sc.W, sc.D)
            u0, v0, u1, v1 = min(u0, r[0]), min(v0, r[1]), max(u1, r[2]), max(v1, r[3])
        span_u, span_v = u1 - u0, v1 - v0
        z = self.zoom
        k = min((cv.ActualWidth - 20.0) / span_u, (cv.ActualHeight - 20.0) / span_v) * z
        ox = cv.ActualWidth / 2.0 + self.pan[0] - (u0 + u1) / 2.0 * k
        oy = cv.ActualHeight / 2.0 + self.pan[1] + (v0 + v1) / 2.0 * k
        self.k, self.ox, self.oy = k, ox, oy          # v goes up, as in a Revit plan: downwards would be a mirror image

        bad = set()
        for c in self.checks:
            if c.severity == "fail":
                bad |= set(c.keys)

        # walls + room
        W, D = sc.W, sc.D
        n = L.notch(sc.cfg, W, D)
        self._rect((0, 0, W, D), fill=(255, 255, 255))
        if n is not None:
            self._rect(n, fill=(241, 245, 249))
            self._text(u"STORE", ((n[0] + n[2]) / 2.0, (n[1] + n[3]) / 2.0), (148, 163, 184), 11, centre=True)
        for w, a, b, p, q in L.wall_lines(sc.cfg, sc.insts, W, D, t):
            h = t / 2.0
            r = (min(p[0], q[0]), min(p[1], q[1]), max(p[0], q[0]), max(p[1], q[1]))
            self._rect((r[0], r[1] - h, r[2], r[3] + h) if S.horiz(w) else (r[0] - h, r[1], r[2] + h, r[3]),
                       fill=(148, 163, 184))
            self._line(S.wall_point(w, a, 0.0, W, D), S.wall_point(w, b, 0.0, W, D), INK, 1.0)
        for w in L.walls(sc.cfg, W, D):               # where there is no wall: its reference plane
            side = sc.cfg.side(w)
            if side == "wall":
                continue
            lo, hi = S.span(w, W, D)
            self._line(S.wall_point(w, lo - 14.0, 0.0, W, D), S.wall_point(w, hi + 14.0, 0.0, W, D), (22, 163, 74), 1.3,
                       dash=True)
            for a, b in L.wall_gaps(sc.cfg, sc.insts, w, W, D):
                if b - a >= 24.0:
                    self._text(u"COUNTER" if side == "counter" else u"OPEN", S.wall_point(w, (a + b) / 2.0, -9.0, W, D),
                               (100, 116, 139), 9, centre=True)
        d = sc.door
        if d is not None and d.opening:
            for _n, z in d.zones(sc.W, sc.D, C.AISLE_MIN):
                self._rect(z, fill=None, stroke=(239, 68, 68), w=0.8, dash=True)
        elif d is not None:
            a0, a1 = d.lo, d.hi
            r = S.wall_rect(d.wall, a0, a1, -t - 0.5, 0.5, sc.W, sc.D)
            self._rect(r, fill=(255, 255, 255), stroke=None)
            # leaf and swing arc: a leaf that swings both ways hangs in the middle of the wall
            leaf = d.leaf / d.leaves
            hung = [(a0, a0 + leaf), (a1, a1 - leaf)] if d.leaves == 2 else [(a0, a1) if d.hinge == "lo" else (a1, a0)]
            for h, o in hung:
                for sgn in {"in": (1.0,), "out": (-1.0,)}.get(d.swing, (1.0, -1.0)):
                    y0 = {"in": 0.0, "out": -t}.get(d.swing, -t / 2.0)
                    self._line(S.wall_point(d.wall, h, y0, sc.W, sc.D), S.wall_point(d.wall, h, y0 + sgn * leaf, sc.W, sc.D),
                               INK, 1.5)
                    pts = []
                    for i in range(13):
                        th = math.pi / 2.0 * i / 12.0
                        pts.append(S.wall_point(d.wall, h + (o - h) * math.sin(th), y0 + sgn * leaf * math.cos(th), sc.W, sc.D))
                    self._poly(pts, (100, 116, 139), 0.8, dash=True)
            for _n, z in d.zones(sc.W, sc.D, C.AISLE_MIN):
                self._rect(z, fill=None, stroke=(239, 68, 68), w=0.8, dash=True)

        sel = self.selected
        order = {C.INFLOOR: 0, C.UNDER: 1, C.FLOOR: 2, C.WALL: 2, C.ATTACH: 3, C.WALLHIGH: 4, C.EXTERIOR: 4,
                 C.HOOD: 5, C.CEILING: 6}
        gridded = not self.show_top
        for it in sorted(sc.insts, key=lambda x: order.get(x.eq.mount, 2)):
            if it.eq.mount in (C.CEILING, C.ROOF) and not self.show_top and it is not sel:
                continue
            if not gridded and it.eq.mount == C.CEILING:     # the lay-in grid over the floor, under the ceiling items
                gridded = True
                g = L.ceiling_grid(sc.cfg, sc.W, sc.D, sc.hood, sc.insts)
                for a, b in (g.segments() if g is not None else []):
                    self._line(a, b, (100, 116, 139), 0.7)
            for z in it.zdefs:
                r = it.zones[z.name]
                if z.kind == S.KEEP:
                    self._rect(r, fill=None, stroke=SEL, w=0.8, dash=True)
                elif z.kind == S.INFO and z.name == "swing":
                    self._rect(r, fill=None, stroke=(202, 138, 4), w=0.6, dash=True)
                elif z.kind == S.WORK and it is sel:
                    self._rect(r, fill=light(SEL, 0.85), stroke=SEL, w=1.0, dash=True)
            self._item(it, it.key in bad, it is sel)
            if self._mates and it is not sel and (it.key, it.wall, round(it.along, 1)) in self._mates:
                self._rect(it.body, stroke=SEL, w=2.2, dash=True)
        # suggested spots of missing items (Kitchen Check): violet, dashed, with the item's short name
        for nd in getattr(sc, "needs", []) or []:
            for sp in (getattr(nd, "spots", None) or ([nd.spot] if nd.spot is not None else [])):
                self._rect(sp.body, fill=light((124, 58, 237), 0.88), stroke=(124, 58, 237), w=1.2, dash=True)
                b = sp.body
                self._text(u"+ " + (sp.eq.short or nd.key), ((b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0),
                           (91, 33, 182), size=10)
        if self.show_mep:
            self._mep(sc)
        if self._movable():
            self._arrows(self.selected)

    def _mep(self, sc):
        """The piping and ducts, thin lines by system: as planned, or as built (a scene read from a model)."""
        from commkitchen import mep as M
        built = getattr(sc, "built", None)
        if built is not None:
            try:
                mp = built.mp()
            except Exception:
                return
        elif not sc.insts or not (getattr(sc, "replan", False) or
                                  all(i.source in ("plan", "exterior") for i in sc.insts)):
            return
        else:
            try:
                mp = M.get(sc)
            except Exception:
                return
        for n in mp.nets:
            if n.key in ("cool_sup", "cool_ret", "mua", "exhaust") and not self.show_top:
                continue
            rgb = NET_RGB.get(n.key, (100, 116, 139))
            for a, b, d, r in n.edges:
                pa, pb = n.pts[a], n.pts[b]
                if abs(pa[0] - pb[0]) < 0.05 and abs(pa[1] - pb[1]) < 0.05:
                    continue                          # vertical: a dot in plan
                w = 0.6 if n.kind == M.PIPE else 1.0
                self._line(pa[:2], pb[:2], rgb, w, dash=(r == "flex" or n.key == "vent"))

    def _item(self, it, bad, sel):
        m = it.eq.mount
        rgb = it.eq.rgb
        fresh = getattr(self.sc, "replan", False) and (it.elem_id is None or getattr(it, "changed", False))
        stroke = RED if bad else (SEL if sel else (NEW if fresh else rgb))
        w = 2.2 if (bad or sel or fresh) else 1.2
        b = it.body
        if m == C.HOOD:
            self._rect(b, fill=None, stroke=RED if bad else (NEW if fresh else (51, 65, 85)), w=2.5 if not sel else 3.0,
                               dash=True, tag=it)
            self._text(u"TYPE I HOOD {0}".format(C.fmt_ft_in(it.w)), (b[0] + 2.0, b[3] - 1.0), (51, 65, 85), 10)
            return
        if m == C.CEILING and min(it.w, it.d) >= 12.0:  # troffers, diffusers, grilles: the tile they fill
            self._rect(b, fill=light(rgb, 0.6), stroke=stroke, w=w, tag=it)
            if it.key != "light":
                self._line((b[0], b[1]), (b[2], b[3]), light(rgb, 0.1), 0.6)
                self._line((b[0], b[3]), (b[2], b[1]), light(rgb, 0.1), 0.6)
            self._label(it, (b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0, small=True)
            return
        if m == C.CEILING:
            cu, cv = it.centre()
            self._ellipse(cu, cv, max(it.w, 6.0) / 2.0, rgb, stroke, w, tag=it)
            self._label(it, cu, cv)
            return
        if m == C.INFLOOR:
            self._rect(b, fill=(51, 65, 85), stroke=stroke, w=w, tag=it)
            self._line((b[0], b[1]), (b[2], b[3]), (226, 232, 240), 0.8)
            self._line((b[0], b[3]), (b[2], b[1]), (226, 232, 240), 0.8)
            return
        if m == C.UNDER:
            self._rect(b, fill=None, stroke=stroke, w=w, dash=True, tag=it)
            self._label(it, (b[0] + b[2]) / 2.0, b[1] + 4.0 if it.wall != "front" else b[3] - 4.0, small=True)
            return
        fill = light(rgb, 0.55) if m != C.WALLHIGH else light(rgb, 0.2)
        self._rect(b, fill=fill, stroke=stroke, w=w, tag=it)
        for s in it.guards:
            a = it.hi if s == "hi" else it.lo
            p0 = S.wall_point(it.wall, a, it.y0, self.sc.W, self.sc.D)
            p1 = S.wall_point(it.wall, a, it.y0 + it.d + 1.0, self.sc.W, self.sc.D)
            self._line(p0, p1, INK, 3.0)
        cu, cv = it.centre()
        self._label(it, cu, cv, small=(m == C.WALLHIGH or min(it.w, it.d) < 14.0))

    # -- primitives -------------------------------------------------------
    def _tagged(self, shape, tag):
        if tag is not None:
            shape.Tag = tag
            shape.Cursor = Cursors.Hand
            shape.MouseLeftButtonDown += self._clicked
        self.cv.Children.Add(shape)
        return shape

    def _rect(self, r, fill=None, stroke=None, w=1.0, dash=False, tag=None):
        k, ox, oy = self.k, self.ox, self.oy
        x0, y0 = ox + min(r[0], r[2]) * k, oy - max(r[1], r[3]) * k
        rw, rh = max(abs(r[2] - r[0]) * k, 1.0), max(abs(r[3] - r[1]) * k, 1.0)
        s = Rectangle()
        s.Width, s.Height = rw, rh
        if fill is not None:
            s.Fill = brush(fill)
        elif tag is not None:
            s.Fill = brush((255, 255, 255), 1)
        if stroke is not None:
            s.Stroke = brush(stroke)
            s.StrokeThickness = w
        if dash:
            s.StrokeDashArray = dashes(4, 3)
        Canvas.SetLeft(s, x0)
        Canvas.SetTop(s, y0)
        return self._tagged(s, tag)

    def _ellipse(self, cu, cv, r, fill, stroke, w, tag=None):
        k = self.k
        s = Ellipse()
        s.Width = s.Height = max(2 * r * k, 6.0)
        s.Fill = brush(light(fill, 0.7))
        s.Stroke = brush(stroke)
        s.StrokeThickness = w
        s.StrokeDashArray = dashes(3, 2)
        Canvas.SetLeft(s, self.ox + cu * k - s.Width / 2.0)
        Canvas.SetTop(s, self.oy - cv * k - s.Height / 2.0)
        return self._tagged(s, tag)

    def _line(self, a, b, rgb, w=1.0, dash=False):
        k, ox, oy = self.k, self.ox, self.oy
        s = WLine()
        s.X1, s.Y1, s.X2, s.Y2 = ox + a[0] * k, oy - a[1] * k, ox + b[0] * k, oy - b[1] * k
        s.Stroke = brush(rgb)
        s.StrokeThickness = w
        if dash:
            s.StrokeDashArray = dashes(4, 3)
        s.IsHitTestVisible = False
        self.cv.Children.Add(s)

    def _poly(self, pts, rgb, w=1.0, dash=False):
        k, ox, oy = self.k, self.ox, self.oy
        s = Polyline()
        pc = PointCollection()
        for p in pts:
            pc.Add(Point(ox + p[0] * k, oy - p[1] * k))
        s.Points = pc
        s.Stroke = brush(rgb)
        s.StrokeThickness = w
        if dash:
            s.StrokeDashArray = dashes(3, 2)
        s.IsHitTestVisible = False
        self.cv.Children.Add(s)

    def _text(self, txt, at, rgb, size=11, centre=False):
        tb = TextBlock()
        tb.Text = txt
        tb.FontSize = size
        tb.Foreground = brush(rgb)
        tb.IsHitTestVisible = False
        dx = dy = 0.0
        if centre:
            tb.Measure(Size(1e4, 1e4))
            dx, dy = tb.DesiredSize.Width / 2.0, tb.DesiredSize.Height / 2.0
        Canvas.SetLeft(tb, self.ox + at[0] * self.k - dx)
        Canvas.SetTop(tb, self.oy - at[1] * self.k - dy)
        self.cv.Children.Add(tb)

    def _label(self, it, cu, cv, small=False):
        tb = TextBlock()
        tb.Text = it.eq.short
        tb.FontSize = 9.0 if small else 11.0
        tb.FontWeight = FontWeights.SemiBold
        tb.Foreground = brush(INK)
        tb.IsHitTestVisible = False
        tb.Measure(Size(1e4, 1e4))
        Canvas.SetLeft(tb, self.ox + cu * self.k - tb.DesiredSize.Width / 2.0)
        Canvas.SetTop(tb, self.oy - cv * self.k - tb.DesiredSize.Height / 2.0)
        self.cv.Children.Add(tb)
