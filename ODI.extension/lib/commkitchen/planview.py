# -*- coding: utf-8 -*-
"""Plan drawing of a kitchen scene on a WPF Canvas: walls, door and its approach, the hood (dashed), every
item as a coloured sprite with its short name, keep-clear zones, floor sinks, ceiling devices, splash guards.
Items a failing check is about are outlined red; the selected item shows its work aisle. As planned, the
back (hood) wall is at the bottom (v goes up, as Revit's Y does). Open sides are dashed, counter sides hatched. In an update preview new items are
outlined blue, resized ones too. Wheel: zoom; right / middle drag: pan. It frames the room (Fit); Fit all,
or a double-click, takes in the interceptor and the sewer too, and a double-click again goes back. The names of the
items never overlap (labels.py): one without a place is in the item's tooltip. Clicking an item calls on_click(inst), clicking beside one on_click(None). (WPF / IronPython.)"""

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
from System.Windows.Shapes import Ellipse, Line as WLine, Polygon, Polyline, Rectangle

from commkitchen import catalog as C
from commkitchen import labels as LB
from commkitchen import layout as L
from commkitchen import sprites as S
from odishared import flow as FL
from odishared import flowdraw as FD
from odishared.ui import review as RV
from odishared.ui import severity as SV

VIEW = FL.VIEW                      # the active Revit view's right and up, shared by every plan drawing
refresh_view = FL.refresh_view


def turn_of(U, V):
    """The plan drawing's (u, v) -> (x, y) for a kitchen standing with these U and V in the model, as the Revit view
    shows it; None (as planned, hood wall at the bottom) when U is None."""
    if U is None:
        return None
    U = (U.X, U.Y) if hasattr(U, "X") else U
    V = (V.X, V.Y) if hasattr(V, "X") else V
    r, up = VIEW
    return ((U[0] * r[0] + U[1] * r[1], V[0] * r[0] + V[1] * r[1]),
            (U[0] * up[0] + U[1] * up[1], V[0] * up[0] + V[1] * up[1]))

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
    def __init__(self, canvas, on_click=None, on_move=None, can_move=None, win=None, on_mark=None, on_delete=None):
        """on_move(d, inch): an arrow beside the selected item (can_move(inst)) or an arrow key; d = -1 / +1 along its wall,
        inch: Shift held, 1\" instead of changing places. win: the window, for the review markers (odishared.ui.review)
        at the items of failing and doubtful checks; on_mark(inst, check): one was clicked (else on_click(inst)).
        Keys, with the plan in focus: Delete takes the selected item out (on_delete()), Esc clears the selection."""
        self.cv = canvas
        self.on_click = on_click
        self.on_move, self.can_move = on_move, can_move
        self.win, self.on_mark, self.on_delete = win, on_mark, on_delete
        self.marks = True                             # the review markers, when there is a window to theme them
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
        self.whole = False                            # Fit all: the interceptor and the sewer too, not the room alone
        self._labels, self._taken, self._sizes = [], [], {}
        self.M = ((1.0, 0.0), (0.0, 1.0))             # (u, v) -> (x, y) up the screen: turn_of, as Revit shows it
        self.view_note = None
        canvas.SizeChanged += lambda s, e: self.draw()
        canvas.MouseWheel += self._wheel
        canvas.MouseDown += self._down
        canvas.MouseMove += self._move
        canvas.MouseUp += self._up

    # -- zoom / pan -----------------------------------------------------------
    def frame_room(self):
        """Another room, layout or turn: the next drawing frames the room again. A re-plan of the same one keeps the
        zoom and pan in use."""
        self.zoom, self.pan, self.whole = 1.0, (0.0, 0.0), False

    def zoom_fit(self, whole=False):
        """The room; whole: with everything outside it."""
        self.zoom, self.pan, self.whole = 1.0, (0.0, 0.0), whole
        self.draw()

    def _top(self):
        """Height kept free above the plan for the note."""
        return 18.0 if self.view_note else 0.0

    def zoom_by(self, f, at=None):
        cx, cy = self.cv.ActualWidth / 2.0, (self.cv.ActualHeight + self._top()) / 2.0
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
        if e.Key == Key.Escape and self.selected is not None and self.on_click is not None:
            e.Handled = True
            self.on_click(None)
            return
        if e.Key == Key.Delete and self.selected is not None and self.on_delete is not None:
            e.Handled = True
            self.on_delete()
            return
        a = ARROWS.get(e.Key)
        if a is None or not self._movable():
            return
        e.Handled = True
        sx, sy = self._vec(*S.wall_dir(self.selected.wall))      # the wall on the screen, as the plan is turned
        across = abs(sx) >= abs(sy)
        if (a[0] == "u") == across:
            d = a[1] * (1 if (sx if across else -sy) > 0 else -1)
            self.on_move(d, (Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)

    def _arrows(self, it):
        """The two round buttons in front of the selected item."""
        side = S.horiz(it.wall)
        for d, t in ((-1, u"\u25C0" if side else u"\u25BC"), (1, u"\u25B6" if side else u"\u25B2")):
            u, v = S.wall_point(it.wall, it.along, it.y0 + it.d, self.sc.W, self.sc.D)
            nu, nv = S.wall_normal(it.wall)
            du, dv = S.wall_dir(it.wall)
            p, n_, a_ = self.xy(u, v), self._vec(nu, nv), self._vec(du, dv)
            x = p.X + n_[0] * 17.0 + a_[0] * d * 15.0
            y = p.Y + n_[1] * 17.0 + a_[1] * d * 15.0
            gx, gy = a_[0] * d, a_[1] * d                   # the way it points on the screen, as the plan is turned
            t = (u"▶" if gx > 0 else u"◀") if abs(gx) >= abs(gy) else (u"▼" if gy > 0 else u"▲")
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
            self.zoom_fit(not (self.whole and self.zoom == 1.0 and self.pan == (0.0, 0.0)))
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

    def turn(self, M, note=None):
        """Draw (u, v) through M (turn_of; None: as planned) and say so in a corner."""
        M = M or ((1.0, 0.0), (0.0, 1.0))
        if max(abs(a - b) for r, q in zip(M, self.M) for a, b in zip(r, q)) > 1e-6:
            self.frame_room()
        self.M = M
        self.view_note = note

    def xy(self, u, v):
        """Screen point of a room point."""
        (a, b), (c, d) = self.M
        return Point(self.ox + (a * u + b * v) * self.k, self.oy - (c * u + d * v) * self.k)

    def _vec(self, du, dv):
        """Screen direction (px per unit) of a room direction."""
        (a, b), (c, d) = self.M
        return (a * du + b * dv, -(c * du + d * dv))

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
        self._labels, self._taken = [], []
        sc = self.sc
        if sc is None or cv.ActualWidth < 60 or cv.ActualHeight < 60:
            return
        t = self.wall_t
        # fitted to the room and the door swing; Fit all: with what is outside it
        u0, v0, u1, v1 = -t - 16.0, -t - 16.0, sc.W + t + 16.0, sc.D + t + 16.0
        if sc.door is not None and not sc.door.opening and sc.door.swing != "in":
            d = sc.door
            r = S.wall_rect(d.wall, d.lo, d.hi, -t - d.leaf / d.leaves - 4.0, 0.0, sc.W, sc.D)
            u0, v0, u1, v1 = min(u0, r[0]), min(v0, r[1]), max(u1, r[2]), max(v1, r[3])
        mp = self._mp(sc) if self.whole and self.show_mep else None
        far = [((i.body[0], i.body[1]), (i.body[2], i.body[3])) for i in sc.insts
               if self.whole and (i.eq.mount in (C.EXTERIOR, C.BURIED) or (i.eq.mount == C.ROOF and self.show_top))]
        for n in (mp.nets if mp is not None else ()):
            if n.key in ("grease", "san"):              # the leg to the sewer, wherever it goes
                far += [(n.pts[i][:2],) for i, kd in n.ends.items() if kd == "open"]
        for pts in far:
            for q in pts:
                u0, v0, u1, v1 = min(u0, q[0] - 24.0), min(v0, q[1] - 24.0), max(u1, q[0] + 24.0), max(v1, q[1] + 24.0)
        (ma, mb), (mc, md) = self.M
        xs = [ma * u + mb * v for u in (u0, u1) for v in (v0, v1)]
        ys = [mc * u + md * v for u in (u0, u1) for v in (v0, v1)]
        u0, u1, v0, v1 = min(xs), max(xs), min(ys), max(ys)            # now the plan's x and y as drawn
        span_u, span_v = u1 - u0, v1 - v0
        z, top = self.zoom, self._top()
        k = min((cv.ActualWidth - 20.0) / span_u, (cv.ActualHeight - 20.0 - top) / span_v) * z
        ox = cv.ActualWidth / 2.0 + self.pan[0] - (u0 + u1) / 2.0 * k
        oy = (cv.ActualHeight + top) / 2.0 + self.pan[1] + (v0 + v1) / 2.0 * k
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
        for name, r, _z0, _z1 in sc.cfg.blocks or ():      # a column, or a jog of the wall
            self._rect(r, fill=(203, 213, 225), stroke=(100, 116, 139), w=0.8)
            if u"jog" not in name:
                self._text(name[:24], ((r[0] + r[2]) / 2.0, (r[1] + r[3]) / 2.0), (71, 85, 105), 9, centre=True)
        for d in sc.doors():
            self._door(sc, d, t)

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
        for p, q, text in getattr(sc, "moved", None) or []:      # a wall that moves: where it stands now
            self._line(p, q, NEW, 2.2, dash=True)
            at = [(p[0] + (q[0] - p[0]) * f, p[1] + (q[1] - p[1]) * f) for f in (0.5, 0.35, 0.65, 0.2, 0.8)]
            free = [m for m in at if not [i for i in sc.solids() if L.pt_rect_dist(m, i.body) < 14.0]]
            self._text(text, (free or at)[0], NEW, 11, centre=True, over=True)
        self._put_labels()
        if self.marks and self.win is not None:
            self._marks(sc)
        if self._movable():
            self._arrows(self.selected)
        if self.view_note:
            self._note(self.view_note)

    def _door(self, sc, d, t):
        if d.opening:
            for _n, z in d.zones(sc.W, sc.D, C.AISLE_MIN):
                self._rect(z, fill=None, stroke=(239, 68, 68), w=0.8, dash=True)
        else:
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

    def _marks(self, sc):
        """A round marker (odishared.ui.review) at every item a failing or doubtful check is about, in the top right
        corner of the item, one beside the other when there are more; the tooltip says what is wrong. A click selects
        the item."""
        n = {}
        for c in sorted(self.checks, key=SV.rank):
            sev = SV.of(c)
            if sev not in (SV.FAIL, SV.WARN):
                continue
            for key in sorted(set(getattr(c, "keys", ()) or ())):
                for it in sc.insts:
                    if it.key != key or (it.eq.mount in (C.CEILING, C.ROOF) and not self.show_top
                                         and it is not self.selected):
                        continue
                    b = it.body
                    pts = [self.xy(u, v) for u in (b[0], b[2]) for v in (b[1], b[3])]
                    x, y = max(p.X for p in pts), min(p.Y for p in pts)
                    k = n.get(id(it), 0)
                    n[id(it)] = k + 1
                    tip = u"{0}\n{1}".format(c.text, c.ref) if getattr(c, "ref", None) else c.text
                    m = RV.marker(self.win, sev, tip=tip, on_click=lambda i=it, c=c: self._mark_hit(i, c))
                    m.MouseLeftButtonDown += self._swallow           # not a click on the empty plan
                    RV.put(self.cv, m, x - k * (RV.SIZE + 2.0), y)

    @staticmethod
    def _swallow(s, e):
        e.Handled = True

    def _mark_hit(self, inst, check):
        if self.on_move is not None:
            self.cv.Focus()
        if self.on_mark is not None:
            self.on_mark(inst, check)
        elif self.on_click is not None:
            self.on_click(inst)

    def _note(self, txt):
        tb = TextBlock()
        tb.Text, tb.FontSize, tb.Foreground, tb.IsHitTestVisible = txt, 9.5, brush((107, 114, 128)), False
        Canvas.SetLeft(tb, 8.0)
        Canvas.SetTop(tb, 6.0)
        self.cv.Children.Add(tb)

    def _mp(self, sc):
        """The piping and ducts of the scene: as planned, or as built (a scene read from a model); None: none."""
        from commkitchen import mep as M
        built = getattr(sc, "built", None)
        try:
            if built is not None:
                return built.mp()
            if not sc.insts or not (getattr(sc, "replan", False) or
                                    all(i.source in ("plan", "exterior") for i in sc.insts)):
                return None
            return M.get(sc)
        except Exception:
            return None

    def _mep(self, sc):
        """The piping and ducts, thin lines by system: as planned, or as built (a scene read from a model)."""
        from commkitchen import mep as M
        mp = self._mp(sc)
        if mp is None:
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
            if n.key in ("grease", "san"):
                self._flow(n)

    def _flow(self, n):
        """Where the waste water goes: arrows down the slope of the drain, and the open end to the sewer."""
        runs = []
        for a, b, _d, r in n.edges:
            pa, pb = n.pts[a], n.pts[b]
            if r == "cleanout" or (abs(pa[0] - pb[0]) < 0.05 and abs(pa[1] - pb[1]) < 0.05):
                continue
            if abs(pa[2] - pb[2]) < 1e-6:
                continue                              # level: no way to tell which way it runs
            hi, lo = (pa, pb) if pa[2] > pb[2] else (pb, pa)
            runs.append([self.xy(hi[0], hi[1]), self.xy(lo[0], lo[1])])
        out = None
        for i, kind in n.ends.items():
            if kind != "open":
                continue
            e = n.pts[i]
            prev = [n.pts[b if a == i else a] for a, b, _d, _r in n.edges if i in (a, b)]
            if prev:
                out = [self.xy(prev[0][0], prev[0][1]), self.xy(e[0], e[1])]
        FD.draw(self.cv, runs, out)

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
            size = C.fmt_ft_in(it.w)
            self._label(it, words=[(u"TYPE I HOOD " + size, 10.0), (u"HOOD " + size, 9.0), (u"HOOD", 9.0)], corner=True)
            return
        if m == C.CEILING and min(it.w, it.d) >= 12.0:  # troffers, diffusers, grilles: the tile they fill
            self._rect(b, fill=light(rgb, 0.6), stroke=stroke, w=w, tag=it)
            if it.key != "light":
                self._line((b[0], b[1]), (b[2], b[3]), light(rgb, 0.1), 0.6)
                self._line((b[0], b[3]), (b[2], b[1]), light(rgb, 0.1), 0.6)
            self._label(it, small=True)
            return
        if m == C.CEILING:
            cu, cv = it.centre()
            self._ellipse(cu, cv, max(it.w, 6.0) / 2.0, rgb, stroke, w, tag=it)
            self._label(it)
            return
        if m == C.INFLOOR:
            self._rect(b, fill=(51, 65, 85), stroke=stroke, w=w, tag=it)
            self._line((b[0], b[1]), (b[2], b[3]), (226, 232, 240), 0.8)
            self._line((b[0], b[3]), (b[2], b[1]), (226, 232, 240), 0.8)
            self._taken.append(self._screen(b))             # dark: no name over it
            return
        if m == C.UNDER:
            self._rect(b, fill=None, stroke=stroke, w=w, dash=True, tag=it)
            self._label(it, small=True)
            return
        fill = light(rgb, 0.55) if m != C.WALLHIGH else light(rgb, 0.2)
        self._rect(b, fill=fill, stroke=stroke, w=w, tag=it)
        for s in it.guards:
            a = it.hi if s == "hi" else it.lo
            p0 = S.wall_point(it.wall, a, it.y0, self.sc.W, self.sc.D)
            p1 = S.wall_point(it.wall, a, it.y0 + it.d + 1.0, self.sc.W, self.sc.D)
            self._line(p0, p1, INK, 3.0)
        self._label(it, small=(m == C.WALLHIGH or min(it.w, it.d) < 14.0))

    # -- primitives -------------------------------------------------------
    def _tagged(self, shape, tag):
        if tag is not None:
            shape.Tag = tag
            shape.ToolTip = tag.name
            shape.Cursor = Cursors.Hand
            shape.MouseLeftButtonDown += self._clicked
        self.cv.Children.Add(shape)
        return shape

    def _rect(self, r, fill=None, stroke=None, w=1.0, dash=False, tag=None):
        if self.M != ((1.0, 0.0), (0.0, 1.0)):       # turned: a polygon through its four corners
            s = Polygon()
            pc = PointCollection()
            for u, v in ((r[0], r[1]), (r[2], r[1]), (r[2], r[3]), (r[0], r[3])):
                pc.Add(self.xy(u, v))
            s.Points = pc
            if fill is not None:
                s.Fill = brush(fill)
            elif tag is not None:
                s.Fill = brush((255, 255, 255), 1)
            if stroke is not None:
                s.Stroke = brush(stroke)
                s.StrokeThickness = w
            if dash:
                s.StrokeDashArray = dashes(4, 3)
            return self._tagged(s, tag)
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
        p = self.xy(cu, cv)
        Canvas.SetLeft(s, p.X - s.Width / 2.0)
        Canvas.SetTop(s, p.Y - s.Height / 2.0)
        return self._tagged(s, tag)

    def _line(self, a, b, rgb, w=1.0, dash=False):
        s = WLine()
        pa, pb = self.xy(a[0], a[1]), self.xy(b[0], b[1])
        s.X1, s.Y1, s.X2, s.Y2 = pa.X, pa.Y, pb.X, pb.Y
        s.Stroke = brush(rgb)
        s.StrokeThickness = w
        if dash:
            s.StrokeDashArray = dashes(4, 3)
        s.IsHitTestVisible = False
        self.cv.Children.Add(s)

    def _poly(self, pts, rgb, w=1.0, dash=False):
        s = Polyline()
        pc = PointCollection()
        for p in pts:
            pc.Add(self.xy(p[0], p[1]))
        s.Points = pc
        s.Stroke = brush(rgb)
        s.StrokeThickness = w
        if dash:
            s.StrokeDashArray = dashes(3, 2)
        s.IsHitTestVisible = False
        self.cv.Children.Add(s)

    def _text(self, txt, at, rgb, size=11, centre=False, over=False):
        tb = TextBlock()
        tb.Text = txt
        if over:                                        # readable on top of what is there
            tb.Background = brush((255, 255, 255))
        tb.FontSize = size
        tb.Foreground = brush(rgb)
        tb.IsHitTestVisible = False
        dx = dy = 0.0
        tb.Measure(Size(1e4, 1e4))
        tw, th = tb.DesiredSize.Width, tb.DesiredSize.Height
        if centre:
            dx, dy = tw / 2.0, th / 2.0
        p = self.xy(at[0], at[1])
        self._taken.append(LB.box(p.X - dx + tw / 2.0, p.Y - dy + th / 2.0, tw, th))       # no item's name over it
        Canvas.SetLeft(tb, p.X - dx)
        Canvas.SetTop(tb, p.Y - dy)
        self.cv.Children.Add(tb)

    def _screen(self, r):
        """The box on the screen round a room rectangle."""
        p = [self.xy(u, v) for u in (r[0], r[2]) for v in (r[1], r[3])]
        return (min(q.X for q in p), min(q.Y for q in p), max(q.X for q in p), max(q.Y for q in p))

    def _name(self, txt, size):
        tb = TextBlock()
        tb.Text, tb.FontSize, tb.FontWeight, tb.Foreground = txt, size, FontWeights.SemiBold, brush(INK)
        tb.IsHitTestVisible = False
        return tb

    def _label(self, it, small=False, words=None, corner=False):
        """The item's short name, drawn when every item is (_put_labels)."""
        out = []
        for txt, size in words or ([(it.eq.short, 9.0)] if small else [(it.eq.short, 11.0), (it.eq.short, 9.0)]):
            if (txt, size) not in self._sizes:
                tb = self._name(txt, size)
                tb.Measure(Size(1e4, 1e4))
                self._sizes[(txt, size)] = (tb.DesiredSize.Width, tb.DesiredSize.Height)
            out.append((txt, size) + self._sizes[(txt, size)])
        self._labels.append((it, out, corner))

    def _put_labels(self):
        """The names clear of each other: the equipment's first, then the hood's, then the devices'."""
        sc, t = self.sc, self.wall_t
        room = self._screen((-t, -t, sc.W + t, sc.D + t))
        solid = [(it, self._screen(it.body)) for it, _w, _c in self._labels if it.eq.mount in (C.FLOOR, C.WALL)]
        lbs = []
        for it, words, corner in self._labels:
            m, r = it.eq.mount, self._screen(it.body)
            cu, cv = it.centre()
            within = -t <= cu <= sc.W + t and -t <= cv <= sc.D + t and m != C.ROOF
            if it is self.selected:
                rank = -1
            elif m == C.HOOD:
                rank = 1
            elif m in (C.CEILING, C.ROOF):
                rank = 2
            elif m in (C.WALLHIGH, C.ATTACH, C.UNDER):
                rank = 3 if min(it.w, it.d) >= 6.0 else 4
            else:
                rank = 0
            n = S.wall_normal(it.wall) if within else None
            out = self._vec(-n[0], -n[1]) if n is not None else None
            lbs.append(LB.Label(r, words, rank, out, corner, room if within else None,
                                [b for i, b in solid if i is not it] if rank >= 3 else ()))
        for lb, (txt, size, w, h), (x, y) in LB.place(lbs, self._taken):
            tb = self._name(txt, size)
            Canvas.SetLeft(tb, x - w / 2.0)
            Canvas.SetTop(tb, y - h / 2.0)
            self.cv.Children.Add(tb)
