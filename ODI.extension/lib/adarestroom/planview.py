# -*- coding: utf-8 -*-
"""One plan drawing for both tabs of the Restroom window (Create / Check).

The room is drawn as the Revit view shows it once it is known where it stands (as_in_view), else as seen from the
corridor: the door wall at the bottom, the corridor below it. The drain is drawn with arrows the way the waste water
flows (flowdraw). Every item
is drawn and labelled from its sprite (a rules Scene, built from the model or from a planned layout), with
its clearances dashed. Selected items and their clearances are highlighted; anything a failing check is
about is outlined red, and gets a review marker (odishared.ui.review) in its corner: red to fix, amber to look at.
The canvas only draws - clicks are handed back to the tab. (WPF / IronPython.)"""

import math

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Windows import Point
from System.Windows.Controls import Canvas, TextBlock
from System.Windows.Input import Cursors, Mouse, MouseButton, MouseButtonState
from System.Windows.Media import TranslateTransform
from System.Windows.Media import DoubleCollection, PointCollection, SolidColorBrush
from System.Windows.Media import Color as WColor
from System.Windows.Shapes import Line as WLine, Polygon, Polyline

from adarestroom import catalog as C
from adarestroom import layout as L
from adarestroom import sprites as SP
from odishared import flow as FL
from odishared import flowdraw as FD
from odishared.ui import review as RV
from odishared.ui import severity as SV

SHORT = {"wc": u"WC", "lav": u"LAV", "urinal": u"UR", "grab_side": u"GB", "grab_rear": u"GB", "grab_vert": u"GB",
         "tp": u"TP", "seat_cover": u"SC", "napkin": u"ND", "mirror": u"MIR", "soap": u"SOAP", "towel": u"PT",
         "dryer": u"HD", "hook": u"HK", "baby": u"BABY", "switch": u"SW", "gfci": u"GFCI", "sign": u"SIGN",
         "strobe": u"FA", "emergency": u"EM", "floor_drain": u"FD", "exhaust_fan": u"EF", "supply_grille": u"SA",
         "occ_ceiling": u"OS"}
ZONE_RGB = {"wc_clear": (59, 130, 246), "door": (239, 68, 68), "turning": (22, 163, 74)}
CFS_RGB = (202, 138, 4)
RED = (220, 38, 38)
SEL = (234, 88, 12)
INK = (31, 41, 55)
FAINT_INK = (107, 114, 128)
CORRIDOR_MAX = 72.0       # inches of corridor drawn below the door wall


def brush(rgb, a=255):
    return SolidColorBrush(WColor.FromArgb(a, rgb[0], rgb[1], rgb[2]))


def failing(checks):
    """(item keys, zone owners) that a failing check is about."""
    items, zones = set(), set()
    for c in checks or ():
        if not c.ok and c.severity == "fail":
            items |= set(c.keys or ())
            if c.zone:
                zones.add(c.zone)
    return items, zones


BESIDE = "beside"                   # selection id of the next room's outline


class PlanData(object):
    """What one drawing needs.

    scene      rules Scene (insts with body / zones, door, turning, W, D) in room-frame inches (u, v)
    f          (u, v) -> (x, y) view inches: x along the corridor wall, y up into the room (no scale)
    boundary   [(u, v)] room outline (None: the W x D rectangle)
    wall_t     finish + wall thickness drawn around the room, inches
    corridor   None or {"depth": inches or None (open), "label": text, "rays": [(along, hit or None, need)]}
    checks     rule Checks (red flags)
    ceiling    [(u, v, key)] ceiling devices (dots), and a floor drain (its letters)
    ids        {id(inst): selection id} (element id in the model, key in a plan); default: the key
    note       one line under the plan (e.g. side walls shared in a row)
    unknown    [((u0, v0, u1, v1), selection id)] things in the room that were not recognized
    ghosts     sprite insts of items left out, drawn grey and dashed where they would go (clickable)
    walls      True: the four walls are clickable (selection id "wall:<front|back|left|right>")
    drain      None or {"runs": [[(u, v), ...]] in the direction of flow, "out": [(u, v), ...] the leg to the sewer}
    beside     [([outline (u, v)], [[item outline]], label)] of the next room, drawn faint; a click gives BESIDE
    moved      [((u, v), (u, v), text)] where walls stand now that the plan has moved out
    view_note  a line saying how the plan is turned (as in the Revit view, or seen from the corridor)"""

    def __init__(self, scene, f, boundary=None, wall_t=4.0, corridor=None, checks=(), ceiling=(), ids=None,
                 note=None, unknown=(), ghosts=(), walls=False, drain=None, view_note=None, moved=(),
                 beside=()):
        self.scene, self.f = scene, f
        W, D = scene.W, scene.D
        self.boundary = list(boundary) if boundary else [(0.0, 0.0), (W, 0.0), (W, D), (0.0, D)]
        self.wall_t = max(float(wall_t or 0.0), 2.0)
        self.corridor = corridor
        self.checks = list(checks or ())
        self.ceiling = list(ceiling or ())
        self.ids = ids or {}
        self.note = note
        self.unknown = list(unknown or ())
        self.ghosts = list(ghosts or ())
        self.walls = bool(walls)
        self.drain = drain
        self.view_note = view_note
        self.moved = list(moved or ())
        self.beside = list(beside or ())

    def sel_id(self, inst):
        return self.ids.get(id(inst), inst.key)


VIEW = FL.VIEW                      # the active Revit view's right and up, shared by every plan drawing
refresh_view = FL.refresh_view


def as_in_view(world):
    """f drawing the plan as the Revit view shows it: world(u, v) -> plan (x, y) in the model, inches."""
    r, up = VIEW

    def f(u, v):
        x, y = world(u, v)
        return (x * r[0] + y * r[1], x * up[0] + y * up[1])
    return f


ZOOM_MIN, ZOOM_MAX = 0.5, 12.0


def rows_of(items, width, gap=18.0, per_char=5.6):
    """Legend items [(text, rgb)] in as many rows as the width takes: [[(x, text, rgb)]]."""
    rows, x = [[]], 0.0
    for txt, rgb in items:
        w = len(txt) * per_char
        if rows[-1] and x + w > width:
            rows.append([])
            x = 0.0
        rows[-1].append((x, txt, rgb))
        x += w + gap
    return rows


class PlanCanvas(object):
    """Draws a PlanData on a WPF Canvas. on_click(sel_id) is called when an item / the door is clicked.
    win: the window, for the review markers at the items of failing and doubtful checks; on_mark(sel_id, check):
    one was clicked (else on_click(sel_id)). marks: draw them.

    Zoom with the mouse wheel (about the cursor), pan by dragging with the right or middle button,
    zoom_fit() / zoom_by() for toolbar buttons; double-click empty space to fit."""

    def __init__(self, canvas, on_click=None, win=None, on_mark=None):
        self.cv = canvas
        self.on_click = on_click
        self.win, self.on_mark = win, on_mark
        self.marks = True
        self.zones = True              # draw the clearances (what is selected always shows its own)
        self.data = None
        self.selected = set()          # selection ids
        self.zoom = 1.0
        self.pan = (0.0, 0.0)          # screen px, applied after the zoom about the canvas centre
        self._drag = None              # (start point, pan at start) while panning
        canvas.SizeChanged += lambda s, e: self.draw()
        canvas.MouseWheel += self._wheel
        canvas.MouseDown += self._down
        canvas.MouseMove += self._move
        canvas.MouseUp += self._up
        canvas.MouseLeftButtonDown += self._dbl

    # -- zoom / pan --------------------------------------------------------------------------------
    def zoom_fit(self):
        self.zoom, self.pan = 1.0, (0.0, 0.0)
        self.draw()

    def zoom_by(self, factor, at=None):
        cv = self.cv
        cx, cy = cv.ActualWidth / 2.0, cv.ActualHeight / 2.0
        mx, my = (at.X, at.Y) if at is not None else (cx, cy)
        z1 = self.zoom
        z2 = min(max(z1 * factor, ZOOM_MIN), ZOOM_MAX)
        px, py = self.pan
        bx, by = cx + (mx - cx - px) / z1, cy + (my - cy - py) / z1      # the unzoomed point under the cursor
        self.zoom = z2
        self.pan = (mx - cx - z2 * (bx - cx), my - cy - z2 * (by - cy))
        self.draw()

    def _wheel(self, sender, args):
        self.zoom_by(1.2 if args.Delta > 0 else 1.0 / 1.2, args.GetPosition(self.cv))
        args.Handled = True

    def _down(self, sender, args):
        if args.ChangedButton in (MouseButton.Right, MouseButton.Middle):
            self._drag = (args.GetPosition(self.cv), self.pan)
            self.cv.CaptureMouse()
            self.cv.Cursor = Cursors.SizeAll
            args.Handled = True

    def _move(self, sender, args):
        if self._drag is None:
            return
        if (Mouse.RightButton != MouseButtonState.Pressed and Mouse.MiddleButton != MouseButtonState.Pressed):
            self._up(sender, args)
            return
        p0, _pan = self._drag
        p = args.GetPosition(self.cv)
        self.cv.RenderTransform = TranslateTransform(p.X - p0.X, p.Y - p0.Y)     # cheap while dragging

    def _up(self, sender, args):
        if self._drag is None:
            return
        p0, pan0 = self._drag
        p = args.GetPosition(self.cv)
        self._drag = None
        self.cv.ReleaseMouseCapture()
        self.cv.Cursor = None
        self.cv.RenderTransform = None
        self.pan = (pan0[0] + p.X - p0.X, pan0[1] + p.Y - p0.Y)
        self.draw()
        try:
            args.Handled = True
        except Exception:
            pass

    def _dbl(self, sender, args):
        if args.ClickCount == 2 and args.OriginalSource is self.cv:
            self.zoom_fit()

    def show(self, data, selected=None):
        self.data = data
        if selected is not None:
            self.selected = set(selected)
        self.draw()

    def select(self, ids):
        self.selected = set(i for i in (ids or ()) if i is not None)
        self.draw()

    # ------------------------------------------------------------------
    def _clicked(self, sender, args):
        if sender.Tag is not None and self.on_click is not None:
            self.on_click(sender.Tag)
            args.Handled = True

    def _marks(self, d, P):
        """A round marker (odishared.ui.review) in the corner of every item a failing or doubtful check is about, one
        beside the other when there are more; the tooltip says what is wrong. A click selects the item."""
        sc = d.scene
        n = {}
        for c in sorted(d.checks, key=SV.rank):
            sev = SV.of(c)
            if sev not in (SV.FAIL, SV.WARN):
                continue
            for key in sorted(set(getattr(c, "keys", None) or ())):
                spots = []
                if key == "door" and sc.door is not None:
                    hu, hv = sc.door["hinge"]
                    spots.append(("door", P(hu, hv)))
                for it in sc.insts:
                    if it.key == key and it.body is not None and not it.other:
                        b = it.body
                        pts = [P(u, v) for u in (b[0], b[2]) for v in (b[1], b[3])]
                        spots.append((d.sel_id(it), Point(max(p.X for p in pts), min(p.Y for p in pts))))
                for sid, q in spots:
                    k = n.get(sid, 0)
                    n[sid] = k + 1
                    tip = u"{0}\n{1}".format(c.text, c.ref) if getattr(c, "ref", None) else c.text
                    m = RV.marker(self.win, sev, tip=tip, on_click=lambda i=sid, c=c: self._mark_hit(i, c))
                    m.MouseLeftButtonDown += self._swallow          # not a click on the empty plan
                    RV.put(self.cv, m, q.X - k * (RV.SIZE + 2.0), q.Y)

    @staticmethod
    def _swallow(s, e):
        e.Handled = True

    def _mark_hit(self, sid, check):
        if self.on_mark is not None:
            self.on_mark(sid, check)
        elif self.on_click is not None:
            self.on_click(sid)

    def draw(self):
        cv = self.cv
        cv.Children.Clear()
        d = self.data
        if d is None or cv.ActualWidth < 60 or cv.ActualHeight < 60:
            return
        sc, f = d.scene, d.f
        door = sc.door
        bad_items, bad_zones = failing(d.checks)
        sel_keys = set()
        for i in sc.insts:
            if d.sel_id(i) in self.selected:
                sel_keys.add(i.key)
        if door is not None and "door" in self.selected:
            sel_keys.add("door")
        any_sel = bool(sel_keys)

        # -- extents in view inches ------------------------------------------------------------------
        pts = [f(u, v) for u, v in d.boundary]
        wt = d.wall_t
        co = d.corridor
        cdep = None
        if co is not None:
            cdep = min(co.get("depth") or CORRIDOR_MAX, CORRIDOR_MAX)
            if door is not None:                    # the corridor in front of the door wall, whichever way it is turned
                Lw = L.wall_length(door["wall"], sc.W, sc.D)
                pts += [f(*L.wall_point(door["wall"], a, -wt - cdep, sc.W, sc.D)) for a in (0.0, Lw)]
        if d.drain:
            pts += [f(u, v) for u, v in d.drain.get("out") or ()]
        for outline, _items, _t in d.beside:
            pts += [f(u, v) for u, v in outline]
        xs, ys = [p[0] for p in pts], [p[1] for p in pts]
        x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
        bottom = y0 - wt - 6.0
        left, right, top = x0 - wt - 14.0, x1 + wt + 30.0, y1 + wt + 22.0
        pad = 14.0
        legend = [(u"red = to fix", RED), (u"orange = selected", SEL)]
        if self.zones:
            legend.insert(0, (u"- - clearance", (59, 130, 246)))
        if d.ghosts:
            legend.append((u"grey dashed = left out", (148, 163, 184)))
        legend.append((u"wheel: zoom  ·  right-drag: pan" +
                       (u"  ({0:.0%})".format(self.zoom) if abs(self.zoom - 1.0) > 1e-6 else u""), FAINT_INK))
        legend = rows_of(legend, cv.ActualWidth - 16.0)
        W_, H_ = cv.ActualWidth, cv.ActualHeight - 4.0 - 14.0 * len(legend)       # room for the legend
        s = min((W_ - 2 * pad) / max(right - left, 1.0), (H_ - 2 * pad) / max(top - bottom, 1.0))
        ox = (W_ - (right - left) * s) / 2.0 - left * s
        oy = (H_ - (top - bottom) * s) / 2.0 + top * s
        z = self.zoom
        if abs(z - 1.0) > 1e-9 or self.pan != (0.0, 0.0):
            cx, cy = cv.ActualWidth / 2.0, cv.ActualHeight / 2.0
            s *= z
            ox = cx + z * (ox - cx) + self.pan[0]
            oy = cy + z * (oy - cy) + self.pan[1]

        def XY(x, y):
            return Point(ox + x * s, oy - y * s)

        def P(u, v):
            x, y = f(u, v)
            return XY(x, y)

        def shape(points, fill=None, stroke=INK, thick=1.0, dash=None, tag=None, closed=True, alpha=255,
                  fill_alpha=None):
            pc = PointCollection()
            for p in points:
                pc.Add(p)
            sh = Polygon() if closed else Polyline()
            sh.Points = pc
            if fill is not None:
                sh.Fill = brush(fill, fill_alpha if fill_alpha is not None else 255)
            if stroke is not None:
                sh.Stroke = brush(stroke, alpha)
                sh.StrokeThickness = thick
            if dash:
                sh.StrokeDashArray = DoubleCollection(dash)
            if tag is not None:
                sh.Tag = tag
                sh.Cursor = Cursors.Hand
                sh.MouseLeftButtonDown += self._clicked
            else:
                sh.IsHitTestVisible = False
            cv.Children.Add(sh)
            return sh

        def rect_pts(r):
            return [P(r[0], r[1]), P(r[2], r[1]), P(r[2], r[3]), P(r[0], r[3])]

        placed = []          # label boxes already drawn (screen px), to keep accessory labels apart

        def free_spot(t, p, size, along_px):
            """p moved along the wall (screen vector along_px) until its label box overlaps no other."""
            w, h = len(t) * size * 0.56 + 2.0, size * 1.25
            for k in (0, 1, -1, 2, -2, 3, -3, 4, -4):
                q = Point(p.X + along_px[0] * k, p.Y + along_px[1] * k)
                box = (q.X - w / 2.0, q.Y - h / 2.0, q.X + w / 2.0, q.Y + h / 2.0)
                if all(box[2] <= b[0] or box[0] >= b[2] or box[3] <= b[1] or box[1] >= b[3] for b in placed):
                    placed.append(box)
                    return q
            placed.append((p.X - w / 2.0, p.Y - h / 2.0, p.X + w / 2.0, p.Y + h / 2.0))
            return p

        def text(t, p, size=10.0, rgb=INK, bold=False, center=False, bg=False):
            tb = TextBlock()
            tb.Text = t
            tb.FontSize = size
            tb.Foreground = brush(rgb)
            tb.IsHitTestVisible = False
            if bold:
                from System.Windows import FontWeights
                tb.FontWeight = FontWeights.SemiBold
            if bg:
                tb.Background = brush((255, 255, 255), 215)
            w = len(t) * size * 0.56
            Canvas.SetLeft(tb, p.X - (w / 2.0 if center else 0.0))
            Canvas.SetTop(tb, p.Y - size * 0.7)
            cv.Children.Add(tb)

        def line(a, b, rgb=INK, thick=1.0, dash=None, alpha=255):
            ln = WLine()
            ln.X1, ln.Y1, ln.X2, ln.Y2 = a.X, a.Y, b.X, b.Y
            ln.Stroke = brush(rgb, alpha)
            ln.StrokeThickness = thick
            if dash:
                ln.StrokeDashArray = DoubleCollection(dash)
            ln.IsHitTestVisible = False
            cv.Children.Add(ln)

        # -- corridor ----------------------------------------------------------------------------------
        if co is not None and door is not None:
            dw = door["wall"]
            Lw = L.wall_length(dw, sc.W, sc.D)
            band = [(-wt - 12.0, -wt), (Lw + wt + 12.0, -wt), (Lw + wt + 12.0, -wt - cdep), (-wt - 12.0, -wt - cdep)]
            pts_b = [P(*L.wall_point(dw, a, o, sc.W, sc.D)) for a, o in band]
            shape(pts_b, (14, 165, 233), (14, 165, 233), 1.0, [4.0, 3.0], fill_alpha=22)
            for a, hit, need in co.get("rays") or ():
                if hit is None:                  # open floor: only rays that meet an obstacle are drawn
                    continue
                reach = min(hit, cdep)
                ok = hit >= need - 0.01
                line(P(*L.wall_point(dw, a, -wt, sc.W, sc.D)), P(*L.wall_point(dw, a, -wt - reach, sc.W, sc.D)),
                     (22, 163, 74) if ok else RED, 1.4 if not ok else 1.0)
                if hit < cdep:
                    q = P(*L.wall_point(dw, a, -wt - hit, sc.W, sc.D))
                    line(Point(q.X - 3, q.Y - 3), Point(q.X + 3, q.Y + 3), RED if not ok else (22, 163, 74), 1.2)
            mid = P(*L.wall_point(dw, Lw / 2.0, -wt - cdep / 2.0, sc.W, sc.D))
            text(co.get("label") or u"CORRIDOR", mid, 9.5, (3, 105, 161), center=True)

        # -- the next room (a mirrored pair) -----------------------------------------------------------
        for outline, items, label in d.beside:
            pts_b = [P(u, v) for u, v in outline]
            shape(pts_b, None, (148, 163, 184), max(2.0 * min(wt, 6.0) * s, 3.0), alpha=90)
            shape(pts_b, (248, 250, 252), (148, 163, 184), 1.0, tag=BESIDE)
            for it in items:
                shape([P(u, v) for u, v in it], (226, 232, 240), (148, 163, 184), 0.8, tag=BESIDE, fill_alpha=160)
            text(label, Point(sum(q.X for q in pts_b) / len(pts_b), sum(q.Y for q in pts_b) / len(pts_b)), 10.5,
                 (100, 116, 139), bold=True, center=True, bg=True)

        # -- walls + room ----------------------------------------------------------------------------
        room_pts = [P(u, v) for u, v in d.boundary]
        shape(room_pts, None, (100, 116, 139), max(2.0 * wt * s, 3.0), alpha=150)
        shape(room_pts, (255, 255, 255), INK, 1.3)
        if d.walls:
            for w in ("front", "back", "left", "right"):
                Lw = L.wall_length(w, sc.W, sc.D)
                band = [P(*L.wall_point(w, a_, o_, sc.W, sc.D)) for a_, o_ in
                        ((-wt, 0.0), (Lw + wt, 0.0), (Lw + wt, -wt), (-wt, -wt))]
                tag = u"wall:" + w
                hot = tag in self.selected
                shape(band, SEL if hot else (100, 116, 139), SEL if hot else None, 1.0, tag=tag,
                      fill_alpha=150 if hot else 1)

        # -- clearances --------------------------------------------------------------------------------
        def zone(points, rgb, owner, closed=True):
            hot = owner in sel_keys
            if not self.zones and not hot:
                return
            if owner in bad_zones:
                rgb = RED
            fa = 70 if hot else (14 if any_sel else 26)
            sa = 255 if (hot or not any_sel or owner in bad_zones) else 120
            shape(points, rgb, rgb, 2.4 if hot else 1.1, [5.0, 3.0], alpha=sa, fill_alpha=fa)

        for inst, z, r in sc.zone_rects():
            zone(rect_pts(r), ZONE_RGB.get(z.name, CFS_RGB), inst.key)
        if door is not None:
            zone(rect_pts(door["man"]), ZONE_RGB["door"], "door")
        if sc.turning is not None:
            u, v, rad = sc.turning
            zone([P(u + rad * math.cos(2 * math.pi * k / 48.0), v + rad * math.sin(2 * math.pi * k / 48.0))
                  for k in range(48)], ZONE_RGB["turning"], "turning")

        # -- not recognized ------------------------------------------------------------------------------
        for r, sid in d.unknown:
            hot = sid in self.selected
            shape(rect_pts(r), (245, 158, 11), SEL if hot else (217, 119, 6), 2.4 if hot else 1.2, [3.0, 2.0],
                  tag=sid, fill_alpha=60)
            text(u"?", P((r[0] + r[2]) / 2.0, (r[1] + r[3]) / 2.0), 12.0, (180, 83, 9), bold=True, center=True)

        # -- items left out (ghosts) --------------------------------------------------------------------
        labels = []
        for inst in d.ghosts:
            if inst.body is None:
                continue
            hot = inst.key in self.selected
            shape(rect_pts(inst.body), (241, 245, 249), SEL if hot else (148, 163, 184), 2.4 if hot else 1.0,
                  [3.0, 2.0], tag=inst.key, fill_alpha=170)
            lab = SHORT.get(inst.key, inst.key[:4].upper())
            if inst.wall is not None:
                labels.append((inst, lab, SEL if hot else (148, 163, 184), hot))
            else:
                b = inst.body
                text(lab, P((b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0), 8.5, (148, 163, 184), center=True)

        # -- items -------------------------------------------------------------------------------------
        order = sorted([i for i in sc.insts if not i.other], key=lambda i: (i.kind == SP.FIXTURE, d.sel_id(i) in self.selected))
        for inst in order:
            if inst.body is None:
                continue
            sid = d.sel_id(inst)
            hot = sid in self.selected
            bad = inst.key in bad_items
            if inst.kind == SP.FIXTURE:
                fill = (226, 232, 240)
            elif inst.kind == SP.BAR:
                fill = (71, 85, 105)
            else:
                fill = (148, 163, 184)
            stroke = RED if bad else (SEL if hot else (71, 85, 105))
            thick = (3.0 if hot else 2.2) if bad else (2.6 if hot else 1.0)
            b = inst.body
            shape(rect_pts(b), fill, stroke, thick, tag=sid)
            if hot and bad:
                shape(rect_pts((b[0] - 2.5, b[1] - 2.5, b[2] + 2.5, b[3] + 2.5)), None, SEL, 1.4, [3.0, 2.0])
            lab = getattr(inst, "label", None) or SHORT.get(inst.key, inst.key[:4].upper())
            col = RED if bad else (SEL if hot else INK)
            if getattr(inst, "label", 1) is None and inst.kind != SP.FIXTURE:
                continue                    # partitions (multi-stall rooms): no label
            if inst.kind == SP.FIXTURE:
                cu, cv_ = (b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0
                q = P(cu, cv_)
                w_, h_ = len(lab) * 10.5 * 0.56, 13.0
                placed.append((q.X - w_ / 2.0, q.Y - h_ / 2.0, q.X + w_ / 2.0, q.Y + h_ / 2.0))
                text(lab, q, 10.5, col, bold=True, center=True)
            elif inst.wall is not None:
                labels.append((inst, lab, col, hot or bad))

        # accessory labels: just off the wall, slid along it when they would overlap
        for inst, lab, col, strong in labels:
            b = inst.body
            nu, nv = L.wall_normal(inst.wall)
            cu, cv_ = (b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0
            off = inst.d / 2.0 + 5.0
            p0 = P(cu + nu * off, cv_ + nv * off)
            tu, tv = (1.0, 0.0) if inst.wall in ("front", "back") else (0.0, 1.0)
            p1 = P(cu + nu * off + tu, cv_ + nv * off + tv)
            dx, dy = p1.X - p0.X, p1.Y - p0.Y
            n = math.hypot(dx, dy) or 1.0
            step = 8.5 * 0.56 * len(lab) + 4.0 if abs(dx) > abs(dy) else 12.0
            q = free_spot(lab, p0, 8.5, (dx / n * step, dy / n * step))
            text(lab, q, 8.5, col, bold=strong, center=True, bg=True)

        for u, v, key in d.ceiling:
            p = P(u, v)
            if key == "floor_drain":
                text(SHORT[key], p, 8.5, (14, 116, 144), bold=True, center=True, bg=True)
                continue
            from System.Windows.Shapes import Ellipse
            e = Ellipse()
            e.Width = e.Height = 7
            e.Fill = brush((250, 204, 21) if key.startswith("light") else (14, 165, 233))
            e.Stroke = brush((120, 120, 120))
            e.IsHitTestVisible = False
            Canvas.SetLeft(e, p.X - 3.5)
            Canvas.SetTop(e, p.Y - 3.5)
            cv.Children.Add(e)

        # -- door ------------------------------------------------------------------------------------------
        if door is not None:
            dw = door["wall"]
            hu, hv = door["hinge"]
            lu, lv = L.wall_point(dw, door["latch_a"], 0.0, sc.W, sc.D)
            # opening in the wall: clear the wall band between the jambs (outside the finish face only)
            ha = door["hinge_a"]
            la = door["latch_a"]
            shape([P(*L.wall_point(dw, a_, o_, sc.W, sc.D)) for a_, o_ in
                   ((ha, -0.6), (la, -0.6), (la, -wt - 1.0), (ha, -wt - 1.0))], (250, 250, 250), None)
            nu, nv = L.wall_normal(dw)
            sg = 1.0 if door["swing"] == "in" else -1.0
            leaf = door["leaf"]
            a_open = math.atan2(sg * nv, sg * nu)
            a_latch = math.atan2(lv - hv, lu - hu)
            da = (a_latch - a_open + math.pi) % (2 * math.pi) - math.pi
            arc = [P(hu + leaf * math.cos(a_open + da * k / 24.0), hv + leaf * math.sin(a_open + da * k / 24.0))
                   for k in range(25)]
            hot = "door" in sel_keys
            bad = "door" in bad_items or "door" in bad_zones
            shape([P(hu, hv), arc[0]], None, RED if bad else (SEL if hot else INK), 3.2 if hot else 2.4,
                  tag="door", closed=False)
            shape(arc, None, FAINT_INK, 1.0, [3.0, 3.0], closed=False)

        # -- walls the plan has moved out: where they stand now ------------------------------------------
        for a, b, t in d.moved:
            pa, pb = P(*a), P(*b)
            line(pa, pb, RED, 1.8, [4.0, 3.0])
            text(t, Point((pa.X + pb.X) / 2.0, (pa.Y + pb.Y) / 2.0), 9.5, RED, bold=True, center=True, bg=True)

        # -- dimensions ------------------------------------------------------------------------------
        dim_rgb = (75, 85, 99)

        def dim(a, b, txt, side_px=0.0):
            line(a, b, dim_rgb, 0.8)
            dx, dy = b.X - a.X, b.Y - a.Y
            n = math.hypot(dx, dy) or 1.0
            px, py = -dy / n * 4.0, dx / n * 4.0
            for q in (a, b):
                line(Point(q.X - px, q.Y - py), Point(q.X + px, q.Y + py), dim_rgb, 0.8)
            m = Point((a.X + b.X) / 2.0, (a.Y + b.Y) / 2.0)
            text(txt, Point(m.X + side_px, m.Y), 9.5, dim_rgb, center=(side_px == 0.0), bg=True)

        rc = [f(u, v) for u, v in ((0.0, 0.0), (sc.W, 0.0), (sc.W, sc.D), (0.0, sc.D))]
        rx0, rx1 = min(p[0] for p in rc), max(p[0] for p in rc)
        ry0, ry1 = min(p[1] for p in rc), max(p[1] for p in rc)
        dim(XY(rx0, y1 + wt + 10.0), XY(rx1, y1 + wt + 10.0), C.fmt_ft_in(rx1 - rx0))
        dim(XY(x1 + wt + 10.0, ry0), XY(x1 + wt + 10.0, ry1), C.fmt_ft_in(ry1 - ry0), 4.0)

        # selected item: centreline from the nearer end of its wall (WC offset, accessory spacing)
        for inst in sc.insts:
            if inst.key not in sel_keys or inst.wall is None or inst.kind == SP.EXTERIOR:
                continue
            Lw = L.wall_length(inst.wall, sc.W, sc.D)
            end = 0.0 if inst.along <= Lw / 2.0 else Lw
            off = inst.d + 8.0
            a = P(*L.wall_point(inst.wall, end, off, sc.W, sc.D))
            b = P(*L.wall_point(inst.wall, inst.along, off, sc.W, sc.D))
            line(P(*L.wall_point(inst.wall, inst.along, 0.0, sc.W, sc.D)), b, SEL, 0.8, [2.0, 2.0])
            dim(a, b, u'{0:g}"'.format(round(abs(inst.along - end), 1)))
            break

        # -- review markers: one per failing / doubtful check at each item it is about ---------------------
        if self.marks and self.win is not None:
            self._marks(d, P)

        # -- waste water -------------------------------------------------------------------------------
        if d.drain:
            FD.draw(cv, [[P(u, v) for u, v in r] for r in d.drain.get("runs") or ()],
                    [P(u, v) for u, v in d.drain.get("out") or ()])

        # -- legend ------------------------------------------------------------------------------------
        for k, row in enumerate(legend):
            for x, txt, rgb in row:
                text(txt, Point(8.0 + x, cv.ActualHeight - 10.0 - 14.0 * (len(legend) - 1 - k)), 9.5, rgb)
        if d.note:
            text(d.note, Point(8.0, 12.0), 9.5, (217, 119, 6))
        if d.view_note:
            text(d.view_note, Point(8.0, 26.0 if d.note else 12.0), 9.5, FAINT_INK)
