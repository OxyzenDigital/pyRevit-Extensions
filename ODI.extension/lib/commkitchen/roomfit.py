# -*- coding: utf-8 -*-
"""A kitchen in a room that is there (docs/LAYOUT_STANDARD.md, steps 1, 3 and 5): arranged within its walls, around its
doors, columns and what stands there; and when it does not fit, the least change that makes it fit.

Room       the room as data: its corners, which sides are walls and how far each can go, its doors, what stands in it.
           reader.room_model() makes one from Revit, polygon() one for the tests.
View       the room seen from one of its walls as the hood wall, with walls moved out or not.
arrange()  the best layout in it; offers() what makes a room that fails pass, the least change first, each tried.

A wall is moved as {side of the room: whole inches out}. Pure Python, inches; the room's own frame is u, v as reader._frame
gives it, and a quarter turn per hood wall as reader._turn."""

import copy
import sys

from commkitchen import catalog as C
from commkitchen import choices as CH
from commkitchen import layout as L
from commkitchen import sprites as S
from odishared import roomoutline as RO

MOVE_MAX = 48            # inches one wall is moved at most
MOVE_STEP = 4
ELL_MIN = 36.0           # a missing corner smaller than this is a jog, not an L
ODD_MAX = 0.2            # of the rectangle that jogs may take: more, and it is not a rectangle or an L
NO_ROOM = {"W": None, "D": None, "wing_back": None, "wing_side": None, "shape": "rect", "sides": {}, "doors": [], "blocks": [],
           "standing": []}
NO_DOOR = {"door_wall": "auto", "door_pos": "auto", "door_leaf": C.DOOR_LEAF, "door_leaves": 1, "door_swing": "both",
           "door_hinge": "lo"}


def short(label):
    return label.split(u",")[0].split(u" (")[0]


class Side(object):
    """One side of the room, from its corner to the next. wall: is it one (else open); top: whole inches it can go out, 0 when
    it cannot; why: what sets that; ref: odishared.roomwalls.Side, for the move and what it does next door."""

    def __init__(self, label=u"", wall=True, top=MOVE_MAX, why=u"", ref=None):
        self.label, self.wall, self.top, self.why, self.ref = label, wall, int(min(top, MOVE_MAX)), why, ref


class Door(object):
    """A door: the side it is in, its middle and its hinge end on the wall's face."""

    def __init__(self, side, at, hinge, leaf=C.DOOR_LEAF, leaves=1, swing="in", ref=None):
        self.side, self.at, self.hinge, self.leaf, self.leaves, self.swing, self.ref = side, at, hinge, leaf, leaves, swing, ref


class Room(object):
    def __init__(self, name, pts, sides, doors=(), blocks=(), t_wall=6.0, ident=None):
        """pts: the corners counter-clockwise, side i from pts[i] on. blocks: [(name, (u0, v0, u1, v1), z0, z1)]."""
        self.name, self.pts, self.sides = name, [tuple(p) for p in pts], list(sides)
        self.doors, self.blocks, self.t_wall, self.id = list(doors), list(blocks), t_wall, ident
        self.scenes = {}             # {quarter: Scene read from the model} where equipment stands in it
        self.design = None           # the settings it was built with
        self.frames = None           # {quarter: builder.Frame} of the walls as they are
        self._views = {}

    def same(self, o):
        """Is it as it was when it was read?"""
        def sig(r):
            return ([(round(p[0]), round(p[1])) for p in r.pts],
                    [(d.side, round(d.at[0]), round(d.at[1]), round(d.leaf), d.swing) for d in r.doors],
                    [(b[0], [round(x) for x in b[1]]) for b in r.blocks],
                    [[(i.key, round(i.centre()[0]), round(i.centre()[1])) for i in r.scenes[q].insts] for q in sorted(r.scenes)])
        return self.id == o.id and sig(self) == sig(o)

    def view(self, q, moves=None):
        k = (q, tuple(sorted((moves or {}).items())))
        got = self._views.get(k)
        if got is None:
            got = self._views[k] = View(self, q, moves or {})
        return got


def polygon(pts, doors=(), blocks=(), tops=None, name=u"Room"):
    """A room for the tests. pts: counter-clockwise from (0, 0). doors: [(side, its middle along the side, leaf, swing)];
    tops: {side: inches it can go out}."""
    tops = tops or {}
    sides = [Side(u"side {0}".format("ABCDEFGH"[i % 8]), top=tops.get(i, MOVE_MAX)) for i in range(len(pts))]
    out = []
    for i, x, leaf, swing in doors:
        a, b = pts[i], pts[(i + 1) % len(pts)]
        n = max(abs(b[0] - a[0]), abs(b[1] - a[1]))
        u = ((b[0] - a[0]) / float(n), (b[1] - a[1]) / float(n))
        out.append(Door(i, (a[0] + u[0] * x, a[1] + u[1] * x), (a[0] + u[0] * (x - leaf / 2.0), a[1] + u[1] * (x - leaf / 2.0)),
                        leaf, 1, swing))
    return Room(name, pts, sides, out, blocks)


def rectangle(W, D, doors=(), blocks=(), tops=None, name=u"Room"):
    return polygon([(0.0, 0.0), (W, 0.0), (W, D), (0.0, D)], doors, blocks, tops, name)


# ---------------------------------------------------------------------------
# The room from one of its walls
# ---------------------------------------------------------------------------
def inside(pts, u, v):
    hit = False
    for a, b in zip(pts, pts[1:] + pts[:1]):
        if (a[1] > v) != (b[1] > v) and u < a[0] + (v - a[1]) * (b[0] - a[0]) / (b[1] - a[1]):
            hit = not hit
    return hit


def missing(pts):
    """The rectangles outside the outline but within the rectangle round it."""
    us, vs = sorted(set([round(p[0], 2) for p in pts])), sorted(set([round(p[1], 2) for p in pts]))
    rows = []
    for v0, v1 in zip(vs, vs[1:]):
        for u0, u1 in zip(us, us[1:]):
            if u1 - u0 < 0.3 or v1 - v0 < 0.3 or inside(pts, (u0 + u1) / 2.0, (v0 + v1) / 2.0):
                continue
            last = rows[-1] if rows else None
            if last is not None and last[1] == v0 and abs(last[2] - u0) < 0.3:
                last[2] = u1
            else:
                rows.append([u0, v0, u1, v1])
    out = []
    for r in rows:
        under = [o for o in out if o[0] == r[0] and o[2] == r[2] and abs(o[3] - r[1]) < 0.3]
        if under:
            under[0][3] = r[3]
        else:
            out.append(r)
    return [tuple(r) for r in out]


class View(object):
    """The room with one of its walls at v = 0, the hood wall. W, D; ell: (shape, depth of the hood wing, width of the side
    wing) or None; sides {wall: open}; doors and blocks in this frame; names {wall: side of the room}. why: no kitchen can be
    laid out from here."""

    def __init__(self, room, q, moves):
        pts = RO.moved(room.pts, moves) if moves else list(room.pts)
        self.room, self.q, self.moves, self.why = room, q, moves, None
        self.u0, self.v0 = min([p[0] for p in pts]), min([p[1] for p in pts])
        self.w0, self.d0 = max([p[0] for p in pts]) - self.u0, max([p[1] for p in pts]) - self.v0
        self.W, self.D = (self.w0, self.d0) if q % 2 == 0 else (self.d0, self.w0)
        self.pts = [self.to(p) for p in pts]
        W, D = self.W, self.D
        gone = missing(self.pts)
        corner = [r for r in gone if (r[0] < 0.5 or r[2] > W - 0.5) and (r[1] < 0.5 or r[3] > D - 0.5) and
                  min(r[2] - r[0], r[3] - r[1]) >= ELL_MIN]
        self.ell = None
        if len(corner) == 1:
            r = corner[0]
            gone.remove(r)
            if r[1] < 0.5:
                self.why = u"the missing corner of the L is on that side"
            else:
                self.ell = ("ell-left", r[1], r[0]) if r[2] > W - 0.5 else ("ell-right", r[1], W - r[2])
        self.odd = sum([(r[2] - r[0]) * (r[3] - r[1]) for r in gone]) / max(W * D, 1.0)
        self.cfg = L.Config()
        if self.ell:
            self.cfg.shape, self.cfg.wing_back, self.cfg.wing_side = self.ell
        self._name_sides()
        if self.why is None and self.sides.get("back") == "open":
            self.why = u"there is no wall on that side"
        self.blocks = [(u"the jog of the wall", r, 0.0, 240.0) for r in gone]
        for name, r, z0, z1 in room.blocks:
            p, s = self.to((r[0], r[1])), self.to((r[2], r[3]))
            self.blocks.append((name, (min(p[0], s[0]), min(p[1], s[1]), max(p[0], s[0]), max(p[1], s[1])), z0, z1))
        self._hang_doors()

    def to(self, p):
        """A point of the room's own frame, in this one."""
        u, v, w, d = p[0] - self.u0, p[1] - self.v0, self.w0, self.d0
        for _n in range(self.q % 4):
            u, v, w, d = v, w - u, d, w
        return (u, v)

    def _name_sides(self):
        W, D, n, room = self.W, self.D, len(self.pts), self.room
        ws = L.walls(self.cfg, W, D)
        self.sides, self.names, self.at = {}, {}, []           # at: the kitchen's wall each side of the room belongs to
        run = dict((w + "", [0.0, 0.0]) for w in ws)         # length that is wall, length that is open
        for i in range(n):
            a, b = self.pts[i], self.pts[(i + 1) % n]
            o = RO.outward(a, b)
            m, ln = ((a[0] + b[0]) / 2.0, (a[1] + b[1]) / 2.0), abs(b[0] - a[0]) + abs(b[1] - a[1])
            best = None
            for w in ws:
                nu, nv = S.wall_normal(w)
                if nu * o[0] + nv * o[1] > -0.9:
                    continue
                x, y = S.wall_xy(w, m[0], m[1], W, D)
                lo, hi = S.span(w, W, D)
                off = abs(y) + max(lo - x, x - hi, 0.0)
                if best is None or off < best[0]:
                    best = (off, w + "", abs(y) < 0.5 and ln >= 0.9 * (hi - lo))
            self.at.append(best[1])
            run[best[1]][0 if room.sides[i].wall else 1] += ln
            if best[2]:
                self.names[best[1]] = i
        for w in ws:
            if run[w + ""][1] and run[w + ""][0] < 0.5 * S.wall_len(w, W, D):
                self.sides[w + ""] = "open"

    def _hang_doors(self):
        W, D, room = self.W, self.D, self.room
        ws = dict((w + "", w) for w in L.walls(self.cfg, W, D))
        self.doors = []
        for d in room.doors:
            o = RO.outward(room.pts[d.side], room.pts[(d.side + 1) % len(room.pts)])
            by = self.moves.get(d.side, 0.0)                  # the door goes with its wall
            p, h = [self.to((x[0] + o[0] * by, x[1] + o[1] * by)) for x in (d.at, d.hinge)]
            w = ws[self.at[d.side]]
            lo, hi = S.span(w, W, D)
            a, b = S.wall_xy(w, p[0], p[1], W, D)[0], S.wall_xy(w, h[0], h[1], W, D)[0]
            self.doors.append((w + "", min(max(a, lo), hi), d.leaf, d.leaves, d.swing, "lo" if b < a else "hi"))

    def into(self, cfg, free=False):
        """A copy of cfg for this room. free: what stands in it may be moved, but for the hood and what is not the tool's."""
        c = L.Config.from_dict(cfg.to_dict())
        for k, v in list(NO_ROOM.items()) + (list(NO_DOOR.items()) if self.doors else []):
            setattr(c, k, copy.copy(v))
        c.W, c.D, c.sides = self.W, self.D, dict(self.sides)
        if self.ell:
            c.shape, c.wing_back, c.wing_side = self.ell
        if self.doors:
            c.door_wall, c.door_pos, c.door_leaf, c.door_leaves, c.door_swing, c.door_hinge = self.doors[0]
            c.doors = [list(d) for d in self.doors[1:]]
        c.blocks = [[n, list(r), z0, z1] for n, r, z0, z1 in self.blocks]
        c.standing = [_row(i) for i in self.standing() if not free or not may_move(i)]
        if self.room.scenes:
            c.arrange = None
        h = next((r for r in c.standing if r["key"] == "hood"), None)
        if h is not None:
            c.hood_on, c.hood_len = True, h["w"]
            c.hood_pos = "left" if h["along"] < self.W * 0.4 else "right" if h["along"] > self.W * 0.6 else "center"
        CH.tidy(c)
        return c

    def insts(self):
        """Copies of everything of the kitchen that stands in the room, devices too, in this frame."""
        sc = self.room.scenes.get(self.q)
        if sc is None:
            return []
        a, b = self.to((0.0, 0.0)), self.room.view(self.q).to((0.0, 0.0))
        du, dv = a[0] - b[0], a[1] - b[1]
        out = []
        for i in sc.insts:
            j = copy.copy(i)
            j.guards, j.serves = list(i.guards), list(i.serves or [])
            if self.moves:                                    # it stays where it is in the model
                j.relocate(L.wall(self.cfg, i.wall + "", self.W, self.D), i.along + (du if S.horiz(i.wall) else dv),
                           self.W, self.D, sc.cfg.aisle)
            out.append(j)
        return out

    def standing(self):
        return [i for i in self.insts() if i.solid or i.key == "hood"]


def may_move(i):
    """Can the tool stand it elsewhere? Its own families; never the hood, the one item the rest depends on."""
    return i.key != "hood" and i.solid and bool(getattr(i, "ours", False))


def _row(i):
    return {"key": i.key, "wall": i.wall + "", "along": i.along, "y0": i.y0, "w": i.w, "d": i.d, "z0": i.z0, "z1": i.z1,
            "id": None if i.elem_id is None else int(i.elem_id), "label": i.label}


def turns(room):
    """The walls the hood can go on. A hood that stands there, or else its cook line, says which."""
    return [q for q in range(4) if room.view(q).why is None and (not room.scenes or q in room.scenes)]


def blocked(room):
    """Why nothing can be laid out in the room, or None."""
    odd = min([room.view(q).odd for q in range(4)])
    if odd > ODD_MAX:
        return u"it is not a rectangle or an L (its corners and jogs take {0:.0f}% of it)".format(100.0 * odd)
    if not turns(room):
        why = sorted(set([room.view(q).why for q in (room.scenes or range(4)) if room.view(q).why]))
        return u"there is no wall the hood can go on: " + u"; ".join(why)
    return None


def wanted(cfg, room):
    """cfg with at least what stands in the room counted in its equipment."""
    c = L.Config.from_dict(cfg.to_dict())
    for sc in list(room.scenes.values())[:1]:
        n = {}
        for i in sc.insts:
            n[i.key] = n.get(i.key, 0) + 1
        c.hood_on = c.hood_on or "hood" in n
        for k, m in n.items():
            if k in C.HOT_KEYS:
                CH.set_hot(c, k, max(m, c.hot.count(k)))
            elif k in C.LINE_KEYS:
                CH.set_qty(c, k, max(m, CH.qty(c, k)))
    return c


# ---------------------------------------------------------------------------
# Steps 1 to 4: the arrangement
# ---------------------------------------------------------------------------
class Plan(object):
    """sc, info as layout.plan(); turn: the hood wall; cfg: the settings it was made with, in the room."""

    def __init__(self, sc, info, turn, cfg):
        self.sc, self.info, self.turn, self.cfg = sc, info, turn, cfg


def arrange(cfg, room, turn=None, moves=None, free=False, stop=None, frame=None):
    """The best arrangement in the room: every wall the hood can go on, or wall `turn`. frame(q): where it stands in the
    model, for the sewer."""
    best = None
    ties = []
    jobs = []
    for q in ([turn] if turn is not None else turns(room)):
        v = room.view(q, moves)
        if v.why is not None:
            continue
        c = v.into(cfg, free)
        c.sewer_frame = frame(q) if frame is not None else None
        c._stop = stop
        jobs.append((q, c))
    got, known = {}, set(L._PLANS)
    for n, (q, c) in enumerate(jobs):          # each search one after another (its tries are spread over the cores) ...
        k = L._plan_key(c)
        if k not in known:
            known.add(k)
            got[n] = L.plan(c)
            if stop is not None and stop():
                break
    rest = [n for n in range(len(jobs)) if n not in got]
    if not (stop is not None and stop()):      # ... then the walls with the same settings, only laid out again: together
        kept = [n for n in rest if L._plan_key(jobs[n][1]) in L._PLANS]
        for n in rest:
            if n not in kept:                  # its search was let go (the store was full): searched again, here
                got[n] = L.plan(jobs[n][1])
        for n, p in zip(kept, _many(lambda n: L.plan(jobs[n][1]), kept)):
            got[n] = p
    for n, (q, c) in enumerate(jobs):
        if n not in got:                       # stopped before it
            continue
        sc, info = got[n]
        rank = (len(sc.failures), L.by_hood(sc.cfg, sc.W, sc.D), -sc.W)
        if best is None or rank < best[0]:
            best = (rank, Plan(sc, info, q, c))
            ties = []
        elif rank == best[0]:
            ties.append(Plan(sc, info, q, c))
        if stop is not None and stop():
            break
    if best is None:
        return None
    p = best[1]
    p.ties = [] if room.scenes else ties              # hood walls that serve as well: piped() chooses by the piping
    if room.scenes:
        p.sc = _on_what_stands(p.sc, room.view(p.turn, moves))
        p.info = dict(p.info, ok=not p.sc.failures)
    return p


def piped(p, room, t_wall=None, stop=None):
    """The arrangement to build, after arrange(): p, or another hood wall that serves as well when the piping of p runs
    into itself or into something and its own does less so. Kept apart from arrange(), which stays quick: the piping is
    the window's next step anyway, and stays with the plan chosen. t_wall: of the walls it stands in."""
    from commkitchen import mep as M
    others = getattr(p, "ties", None)
    if not others or p.sc.failures:
        return p
    t = t_wall or room.t_wall

    def trouble(o):
        o.sc.t_wall = t
        return M.problems(M.get(o.sc, t))
    bad = trouble(p)
    for o in others:
        if not bad or (stop is not None and stop()):
            break
        if len(M.first_pipe_problems(o.sc, t)) >= len(bad):
            continue                                # its first routing is no better: not worth its search
        b2 = trouble(o)
        if len(b2) < len(bad):
            p, bad = o, b2
    return p


def _on_what_stands(sc, v):
    """The planned scene on top of what is in the model: elements that are there are used (and moved, when the plan has them
    elsewhere); the devices and the rest follow as in Update. A hood that stands there stays as it is."""
    from commkitchen import replan as RPL
    old, new = v.insts(), [i for i in sc.insts if i.solid or i.key == "hood"]
    held = [r["id"] for r in sc.cfg.standing]
    loose = [i for i in old if (i.solid or i.key == "hood") and i.elem_id not in held]
    out = [i for i in old if i not in loose]
    for i in new:
        if i.elem_id is not None:
            continue                                          # stays: it is in `out` as it was read
        m = [o for o in loose if o.key == i.key]
        if not m:
            out.append(i)
            continue
        o = min(m, key=lambda o: L.rect_dist(o.body, i.body) + (0.0 if o.wall == i.wall else 1e4))
        loose.remove(o)
        if o.wall != i.wall or abs(o.along - i.along) > 0.25 or abs(o.y0 - i.y0) > 0.25:
            o.y0 = i.y0
            o.relocate(i.wall, i.along, sc.W, sc.D, sc.cfg.aisle)
            o.changed = o.shifted = True
        out.append(o)
    src = S.Scene(sc.cfg, sc.W, sc.D, sc.door, out + loose)
    src.t_wall = v.room.t_wall
    r = RPL.replan(src, hold=True)
    r.failures = list(sc.failures) + [f for f in r.failures if f not in sc.failures]
    r.notes = list(sc.notes) + [n for n in r.notes if n not in sc.notes]
    moved = [short(i.name) for i in r.insts if getattr(i, "shifted", False)]
    if moved:
        r.notes.append(u"Moved from where it stands: {0}.".format(u", ".join(moved)))
    return r


def passes(cfg, room, turn=None, moves=None, free=False, stop=None):
    """Does all of the equipment fit, from any of the walls? The quick answer, floor items only."""
    for q in ([turn] if turn is not None else turns(room)):
        v = room.view(q, moves)
        if v.why is not None:
            continue
        c = v.into(cfg, free)
        c._stop = stop
        if L.first_fit(c) is not None:
            return True
    return False


# ---------------------------------------------------------------------------
# Step 5: the least change that makes it fit
# ---------------------------------------------------------------------------
class Offer(object):
    """One change, tried and passing. kind: again | setting | walls | out; plan: what it gives."""

    def __init__(self, kind, label, cfg, turn, moves, free, plan):
        self.kind, self.label, self.cfg, self.turn, self.moves, self.free, self.plan = kind, label, cfg, turn, moves or {}, free, plan


def top(room, i):
    """(whole inches side i can go out, what sets that). Not away from what stands against it."""
    s = room.sides[i]
    if not s.wall:
        return 0, u"it is open, there is no wall"
    if i not in room.view(0).names.values() and i not in room.view(2).names.values():
        return 0, u"it has a jog"
    for q, sc in room.scenes.items():
        on = [x for x in sc.insts if (x.solid or x.key == "hood") and room.view(q).at[i] == x.wall and x.y0 < 6.0]
        if on:
            return 0, u"{0} stands against it".format(short(on[0].name))
    return s.top, s.why


def tops(room):
    return dict((i, top(room, i)[0]) for i in range(len(room.sides)))


def pairs(room, can):
    """The two walls to try together: one of each direction, those that can go farthest; then two that face each other."""
    n = len(room.pts)

    def flat(i):
        a, b = room.pts[i], room.pts[(i + 1) % n]
        return abs(b[0] - a[0]) >= abs(b[1] - a[1])
    by = sorted([i for i in can if can[i] >= MOVE_STEP], key=lambda i: (-can[i], i))
    a, b = [i for i in by if flat(i)], [i for i in by if not flat(i)]
    return [(x, y) for x in a[:1] for y in b[:2]] + [(s[0], s[1]) for s in (a, b) if len(s) > 1]


def moved_lines(room, q, moves):
    """[(from, to, text)]: where each wall that moves stands now, in the view of the plan."""
    v, n = room.view(q, moves), len(room.pts)
    return [(v.to(room.pts[i]), v.to(room.pts[(i + 1) % n]), u"{0}: {1} out".format(
        room.sides[i].label, C.fmt_ft_in(d))) for i, d in sorted((moves or {}).items())]


def move_text(room, moves):
    """the east wall 1'-2", and ...: for the buttons and the question."""
    return u" and ".join([u"the {0} {1}".format(room.sides[i].label[:1].lower() + room.sides[i].label[1:], C.fmt_ft_in(d))
                          for i, d in sorted(moves.items())])


MAX_CORES = 8                                  # at most this many at once
LOADED = ("layout", "walk", "rules", "arrange", "elec", "famspecs", "assembly", "mep", "mepcheck", "drainage")    # what a layout imports when needed


def cores():
    """How many to do at once: the cores _many uses under IronPython; 1 elsewhere (one by one)."""
    if sys.platform != "cli":
        return 1
    from System import Environment
    return max(1, min(MAX_CORES, Environment.ProcessorCount - 1))


_READY = []


def _ready():
    """Once, before the first threads: what they use loaded, so no thread sees a module another is still loading."""
    for m in LOADED:
        __import__("commkitchen." + m)
    import clr
    try:
        clr.AddReference("System.Threading.Tasks.Parallel")    # Revit 2025 on; before that it is in mscorlib
    except Exception:
        pass
    _READY.append(True)


def _many(fn, items):
    """[fn(x) for x in items], on several cores under IronPython (Revit; it has no global lock), else one by one."""
    items = list(items)
    if sys.platform != "cli" or len(items) < 2:
        return [fn(x) for x in items]
    if not _READY:
        _ready()
    from System import Action
    from System.Threading.Tasks import Parallel, ParallelOptions
    out, errs = [None] * len(items), []

    def one(i):
        try:
            out[i] = fn(items[i])
        except Exception as ex:
            errs.append(ex)
    opts = ParallelOptions()
    opts.MaxDegreeOfParallelism = cores()
    Parallel.For(0, len(items), opts, Action[int](one))
    if errs:
        raise errs[0]
    return out


def wall_moves(cfg, room, turn=None, stop=None, ok=None, free=False):
    """[{side: inches}], the least first; an inch less fails."""
    from odishared import leastmoves as LM
    halt = stop or (lambda: False)
    can = tops(room)
    test = ok or (lambda m: passes(cfg, room, turn, m, free, stop))
    if halt():
        return []
    return LM.find(lambda m: not halt() and test(m), can, pairs(room, can), MOVE_STEP,
                   None, _many)


class _Tries(object):
    """Lays each change out in full and keeps those that pass every check."""

    def __init__(self, room, stop, emit, frame, free):
        self.room, self.halt, self.emit, self.frame, self.got = room, stop or (lambda: False), emit, frame, []
        self.free = free

    def plan(self, c, turn=None, moves=None, free=None):
        """The Plan when it passes, else None."""
        from commkitchen import rules as R
        free = self.free if free is None else free
        if self.halt():
            return None
        p = arrange(c, self.room, turn, moves, free, self.halt, self.frame)
        if p is None or p.sc.failures or self.halt() or [x for x in R.run(p.sc) if x.severity == "fail"]:
            return None
        return None if self.halt() else p

    def add(self, kind, label, c, turn=None, moves=None, free=None):
        free = self.free if free is None else free
        p = self.plan(c, turn, moves, free)
        if p is None:
            return False
        self.got.append(Offer(kind, label, c, turn, moves, free, p))
        if self.emit is not None:
            self.emit(self.got[-1])
        return True


def _with(cfg, **kw):
    c = L.Config.from_dict(cfg.to_dict())
    for k, v in kw.items():
        setattr(c, k, v)
    return c


def offers(cfg, room, turn=None, stop=None, emit=None, frame=None, moves=None, free=False):
    """What makes it pass, the least change first, each one laid out and checked: another arrangement in the same walls, or one
    setting; only when there is none, the wall that moves least; then one thing left out. turn: the hood wall the user set;
    moves, free: what the user took already (another wall move starts from the room as it stands); emit(offer): called as
    each is found. Returns ([Offer], why no wall move is offered)."""
    t = _Tries(room, stop, emit, frame, free)
    if _same_walls(t, cfg, room, turn, moves):
        return t.got, u""
    plain = _with(cfg, arrange=None)
    n = _walls(t, plain, room, turn)
    _left_out(t, plain, room, turn)
    return t.got, u"" if n else no_move(room)


def _same_walls(t, cfg, room, turn, at):
    plain, free = _with(cfg, arrange=None), _with(cfg, arrange=None, hood_pos="auto")
    if L.is_arranged(cfg) and t.add("again", u"Arrange for me again", plain, turn, at):
        return True
    if cfg.hood_pos != "auto" and t.add("again", u"Hood at another place on its wall", free, turn, at):
        return True
    if turn is not None and len(turns(room)) > 1 and t.add("again", u"Hood on another wall of the room", free, None, at):
        return True
    if not t.free and [i for sc in room.scenes.values() for i in sc.insts if may_move(i)] and \
            t.add("again", u"Move the equipment that stands there", free, turn, at, True):
        return True
    for label, c in CH.fixes(plain):
        if (c.W, c.D) == (plain.W, plain.D) and c.hood_pos == plain.hood_pos and t.add("setting", label, c, turn, at) and \
                len(t.got) > 1:
            break
    return bool(t.got)


def _walls(t, cfg, room, turn):
    """Adds the least wall moves; how many."""
    # it fits and a rule fails: only a full look says what a move does
    full = (lambda m: t.plan(cfg, turn, m) is not None) if passes(cfg, room, turn, None, t.free, t.halt) else None
    n, can = 0, tops(room)
    for m in wall_moves(cfg, room, turn, t.halt, full, t.free):
        if t.halt() or n > 1:
            break
        m = dict(m)
        for _try in range(5):                                 # a device may need a little more than the equipment does
            if t.add("walls", u"Move {0} out".format(move_text(room, m)), cfg, turn, m):
                n += 1
                break
            i = max(m, key=lambda k: can[k] - m[k])
            if m[i] + 2 > can[i]:
                break
            m[i] += 2
    return n


def _left_out(t, cfg, room, turn):
    """One thing left out, the smallest first."""
    stands = [i.key for sc in list(room.scenes.values())[:1] for i in sc.insts]
    n = 0
    for _w, k in sorted([(C.EQUIP[k].w, k) for k in set([k for k, m, _x in cfg.line if m] + list(L.hot_keys(cfg)))]):
        if t.halt() or n >= 2:
            break
        c = _with(cfg)
        m = CH.qty(c, k) if k in C.LINE_KEYS else c.hot.count(k)
        if m <= stands.count(k):
            continue
        if k in C.LINE_KEYS:
            CH.set_qty(c, k, m - 1)
        else:
            CH.set_hot(c, k, m - 1)
        if passes(c, room, turn, None, t.free, t.halt) and t.add("out", u"Leave out {0} {1}".format(
                u"one" if m > 1 else u"the", short(C.EQUIP[k].Label).lower()), c, turn):
            n += 1


def no_move(room):
    """Why no wall is offered: each wall in a few words."""
    out = []
    for i, s in enumerate(room.sides):
        n, why = top(room, i)
        out.append(u"{0}: {1}".format(s.label, (u"{0} at most{1}".format(C.fmt_ft_in(n), u", " + why if why else u"")) if n else
                                      why or u"it cannot move"))
    return u"No wall of this room can go out far enough. " + u"; ".join(out) + u"."
