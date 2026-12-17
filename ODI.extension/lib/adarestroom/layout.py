# -*- coding: utf-8 -*-
"""Single-user ADA restroom layout engine: templates, compliance checks, optimizer.

Pure Python (IronPython 2.7 / CPython 3). Units: INCHES.

Canonical room frame (the builder maps it into the model):
    u = 0 .. W   from the WC side wall ("left", grab bars) to the opposite wall ("right")
    v = 0 .. D   from the wet wall ("back", WC) to the front wall ("front")
All values are FINISHED clear dimensions (face of finish), as ADA measures them.
"""

import copy
import math
import sys
import threading

from adarestroom import catalog as C
from adarestroom import plumbing as P
from adarestroom import rules as R
from adarestroom import sprites as SP
from odishared import leastmoves as LM

WALLS = ("back", "front", "left", "right")
CORNER_GAP = 2.0
WALL_GAP = 1.0


# ---------------------------------------------------------------------------
# Geometry
# ---------------------------------------------------------------------------
class Rect(object):
    __slots__ = ("u0", "v0", "u1", "v1")

    def __init__(self, u0, v0, u1, v1):
        self.u0, self.u1 = min(u0, u1), max(u0, u1)
        self.v0, self.v1 = min(v0, v1), max(v0, v1)

    def overlaps(self, o, tol=0.01):
        return (self.u0 < o.u1 - tol and o.u0 < self.u1 - tol and
                self.v0 < o.v1 - tol and o.v0 < self.v1 - tol)

    def inside(self, W, D, tol=0.01):
        return self.u0 >= -tol and self.v0 >= -tol and self.u1 <= W + tol and self.v1 <= D + tol

    def dist_to_point(self, u, v):
        du = max(self.u0 - u, 0.0, u - self.u1)
        dv = max(self.v0 - v, 0.0, v - self.v1)
        return math.sqrt(du * du + dv * dv)

    def as_tuple(self):
        return (self.u0, self.v0, self.u1, self.v1)

    def __getitem__(self, i):              # rules.py reads rects as (u0, v0, u1, v1)
        return (self.u0, self.v0, self.u1, self.v1)[i]

    def __repr__(self):
        return "Rect(%.1f,%.1f,%.1f,%.1f)" % self.as_tuple()


def wall_length(wall, W, D):
    return W if wall in ("back", "front") else D


def wall_rect(wall, along, width, proj, W, D):
    """Plan rect of an object centred at `along` on `wall`, projecting `proj` into the room."""
    a0, a1 = along - width / 2.0, along + width / 2.0
    if wall == "back":
        return Rect(a0, 0.0, a1, proj)
    if wall == "front":
        return Rect(a0, D - proj, a1, D)
    if wall == "left":
        return Rect(0.0, a0, proj, a1)
    return Rect(W - proj, a0, W, a1)


def wall_point(wall, along, dist, W, D):
    """(u, v) of a point `dist` in front of `wall` at `along`."""
    if wall == "back":
        return along, dist
    if wall == "front":
        return along, D - dist
    if wall == "left":
        return dist, along
    return W - dist, along


def wall_normal(wall):
    """Unit (du, dv) pointing from the wall into the room."""
    return {"back": (0.0, 1.0), "front": (0.0, -1.0), "left": (1.0, 0.0), "right": (-1.0, 0.0)}[wall]


def quadrant_hits(hinge, leaf, sign_a, sign_b, rect):
    """True if `rect` intersects the quarter circle of a door swing.

    hinge=(u,v); quadrant spans hinge + s*leaf along (sign_a on u, sign_b on v).
    """
    hu, hv = hinge
    qu0, qu1 = sorted((hu, hu + sign_a * leaf))
    qv0, qv1 = sorted((hv, hv + sign_b * leaf))
    cu0, cu1 = max(rect.u0, qu0), min(rect.u1, qu1)
    cv0, cv1 = max(rect.v0, qv0), min(rect.v1, qv1)
    if cu0 >= cu1 - 0.01 or cv0 >= cv1 - 0.01:
        return False
    return Rect(cu0, cv0, cu1, cv1).dist_to_point(hu, hv) < leaf - 0.01


# ---------------------------------------------------------------------------
# Layout records
# ---------------------------------------------------------------------------
class Item(object):
    """A placed object. wall=None for floor/ceiling objects (u, v given)."""

    def __init__(self, key, label, family, wall=None, along=0.0, width=0.0, proj=0.0,
                 z0=0.0, z1=0.0, u=None, v=None, plane="floor", **extra):
        self.key = key
        self.label = label
        self.family = family
        self.wall = wall
        self.along = along
        self.width = width
        self.proj = proj
        self.z0 = z0
        self.z1 = z1
        self.u = u
        self.v = v
        self.plane = plane          # floor | wall | ceiling | exterior
        self.params = extra.pop("params", {})
        self.rect = None
        for k, val in extra.items():
            setattr(self, k, val)

    def __repr__(self):
        return "<Item {0} {1}@{2:.1f}>".format(self.key, self.wall, self.along)


class Clearance(object):
    """Clear-floor area. shape 'rect' (wall-anchored) or 'circle'."""

    def __init__(self, key, label, rect=None, wall=None, along=0.0, offset=0.0, width=0.0, depth=0.0,
                 circle=None, owner=None):
        self.key = key
        self.label = label
        self.rect = rect
        self.wall = wall
        self.along = along
        self.offset = offset        # distance of the near edge from the wall
        self.width = width
        self.depth = depth
        self.circle = circle        # (u, v, r)
        self.owner = owner


Check = R.Check


DOOR_WALLS = ("front", "right", "back", "left")
LEGACY_DOOR = {"front_far": "front_hi", "front_near": "front_lo", "side": "right_hi"}
CLOCKWISE = {"back": "right", "right": "front", "front": "left", "left": "back"}
OPPOSITE = {"front": "back", "back": "front", "left": "right", "right": "left"}


def parse_door(pos):
    """'front_hi' -> ('front', 'hi'). Old keys (front_far / front_near / side) are translated."""
    pos = LEGACY_DOOR.get(pos, pos or "front_hi")
    wall, _s, end = pos.partition("_")
    return wall, (end or "hi")


class Config(object):
    """User choices feeding the engine.

    The door is always in the corridor wall the user picks in the model; which canonical wall that is
    (front, right, back or left of the WC corner) is what the engine optimizes - it sets how the WC
    faces the door. `hand` only mirrors the result (WC left or right as seen from the door)."""

    def __init__(self, **kw):
        self.room_type = kw.get("room_type", "unisex")
        self.wc = kw.get("wc", C.WATER_CLOSETS[0])
        self.wc_cl = float(kw.get("wc_cl", 18.0))
        self.lav = kw.get("lav", C.LAVATORIES[0])
        self.urinal = kw.get("urinal", None)
        self.door_leaf = float(kw.get("door_leaf", 36.0))
        # Hinge jamb to the adjoining side wall (finish faces)
        self.hinge_off = min(max(float(kw.get("hinge_off") or C.HINGE_RETURN), C.HINGE_OFF_MIN), C.HINGE_OFF_MAX)
        self.door_stands = kw.get("door_at") is not None
        if self.door_stands:                              # a door that stands in the wall: where it is
            self.hinge_off = float(kw["door_at"])
        lp = kw.get("lav_pos", "auto")
        self.lav_pos = {"back": "beside", "side": "right"}.get(lp, lp)     # beside | auto | a wall name
        self.door_pos = kw.get("door_pos", "auto")                         # auto | "<wall>_<lo|hi>"
        self.swing = kw.get("swing", "auto")                               # auto (in first) | in | out
        self.hand = kw.get("hand", "right")                                # WC seen from the door
        self.acc = set(kw.get("acc", ("mirror", "soap", "towel", "hook", "switch", "gfci", "sign")))
        self.acc_drop = set(kw.get("acc_drop", ()))       # left out (warning) instead of growing the room
        self.grab_vert = bool(kw.get("grab_vert", False))
        self.floor_drain = bool(kw.get("floor_drain", False))
        self.mirror_privacy = bool(kw.get("mirror_privacy", True))   # mirror must not face the door
        self.ceiling_h = float(kw.get("ceiling_h", 96.0))
        self.step = float(kw.get("step", 1.0))
        self.max_size = float(kw.get("max_size", 156.0))
        # Corridor outside the door. Rooms in a row share both side walls with their neighbours, so
        # their door can only be in a wall parallel to the row (front, or the wet wall itself).
        self.corridor = kw.get("corridor", "front")          # legacy: "front" | "front_side"
        self.row = bool(kw.get("row", False))
        cw = kw.get("corridor_w", C.CORRIDOR_WIDTH)
        self.corridor_w = float(cw) if cw else None          # None: not known
        dws = kw.get("door_walls")
        if dws is None:
            if "corridor" in kw:                             # legacy callers: front (+ side)
                dws = ("front", "right") if (self.corridor == "front_side" and not self.row) else ("front",)
            else:
                dws = ("front", "back") if self.row else DOOR_WALLS
        if self.row:
            dws = tuple(w for w in dws if w in ("front", "back")) or ("front",)
        self.door_walls = tuple(dws)
        # Items fixed where they stand in the model (edit: your own family or a position you chose, kept
        # because it passes the rules): key -> dict(wall, along, w, d, z0, z1)
        self.pins = dict(kw.get("pins") or {})
        # Other things standing in the room (edit): ((name, (u0, v0, u1, v1, z0, z1), element id)...)
        self.obstacles = tuple(kw.get("obstacles") or ())
        # Templates the user's placement steps allow: {(lav wall, door position, urinal wall)} or None (all)
        only = kw.get("only")
        self.only = frozenset(only) if only is not None else None
        # The way to the sewer as the room is seen from the corridor: (x to the right, y into the room), or None. The
        # WC's wall is put toward it where that passes (rank). sewer_hands: step_templates(), the hands each may have.
        sw = kw.get("sewer")
        self.sewer = (round(sw[0], 3), round(sw[1], 3)) if sw else None
        self.sewer_hands = kw.get("sewer_hands")


class Layout(object):
    def __init__(self, cfg, W, D, lav_pos, door_pos, swing, urinal_pos=None):
        self.cfg = cfg
        self.W = float(W)
        self.D = float(D)
        self.lav_pos = lav_pos
        self.door_pos = door_pos
        self.swing = swing
        self.urinal_pos = urinal_pos
        self.items = []
        self.clearances = []
        self.checks = []
        self.door = None
        self.turning = None
        self.exhaust = None         # (cfm intermittent, cfm continuous)
        self.supply = None          # supply grille cfm or None
        self.ref_planes = []        # (name, axis 'u'|'v', value)
        self._walls = dict((w, []) for w in WALLS)
        self.failed_place = []
        self.insts = []             # sprite instances of the placed wall items (rules / fits)
        self.blockers = []          # those that can keep another item out: fixtures and items with zones
        self.trial = False          # size search: only what the checks read is made (see feasible)

    # -- descriptors -------------------------------------------------------
    @property
    def area_sf(self):
        return self.W * self.D / 144.0

    @property
    def passed(self):
        return all(c.ok or c.severity == "warn" for c in self.checks)

    @property
    def failures(self):
        return [c for c in self.checks if not c.ok and c.severity == "fail"]

    @property
    def warnings(self):
        return [c for c in self.checks if not c.ok and c.severity == "warn"]

    @property
    def door_wall(self):
        return parse_door(self.door_pos)[0]

    @property
    def tpl(self):
        return (self.lav_pos, self.door_pos, self.swing, self.urinal_pos)

    def rel(self, wall):
        """A wall named as the user sees it from the door."""
        dw = self.door_wall
        if wall == dw:
            return u"on the door wall"
        if wall == OPPOSITE[dw]:
            return u"facing the door"
        return u"on the side wall"

    def orientation(self):
        return {"front": u"WC faces the door", "back": u"WC on the door wall",
                "right": u"WC side-on, far corner", "left": u"WC side-on, by the door wall"}[self.door_wall]

    def describe(self):
        lav = self.item("lav")
        bits = [self.orientation()]
        if lav is not None:
            bits.append(u"lavatory on the WC's wall" if lav.wall == "back" else u"lavatory " + self.rel(lav.wall))
        ur = self.item("urinal")
        if ur is not None:
            bits.append(u"urinal on the WC's wall" if ur.wall == "back" else u"urinal " + self.rel(ur.wall))
        bits.append(u"door swings in" if self.swing == "in" else u"door swings out")
        return u"{0} x {1} clear ({2:.1f} sf): {3}".format(
            C.fmt_ft_in(self.W), C.fmt_ft_in(self.D), self.area_sf, u", ".join(bits))

    def short(self):
        """Choices only (for the alternatives list)."""
        return self.describe().split(u": ", 1)[1]

    def item(self, key):
        for it in self.items:
            if it.key == key:
                return it
        return None

    def clearance(self, key):
        for c in self.clearances:
            if c.key == key:
                return c
        return None

    # -- wall slot allocation ------------------------------------------------
    def _occupy(self, wall, a0, a1, z0, z1, key):
        self._walls[wall].append((a0, a1, z0, z1, key))

    def _free(self, wall, a0, a1, z0, z1, skip=None):
        """skip(key): what is not in the way (the item's own place, or places held that may give way)."""
        L = wall_length(wall, self.W, self.D)
        if a0 < CORNER_GAP - 0.01 or a1 > L - CORNER_GAP + 0.01:
            return False
        for (o0, o1, oz0, oz1, _k) in self._walls[wall]:
            if skip is not None and skip(_k):
                continue
            if a0 < o1 + WALL_GAP - 0.01 and o0 < a1 + WALL_GAP - 0.01 and z0 < oz1 and oz0 < z1:
                return False
        return True

    def allocate(self, wall, target, width, z0, z1, amin=None, amax=None, accept=None):
        """Nearest free centre to `target` on `wall` (that `accept(along)` takes), or None."""
        L = wall_length(wall, self.W, self.D)
        lo = CORNER_GAP + width / 2.0
        hi = L - CORNER_GAP - width / 2.0
        if amin is not None:
            lo = max(lo, amin)
        if amax is not None:
            hi = min(hi, amax)
        if hi < lo - 0.01:
            return None
        cands = [min(max(target, lo), hi), lo, hi]
        for (o0, o1, oz0, oz1, _k) in self._walls[wall]:
            cands.append(o0 - WALL_GAP - width / 2.0)
            cands.append(o1 + WALL_GAP + width / 2.0)
        cands = [c for c in cands if lo - 0.01 <= c <= hi + 0.01]
        cands.sort(key=lambda c: abs(c - target))
        for c in cands:
            if self._free(wall, c - width / 2.0, c + width / 2.0, z0, z1) and (accept is None or accept(c)):
                return c
        return None

    def add_wall_item(self, spec, wall, along, z0=None, z1=None, proj=None, width=None, key=None,
                      register=True, **extra):
        width = spec.width if width is None else width
        proj = getattr(spec, "proj", 0.0) if proj is None else proj
        z0 = getattr(spec, "z0", 0.0) if z0 is None else z0
        z1 = getattr(spec, "z1", 0.0) if z1 is None else z1
        it = Item(key or spec.Key, spec.Label, spec.family, wall=wall, along=along, width=width,
                  proj=proj, z0=z0, z1=z1, plane="wall", **extra)
        self.items.append(it)
        if register:
            self._occupy(wall, along - width / 2.0, along + width / 2.0, z0, z1, it.key)
        spr = SP.sprite(it.key, self.cfg)
        if spr is not None:
            inst = SP.Inst(spr, wall, along, self.W, self.D, w=width, d=proj, z0=z0, z1=z1)
            self.insts.append(inst)
            if spr.zones or spr.kind == SP.FIXTURE:
                self.blockers.append(inst)
        if self.trial:
            return it
        it.u, it.v = wall_point(wall, along, 0.0, self.W, self.D)
        it.rect = wall_rect(wall, along, width, proj, self.W, self.D)
        if spr is not None:
            if getattr(spr, "d_open", None):
                it.rect_open = Rect(*inst.body_open)
            for z in spr.zones:
                r = inst.zones[z.name]
                self.clearances.append(Clearance(
                    ZONE_KEYS.get((it.key, z.name), it.key + "_" + z.name), u"{0} ({1})".format(z.label, z.ref),
                    rect=Rect(*r), wall=wall, along=along + (z.x0 + z.x1) / 2.0, offset=z.y0,
                    width=z.x1 - z.x0, depth=z.y1 - z.y0, owner=it.key))
        return it

    def fits(self, spr, wall, along, w=None, d=None):
        return self.why_not(spr, wall, along, w, d) is None

    def why_not(self, spr, wall, along, w=None, d=None):
        """None when sprite `spr` can stand at (wall, along), else the reason. Read from the sprites' own
        data: its body may not sit in another sprite's keep-clear zone (unless it lists that zone) nor - for
        a fixture or the open changing table - in a clear floor space; its own zones must lie in the room
        and keep other bodies out; fixtures keep out of the door's maneuvering space and swing and keep
        the IPC spacing."""
        W, D = self.W, self.D
        cand = SP.Inst(spr, wall, along, W, D, w=w, d=d)
        b = cand.body_open
        fixture = spr.kind == SP.FIXTURE or spr.key == "baby"
        for o in self.blockers:
            for z in o.spr.zones:
                r = o.zones[z.name]
                if z.kind == SP.KEEP_CLEAR and z.name not in spr.allowed_in and R.overlaps(b, r):
                    return u"in the {0} ({1})".format(z.label, z.ref)
                if z.kind == SP.FLOOR_SPACE and fixture and R.overlaps(b, r):
                    return u"in the {0} ({1})".format(z.label, z.ref)
            if fixture and o.spr.kind == SP.FIXTURE and R.overlaps(b, o.body_open):
                return u"on the {0}".format(o.key)
        for z in spr.zones:
            r = cand.zones[z.name]
            if not R.inside(r, W, D):
                return u"its {0} runs outside the room".format(z.label)
            for o in self.insts:
                if z.kind == SP.KEEP_CLEAR and z.name not in o.spr.allowed_in and R.overlaps(o.body_open, r):
                    return u"{0} stands in its {1}".format(o.key, z.label)
                if z.kind == SP.FLOOR_SPACE and (o.spr.kind == SP.FIXTURE or o.key == "baby") and                         R.overlaps(o.body_open, r):
                    return u"{0} stands in its {1}".format(o.key, z.label)
        if fixture and self.door is not None:
            d = self.door
            if R.overlaps(cand.body, d["man"]):        # folded changing table (see rules.Door)
                return u"in the door maneuvering clearance (ADA 404.2.4)"
            if R.swing_hits(d, cand.body):
                return u"in the door swing (ADA 603.2.3)"
        if spr.kind == SP.FIXTURE:
            for o in self.insts:
                if o.spr.kind == SP.FIXTURE and not o.other and o.wall == wall and abs(o.along - along) < C.FIXTURE_CC_MIN - 0.01:
                    return u"closer than 30\" to the {0} (IPC 405.3.1)".format(o.key)
        return None

    def gave_up(self):
        """True when an item found no place and may not simply be left out."""
        return any(k not in self.cfg.acc_drop for k in self.failed_place)

    def place_acc(self, key, walls_targets, z_override=None, last=()):
        """Put an accessory on the first wall with a free slot near its target that `fits` takes.
        walls_targets: [(wall, target, amin, amax)]. last: more of them, away from what it serves: better there than
        left out, or than a room that fails because of it."""
        spec = C.ACC[key]
        it = place_pinned(self, key, spec)
        if it is not None:
            return it
        near = home(self, key)
        spr = SP.sprite(key, self.cfg)
        z0 = spec.z0 if z_override is None else z_override[0]
        z1 = spec.z1 if z_override is None else z_override[1]
        if self.cfg.pins and not is_loose(self.cfg, key):       # something is being moved: the rest stays by what it serves
            last = ()
        for n, wt in enumerate(list(walls_targets) + list(last)):
            if n == len(walls_targets):
                near = None
            wall, target = wt[0], wt[1]
            amin = wt[2] if len(wt) > 2 else None
            amax = wt[3] if len(wt) > 3 else None
            a = self.allocate(wall, target, spec.width, z0, z1, amin, amax,
                              accept=lambda c, w=wall: at_home(near, w, c) and self.fits(spr, w, c) and
                              _clear_of_baby(self, key, w, c, spec.width) and
                              clear_of_floor(self, spr, w, c, spec.width, spec.proj, z0, z1))
            if a is not None:
                return self.add_wall_item(spec, wall, a, z0, z1)
        self.failed_place.append(key)
        return None


class _Size(object):
    """A product spec with the size it really has in the room (a pinned item may be your own family)."""

    def __init__(self, spec, it):
        self._spec = spec
        self.width, self.depth = it.width, it.proj

    def __getattr__(self, k):
        return getattr(self._spec, k)


ZONE_KEYS = {("wc", "wc_clear"): "wc_clear", ("lav", "cfs"): "lav_cfs", ("urinal", "cfs"): "urinal_cfs",
             ("baby", "cfs"): "baby_cfs"}


# ---------------------------------------------------------------------------
# Template construction
# ---------------------------------------------------------------------------
def _band(wall, a0, a1, depth, W, D):
    """Rect along `wall` from a0 to a1, `depth` into the room."""
    return wall_rect(wall, (a0 + a1) / 2.0, a1 - a0, depth, W, D)


def door_dict(wall, a0, a1, hinge_hi, swing, W, D, leaf=None, end=None):
    """Door on `wall` spanning a0..a1 (finish-face opening, along the wall), hinge at a1 when hinge_hi,
    swinging in or out: opening, hinge, swing quadrant and maneuvering rect. Used for the planned door and
    for a door read from the model."""
    leaf = (a1 - a0) if leaf is None else leaf
    if hinge_hi:
        hinge_a, latch_a, latch_dir = a1, a0, -1.0
    else:
        hinge_a, latch_a, latch_dir = a0, a1, 1.0
    if swing == "in":
        m_depth, m_latch = C.PULL_DEPTH, C.PULL_LATCH
    else:
        m_depth, m_latch = C.PUSH_DEPTH, C.PUSH_LATCH
    ma0 = a0 - (m_latch if latch_dir < 0 else 0.0)
    ma1 = a1 + (m_latch if latch_dir > 0 else 0.0)
    nu, nv = wall_normal(wall)
    return {
        "wall": wall, "end": end or ("hi" if hinge_hi else "lo"), "a0": a0, "a1": a1, "center": (a0 + a1) / 2.0,
        "leaf": leaf, "hinge_a": hinge_a, "latch_a": latch_a, "latch_dir": latch_dir,
        "hinge": wall_point(wall, hinge_a, 0.0, W, D),
        "quad": (latch_dir, nv) if wall in ("front", "back") else (nu, latch_dir),
        "man": _band(wall, ma0, ma1, m_depth, W, D), "swing": swing,
        "clear": leaf - C.DOOR_STOP_ALLOWANCE,
    }


def _door_geometry(lay):
    """Door opening interval, hinge point, swing quadrant and maneuvering rect, on any wall.

    door_pos '<wall>_<lo|hi>': the door sits at the low / high end of the wall, hinge toward that corner
    (latch side open to the room)."""
    cfg = lay.cfg
    W, D, leaf = lay.W, lay.D, cfg.door_leaf
    wall, end = parse_door(lay.door_pos)
    L_ = wall_length(wall, W, D)
    if end == "hi":
        a1 = L_ - cfg.hinge_off
        a0 = a1 - leaf
    else:
        a0 = cfg.hinge_off
        a1 = a0 + leaf
    return door_dict(wall, a0, a1, end == "hi", lay.swing, W, D, leaf, end)


def door_outside(lay, off):
    """(u, v) of the door centre `off` outside the finish face, and the unit vector into the room."""
    d = lay.door
    u, v = wall_point(d["wall"], d["center"], -off, lay.W, lay.D)
    return u, v, wall_normal(d["wall"])


def hinge_wall(d):
    """The side wall next to the door's hinge jamb."""
    if d["wall"] in ("front", "back"):
        return "right" if d["end"] == "hi" else "left"
    return "front" if d["end"] == "hi" else "back"


def _behind_door(lay):
    """(wall, target) for a folded baby station behind the open in-swing leaf, or None when the hinge offset
    leaves no room for it. Folded it is outside the door's maneuvering clearance (ADA 404.2.4); it is
    opened with the door closed."""
    d, off = lay.door, lay.cfg.hinge_off
    if d["swing"] != "in" or off < C.ACC["baby"].proj + C.LEAF_HANDLE_GAP - 0.01:
        return None
    wall = hinge_wall(d)
    mid = d["leaf"] / 2.0
    return wall, (wall_length(wall, lay.W, lay.D) - mid if d["wall"] in ("front", "right") else mid)


def _reserve_open_leaf(lay, d):
    """An in-swing leaf opens against the wall at its hinge corner: keep that strip clear (only a folded
    baby station may go there, see _behind_door). With a deep offset it is ordinary wall."""
    if lay.cfg.hinge_off >= C.LEAF_ALCOVE:
        return
    W, D = lay.W, lay.D
    span = C.HINGE_RETURN + d["leaf"] + 2.0
    adj = hinge_wall(d)
    L_ = wall_length(adj, W, D)
    if d["wall"] in ("front", "right"):
        lay._occupy(adj, L_ - span, L_, 0.0, 999.0, "door_leaf")
    else:
        lay._occupy(adj, 0.0, span, 0.0, 999.0, "door_leaf")


def pin_along(pin, W, D):
    """Where a pin puts its item along its wall."""
    if pin.get("from_hi"):                 # measured from the wall's far end: holds when the room is resized
        return wall_length(pin["wall"], W, D) - pin["along"]
    return pin["along"]


def is_loose(cfg, key):
    """Let go so that something else could move: placed as if nothing had held it."""
    return bool(cfg.pins.get(key, {}).get("loose"))


def place_pinned(lay, key, spec, **extra):
    """Put `key` where the model or the user has it (cfg.pins), with its real size. A soft pin gives way: nearest to
    its place along that wall (near what it serves); a loose one is placed anew, round the rest. Returns the Item, or None: no pin, or no room on that wall."""
    pin = lay.cfg.pins.get(key)
    if pin is None or pin.get("loose"):
        return None
    along = pin_along(pin, lay.W, lay.D)
    if pin.get("soft"):
        along = soft_spot(lay, key, spec, pin, along)
        if along is None:
            return None
        extra.pop("pinned", None)
    return lay.add_wall_item(spec, pin["wall"], along, pin.get("z0"), pin.get("z1"), proj=pin.get("d"),
                             width=pin.get("w"), key=key, pinned=not pin.get("soft"), **extra)


FLOOR = ("lav", "urinal", "baby")         # take floor: these are placed first, what hangs on the walls gives way
_CORNERS = {("back", 0): ("left", 0), ("back", 1): ("right", 0), ("front", 0): ("left", 1), ("front", 1): ("right", 1),
            ("right", 0): ("back", 1), ("right", 1): ("front", 1), ("left", 0): ("back", 0), ("left", 1): ("front", 0)}


def _reach(lay, it, reach):
    """Along the wall of item `it` up to `reach` past its sides, and on round a corner that is nearer than that."""
    L_, half = wall_length(it.wall, lay.W, lay.D), it.width / 2.0
    out = [(it.wall, it.along - half - reach, it.along + half + reach)]
    for end, gap in ((0, it.along - half), (1, L_ - it.along - half)):
        if gap <= reach:
            w, e = _CORNERS[(it.wall, end)]
            far = reach - gap + it.proj
            Lw = wall_length(w, lay.W, lay.D)
            out.append((w, 0.0, far) if e == 0 else (w, Lw - far, Lw))
    return out


def home(lay, key):
    """Where an accessory has to stay to serve what it belongs to: [(wall, from, to)] for its centre; None: anywhere."""
    if key in ("soap", "gfci", "mirror"):
        lav = lay.item("lav")
        if lav is None:
            return None
        if key == "mirror":                     # over it
            return [(lav.wall, lav.along - lav.width / 2.0, lav.along + lav.width / 2.0)]
        return _reach(lay, lav, C.SOAP_REACH if key == "soap" else C.GFCI_REACH)
    if key == "switch":
        d, w = lay.door, C.ACC["switch"].width / 2.0
        a, b = [d["latch_a"] + d["latch_dir"] * (x + w) for x in (C.SWITCH_LATCH_OFFSET, C.SWITCH_LATCH_MAX)]
        return [(d["wall"], min(a, b), max(a, b))]
    if key == "emergency":                      # over the door, or beside it
        d, w = lay.door, C.ACC["emergency"].width
        return [(d["wall"], d["a0"] - w, d["a1"] + w)]
    if key == "napkin":                         # reached from the WC, by the toilet paper
        return [("left", 12.0, lay.cfg.wc.depth + C.WC_REACH)]
    if key == "seat_cover":
        return [("back", lay.cfg.wc_cl - C.WC_REACH, lay.cfg.wc_cl + C.WC_REACH)]
    return None


def at_home(near, wall, along):
    return near is None or any(w == wall and a - 0.01 <= along <= b + 0.01 for w, a, b in near)


def _clear_of_baby(lay, key, wall, along, width):
    """The hand dryer keeps its distance from a changing table that is there already."""
    b = lay.item("baby") if key == "dryer" else None
    return b is None or b.wall != wall or abs(along - b.along) >= (width + b.width) / 2.0 + C.BABY_DRYER_GAP - 0.01


def clear_of_floor(lay, spr, wall, along, w, d, z0, z1):
    """An accessory keeps off the clear floor spaces and the door's maneuvering clearance unless it may overhang them
    (27" up, 4" deep at most, or over the head), and off the grab bars (1-1/2" below, 12" above): the rules'
    ZoneObstruction and GrabBars, asked before it is placed."""
    for k in ("grab_side", "grab_rear"):
        g = lay.item(k)
        if g is not None and g.wall == wall and abs(g.along - along) < (g.width + w) / 2.0 and not (
                z1 <= g.z0 - C.GRAB_BELOW_CLEAR + 0.01 or z0 >= g.z1 + C.GRAB_ABOVE_CLEAR - 0.01):
            return False
    if z0 >= C.HEADROOM - 0.01 or (z0 >= C.KNEE_MIN - 0.01 and d <= C.PROTRUSION_MAX + 0.01):
        return True
    b = SP.Inst(spr, wall, along, lay.W, lay.D, w=w, d=d).body
    if lay.door is not None and R.overlaps(b, lay.door["man"]):
        return False
    return not any(z.kind == SP.FLOOR_SPACE and o.key != "baby" and R.overlaps(b, o.zones[z.name])
                   for o in lay.blockers for z in o.spr.zones)


def stands(lay, key, spr, wall, along, w, d, z0, z1, skip=None, near=None):
    """Can `key` stand there: free wall, its own clearances and the others', near what it serves."""
    if not at_home(near, wall, along):
        return False
    side = w / 2.0
    if key in ("lav", "urinal"):
        L_ = wall_length(wall, lay.W, lay.D)
        if not C.FIXTURE_SIDE_MIN - 0.01 <= along <= L_ - C.FIXTURE_SIDE_MIN + 0.01:
            return False
    elif key == "baby":
        dry = lay.item("dryer")
        side += C.BABY_DRYER_GAP if dry is not None and dry.wall == wall else C.BABY_SIDE_GAP
        z0, z1 = 0.0, C.BABY_ZONE_TOP
    elif not clear_of_floor(lay, spr, wall, along, w, d if d is not None else spr.d, z0, z1):
        return False
    return lay._free(wall, along - side, along + side, z0, z1, skip) and lay.fits(spr, wall, along, w, d) and \
        _clear_of_baby(lay, key, wall, along, w)


def soft_spot(lay, key, spec, pin, want):
    """The place nearest `want` on the pin's wall: clear of what others hold, else clear of what cannot give way."""
    spr = SP.sprite(key, lay.cfg)
    w, d = pin.get("w") or spec.width, pin.get("d")
    z0 = spr.z0 if pin.get("z0") is None else pin["z0"]
    z1 = spr.z1 if pin.get("z1") is None else pin["z1"]
    near, wall = home(lay, key), pin["wall"]
    own = "hold:" + key
    n = int(wall_length(wall, lay.W, lay.D)) + 1
    for skip in (lambda k: k == own, lambda k: k.startswith("hold:")):
        for i in range(n):
            for a in ((want,) if i == 0 else (want - i, want + i)):
                if stands(lay, key, spr, wall, a, w, d, z0, z1, skip, near):
                    return a
    return None


def _hold_pins(lay, fixtures):
    """Keep the wall free where pinned items go, so that what is placed before them leaves it. fixtures: what takes
    floor, the lavatory and the changing station (before the fixtures go in); else the accessories that hang on the walls (after them: an outlet, the switch or a
    dispenser never stops a lavatory or a urinal, it goes round them). A soft one that is in the way of a hard one holds nothing."""
    hard, soft = [], []
    for key in sorted(lay.cfg.pins):
        pin = lay.cfg.pins[key]
        if pin.get("loose") or (key in FLOOR) != fixtures:       # lavatory, urinal, changing station: floor
            continue
        if key == "lav" and not pin.get("soft"):
            hard.append((pin["wall"], pin_along(pin, lay.W, lay.D) - (pin.get("w") or lay.cfg.lav.width) / 2.0,
                         pin_along(pin, lay.W, lay.D) + (pin.get("w") or lay.cfg.lav.width) / 2.0, 0.0, lay.cfg.lav.rim, key))
        if key not in lay.cfg.acc:
            continue
        a, w = pin_along(pin, lay.W, lay.D), (pin.get("w") or C.ACC[key].width) / 2.0
        z0 = C.ACC[key].z0 if pin.get("z0") is None else pin["z0"]
        z1 = C.ACC[key].z1 if pin.get("z1") is None else pin["z1"]
        (soft if pin.get("soft") else hard).append((pin["wall"], a - w, a + w, z0, z1, key))
    for wall, a0, a1, z0, z1, key in hard:
        lay._occupy(wall, a0, a1, z0, z1, "pin:" + key)
    for wall, a0, a1, z0, z1, key in soft:
        if lay._free(wall, a0, a1, z0, z1):
            lay._occupy(wall, a0, a1, z0, z1, "hold:" + key)


def fixture_spot(lay, key, wall):
    """Scan placement: the first position along `wall` (from its low end) where the sprite fits (see
    Layout.fits) and is 15" min from its centre to the wall ends (IPC 405.3.1). None if none."""
    spr = SP.sprite(key, lay.cfg)
    L_ = wall_length(wall, lay.W, lay.D)
    lo = max(C.FIXTURE_SIDE_MIN, spr.w / 2.0 + CORNER_GAP)
    a = lo
    while a <= L_ - lo + 1e-6:
        if lay._free(wall, a - spr.w / 2.0, a + spr.w / 2.0, spr.z0, spr.z1) and lay.fits(spr, wall, a):
            return a
        a += 1.0
    return None


SCAN_STEP = 4             # inches: coarse pass of the centred fixture scan


def fixture_spot_centred(lay, key, wall):
    """Centred placement: the middle of the longest run of wall where the sprite fits (between the
    clearance lines and walls / items already placed), so the wall either side stays usable for the
    fixture's own accessories. None if it fits nowhere."""
    spr = SP.sprite(key, lay.cfg)
    L_ = wall_length(wall, lay.W, lay.D)
    lo = max(C.FIXTURE_SIDE_MIN, spr.w / 2.0 + CORNER_GAP)
    n = int(math.floor(L_ - 2.0 * lo + 1e-6))          # positions lo + k (1" grid), k = 0..n
    if n < 0:
        return None
    memo = {}

    def ok(k):
        if k not in memo:
            a = lo + k
            memo[k] = lay._free(wall, a - spr.w / 2.0, a + spr.w / 2.0, spr.z0, spr.z1) and lay.fits(spr, wall, a)
        return memo[k]

    # Coarse pass every SCAN_STEP inches; each run's ends are then found to the inch by halving between
    # the last coarse miss and the first coarse hit. A wall where the coarse pass finds nothing is scanned
    # inch by inch (a gap narrower than the step).
    ks = list(range(0, n + 1, SCAN_STEP))
    if ks[-1] != n:
        ks.append(n)
    hits = [ok(k) for k in ks]

    def edge(miss, hit):                    # first passing k from the miss side (miss and hit: k values)
        while abs(hit - miss) > 1:
            mid = (miss + hit) // 2
            if ok(mid):
                hit = mid
            else:
                miss = mid
        return hit

    runs = []
    i = 0
    while i < len(ks):
        if not hits[i]:
            i += 1
            continue
        j = i
        while j + 1 < len(ks) and hits[j + 1]:
            j += 1
        k0 = edge(ks[i - 1], ks[i]) if i > 0 else ks[i]
        k1 = edge(ks[j + 1], ks[j]) if j + 1 < len(ks) else ks[j]
        runs.append((k0, k1))
        i = j + 1
    if not runs:
        cur = None
        for k in range(n + 1):
            if ok(k):
                cur = (cur[0], k) if cur else (k, k)
            elif cur:
                runs.append(cur)
                cur = None
        if cur:
            runs.append(cur)
    if not runs:
        return None
    k0, k1 = max(runs, key=lambda r: r[1] - r[0])     # first of the longest
    return lo + k0 + (k1 - k0) // 2


def any_wall(lay, key, wall):
    """(wall, along) on the first of the other walls with a place for a fixture that gave way; (wall, None): none."""
    for w in ("back", "right", "front", "left"):
        a = fixture_spot(lay, key, w) if w != wall else None
        if a is not None:
            return w, a
    return wall, None


def _place_floor_drain(lay):
    """Floor drain in the least travelled spot: never in the door swing or maneuvering space, under or
    against a fixture, or on top of another item; away from the door path and out of the fixtures' clear
    floor spaces where it can be, then near the WC / urinal it serves. Grid search, 2" (coarser in very large rooms)."""
    W, D = lay.W, lay.D
    fd = C.FLOOR_DRAIN
    hw, hd = fd.width / 2.0, fd.depth / 2.0
    d = lay.door
    blocked = []
    for o in lay.insts:
        if o.spr.kind == SP.FIXTURE or o.key == "baby":
            b = o.body_open
            blocked.append((b[0] - 3.0, b[1] - 3.0, b[2] + 3.0, b[3] + 3.0))
    targets = []
    for k in ("urinal", "wc"):
        it = lay.item(k)
        if it is not None:
            targets.append(wall_point(it.wall, it.along, it.proj + 12.0, W, D))
    du, dv = wall_point(d["wall"], d["center"], 0.0, W, D) if d else (W / 2.0, D)
    clear = [c.rect.as_tuple() for c in lay.clearances if c.rect is not None]       # clear floor: where people stand
    best, best_s = None, None
    margin = 6.0 + hw
    step = 2.0 * max(1, int(math.sqrt(W * D) / 120.0))   # 2" up to ~10' x 10', coarser in big held rooms
    u = margin
    while u <= W - margin + 1e-6:
        v = margin
        while v <= D - margin + 1e-6:
            near = min([math.hypot(u - tu, v - tv) for (tu, tv) in targets]) if targets else 0.0
            s = 0.5 * near - math.hypot(u - du, v - dv)
            if best_s is None or s < best_s:            # else not the best even if nothing is in the way
                r = (u - hw, v - hd, u + hw, v + hd)
                s += 36.0 * len([c for c in clear if R.overlaps(r, c)])
                if (best_s is None or s < best_s) and not any(R.overlaps(r, b) for b in blocked) and                         (d is None or not (R.overlaps(r, d["man"]) or R.swing_hits(d, r))):
                    best, best_s = (u, v), s
            v += step
        u += step
    if best is None:
        lay.failed_place.append("floor_drain")
        best = (W / 2.0, D / 2.0)
    lay.items.append(Item("floor_drain", fd.Label, fd.family, u=best[0], v=best[1], width=fd.width,
                          proj=fd.depth, plane="floor", fixture=True))


def build_layout(cfg, W, D, lav_pos, door_pos, swing, urinal_pos=None, extras=True, trial=False):
    """Place every object for one template at one size. Never raises for misfit;
    problems are recorded as failed checks.

    Order (the design sequence): door in the corridor wall, WC in its corner with grab bars and toilet
    paper, the switch beside the door latch, the lavatory, the urinal, then the other accessories.

    trial (size search, see feasible): returns None as soon as the room is known to fail, and leaves out
    what no check reads."""
    lay = Layout(cfg, W, D, lav_pos, door_pos, swing, urinal_pos)
    lay.trial = trial
    wc, lav = cfg.wc, cfg.lav
    for o in obstacles_of(cfg, lay.W, lay.D):
        lay.insts.append(o)
        lay.blockers.append(o)
        a0, a1 = (o.body[0], o.body[2]) if o.wall in ("front", "back") else (o.body[1], o.body[3])
        if o.d < C.CFS_WIDTH:                  # against the wall: nothing else is mounted there
            lay._occupy(o.wall, a0, a1, o.z0, o.z1, o.key)

    # Door first: it reserves wall length on its wall.
    d = _door_geometry(lay)
    lay.door = d
    lay._occupy(d["wall"], d["a0"] - 2.0, d["a1"] + 2.0, -1.0, C.DOOR_HEAD, "door")
    if swing == "in":
        _reserve_open_leaf(lay, d)

    # Water closet + its clearance and grab bars (fixed by ADA 604)
    wc_it = lay.add_wall_item(wc, "back", cfg.wc_cl, 0.0, wc.seat + 15.0, proj=wc.depth, key="wc",
                              fixture=True, handle_open_side=True)
    wc_it.params = {"Seat Height": wc.seat}
    if trial and R.door_blocked(d, lay.insts[-1].body, lay.W, lay.D):
        return None

    gs = C.ACC["grab_side"]
    gtop = gs.top
    gz0 = gtop - gs.dia
    lay.add_wall_item(gs, "left", C.SIDE_BAR_START_MAX + gs.width / 2.0, gz0, gtop, key="grab_side",
                      params={"Length": gs.width})
    gr = C.ACC["grab_rear"]
    rear_c = cfg.wc_cl + (C.REAR_BAR_OPEN_SIDE - C.REAR_BAR_WALL_SIDE) / 2.0
    lay.add_wall_item(gr, "back", rear_c, gz0, gtop, key="grab_rear", params={"Length": gr.width})
    if cfg.grab_vert:
        gv = C.ACC["grab_vert"]
        if place_pinned(lay, "grab_vert", gv) is None:
            lay.add_wall_item(gv, "left", gv.from_rear, gv.z0, gv.z1, key="grab_vert")

    tp = C.ACC["tp"]
    tp_along = wc.depth + (C.TP_FRONT_MIN + C.TP_FRONT_MAX) / 2.0
    if place_pinned(lay, "tp", tp) is None:
        z0 = tp.z0
        if R.overlaps(SP.Inst(SP.sprite("tp", cfg), "left", tp_along, W, D).body, d["man"]) and not cfg.grab_vert:
            z0 = gtop + C.GRAB_ABOVE_CLEAR          # in the door's clearance it goes over the bar (outlet 48" max)
        lay.add_wall_item(tp, "left", tp_along, z0, z0 + tp.z1 - tp.z0, key="tp")
    # The fixtures come first, in their order - WC, lavatory, urinal - and everything else goes round them
    if cfg.pins:
        _hold_pins(lay, True)
        if cfg.urinal is not None and not cfg.pins.get("urinal", {"soft": 1}).get("soft"):
            place_pinned(lay, "urinal", cfg.urinal, fixture=True)           # the one just placed: the rest goes round it
        if "baby" in cfg.acc and not cfg.pins.get("baby", {"soft": 1}).get("soft"):
            place_pinned(lay, "baby", C.ACC["baby"])        # it takes floor too (moving.ORDER keeps the fixtures' order)

    # Lavatory (scan placement on its wall; its clear floor comes with the sprite)
    lav_it = place_pinned(lay, "lav", lav, fixture=True)
    if lav_it is None:
        lav_wall = lav_pos
        # Centred in the wall left free between the clearance lines - unless the urinal still has to go on
        # the same wall: then packed toward the WC to leave it the rest.
        share = cfg.urinal is not None and urinal_pos == lav_wall and lay.item("urinal") is None
        lav_along = (fixture_spot if share else fixture_spot_centred)(lay, "lav", lav_wall)
        if lav_along is None and "lav" in cfg.pins:          # it gave way to something moved: another wall
            lav_wall, lav_along = any_wall(lay, "lav", lav_pos)
        if lav_along is None:
            if trial:
                return None
            lay.failed_place.append("lav")
            lav_along = wall_length(lav_wall, W, D) / 2.0          # drawn where it would go; checks fail
        lav_it = lay.add_wall_item(lav, lav_wall, lav_along, 0.0, lav.rim, proj=lav.depth, key="lav", fixture=True)
    lav_wall, lav_along = lav_it.wall, lav_it.along
    lav = _Size(lav, lav_it)
    lav_it.params = {"Rim Height": lav.rim}

    # Urinal: where it fits on the chosen wall; its own clear floor may overlap the others.
    if cfg.urinal is not None and lay.item("urinal") is None and (
            place_pinned(lay, "urinal", cfg.urinal, fixture=True) is None) and urinal_pos:
        ur = cfg.urinal
        ua = fixture_spot_centred(lay, "urinal", urinal_pos)
        if ua is None and "urinal" in cfg.pins:
            urinal_pos, ua = any_wall(lay, "urinal", urinal_pos)
        if ua is None:
            if trial:
                return None
            lay.failed_place.append("urinal")
        else:
            ur_it = lay.add_wall_item(ur, urinal_pos, ua, 0.0, ur.flush_h + 6.0, proj=ur.depth, key="urinal",
                                      fixture=True)
            ur_it.params = {"Rim Height": ur.rim}

    if cfg.pins:                                    # accessories placed by hand hold their places, round the fixtures
        _hold_pins(lay, False)

    # Light switch: first claim on the wall beside the door latch (found in the dark, by the door), its
    # near edge a set distance from the latch edge of the opening, never farther than 18".
    latch_out = d["latch_a"] + d["latch_dir"] * 3.0
    if "switch" in cfg.acc:
        sw = C.ACC["switch"]
        ld = d["latch_dir"]
        near = d["latch_a"] + ld * (C.SWITCH_LATCH_OFFSET + sw.width / 2.0)
        far = d["latch_a"] + ld * (C.SWITCH_LATCH_MAX + sw.width / 2.0)
        end = 1 if ld > 0 else 0                            # no room there: on the next wall, by the latch's corner
        nw, ne = _CORNERS[(d["wall"], end)]
        lay.place_acc("switch", [(d["wall"], near, min(near, far), max(near, far))],
                      last=[(nw, 6.0 if ne == 0 else wall_length(nw, W, D) - 6.0), (d["wall"], near)])

    if "napkin" in cfg.acc:
        np = C.ACC["napkin"]
        beside = ("left", tp_along + tp.width / 2.0 + 1.0 + np.width / 2.0)
        # along the side wall, else behind the WC on its open side (under the rear bar), else on the next wall
        others = [("back", cfg.wc_cl + wc.width / 2.0 + 2.0 + np.width / 2.0), ("right", np.width), ("front", W / 2.0)]
        if lay.place_acc("napkin", [beside], last=others) is None and (not cfg.pins or is_loose(cfg, "napkin")):
            lay.failed_place.remove("napkin")
            lay.place_acc("napkin", [beside], z_override=(C.KNEE_MIN, C.KNEE_MIN + np.z1 - np.z0), last=others)
    if "seat_cover" in cfg.acc:
        lay.place_acc("seat_cover", [("back", cfg.wc_cl)], z_override=(gtop + C.GRAB_ABOVE_CLEAR, gtop + C.GRAB_ABOVE_CLEAR + 11.0))

    # The turning circle stands clear of the fixtures (and the baby station, checked again in feasible)
    if trial and not _turns(lay):
        return None

    # Lavatory wall accessories
    if "mirror" in cfg.acc and place_pinned(lay, "mirror", C.ACC["mirror"], over_lav=True) is None:
        m = C.ACC["mirror"]
        lay.add_wall_item(m, lav_wall, lav_along, key="mirror", over_lav=True)
    edge = lav_along + lav.width / 2.0
    other_wall = CLOCKWISE[lav_wall]
    # no room on the lavatory's wall: round the corner next to it
    corner = [(_CORNERS[(lav_wall, e)], g) for g, e in sorted(
        ((lav_along, 0), (wall_length(lav_wall, W, D) - lav_along, 1)))]
    round_it = [(w, 8.0 if e == 0 else wall_length(w, W, D) - 8.0) for (w, e), _g in corner]
    if "soap" in cfg.acc:
        s = C.ACC["soap"]
        mw = C.ACC["mirror"].width if "mirror" in cfg.acc else 0.0
        tgt = lav_along + max(mw / 2.0, lav.width / 2.0 - 6.0) + s.width / 2.0 + 1.0
        lay.place_acc("soap", [(lav_wall, tgt), (lav_wall, lav_along - (mw / 2.0 + s.width / 2.0 + 1.0))],
                      last=round_it)
    for k in ("towel", "dryer"):
        if k in cfg.acc:
            sp = C.ACC[k]
            lay.place_acc(k, [(lav_wall, edge + 6.0 + sp.width / 2.0, edge + 2.0 + sp.width / 2.0),
                              (lav_wall, lav_along - lav.width / 2.0 - 6.0 - sp.width / 2.0),
                              (other_wall, 12.0 + sp.width / 2.0),
                              ("front", W / 2.0), ("right", D / 2.0), ("left", D - 12.0)])
    if "gfci" in cfg.acc:
        lay.place_acc("gfci", [(lav_wall, edge + 3.0, None, edge + 30.0), (lav_wall, lav_along - lav.width / 2.0 - 3.0),
                               (other_wall, 18.0)], last=round_it)
    if trial and lay.gave_up():
        return None
    if "baby" in cfg.acc:
        _place_baby(lay, _behind_door(lay), [("front", W / 2.0), ("right", D / 2.0), ("left", D - 24.0), ("back", W - 24.0)])

        if trial and lay.gave_up():
            return None

    # Door-wall accessories: hook beyond the switch, exterior sign on the latch side
    if "hook" in cfg.acc:
        lay.place_acc("hook", [(d["wall"], latch_out + d["latch_dir"] * 12.0), ("front", W / 2.0), ("left", D - 12.0),
                               ("right", D / 2.0)])
    if "sign" in cfg.acc and not trial:
        sg = C.ACC["sign"]
        a = d["latch_a"] + d["latch_dir"] * (C.SIGN_LATCH_OFFSET + sg.width / 2.0)
        it = Item("sign", sg.Label, sg.family, wall=d["wall"], along=a, width=sg.width, proj=sg.proj,
                  z0=sg.z0, z1=sg.z1, plane="exterior")
        it.u, it.v = wall_point(d["wall"], a, 0.0, W, D)
        lay.items.append(it)

    # Emergency light: battery unit on the inside face of the door wall, over the door
    if "emergency" in cfg.acc:
        lay.place_acc("emergency", [(d["wall"], d["center"])], last=[("front", W / 2.0), ("right", D / 2.0),
                                                                     ("left", D / 2.0)])

    # Fire alarm visual strobe: high on a wall seen from the whole room (NFPA 72 18.5.5)
    if "strobe" in cfg.acc:
        lay.place_acc("strobe", [("right", D / 2.0), ("front", W / 2.0), ("left", D / 2.0), ("back", W / 2.0)])

    if trial:
        return None if lay.gave_up() else lay

    # Floor drain, exhaust fan, lights (ceiling)
    if cfg.floor_drain and extras:          # no check depends on it: quick optimizer passes skip it
        _place_floor_drain(lay)

    _add_ceiling_items(lay, extras)
    _add_ref_planes(lay)
    return lay


def _place_baby(lay, behind, targets):
    """Baby changing station with the wall above it kept clear (no dispensers / dryer over the table)
    and the hand dryer held 18" to the side. Behind the open door first, where the hinge offset leaves
    room (`behind`). Reserves the zone; the item keeps its real size."""
    b = C.ACC["baby"]
    if lay.item("baby") is not None or place_pinned(lay, "baby", b) is not None:
        return
    dry = lay.item("dryer")
    for wall, tgt in ([behind] if behind else []) + targets:
        gap = C.BABY_DRYER_GAP if (dry is not None and dry.wall == wall) else C.BABY_SIDE_GAP
        spr = SP.sprite("baby", lay.cfg)
        taken = lay._walls[wall]
        if behind and (wall, tgt) == behind:              # the strip behind the leaf is kept for this
            lay._walls[wall] = [o for o in taken if o[4] != "door_leaf"]
        a = lay.allocate(wall, tgt, b.width + 2.0 * gap, 0.0, C.BABY_ZONE_TOP,
                         accept=lambda c, w=wall: lay.fits(spr, w, c))
        lay._walls[wall] = taken
        if a is None:
            continue
        lay.add_wall_item(b, wall, a, register=False)
        lay._occupy(wall, a - b.width / 2.0 - gap, a + b.width / 2.0 + gap, 0.0, C.BABY_ZONE_TOP, "baby")
        return
    lay.failed_place.append("baby")


def mirror_faces_door(lay, margin=None):
    return R.mirror_faces_door(scene_of(lay), margin)


def _add_ceiling_items(lay, extras=True):
    """Lights + exhaust fan; with extras, the supply grille and ceiling sensor (no checks depend on them,
    so quick optimizer passes skip them)."""
    W, D, h = lay.W, lay.D, lay.cfg.ceiling_h
    n = P.light_count(lay.area_sf)
    if W >= D:
        pts = [((i + 0.5) * W / n, D / 2.0) for i in range(n)]
    else:
        pts = [(W / 2.0, (i + 0.5) * D / n) for i in range(n)]
    for i, (u, v) in enumerate(pts):
        lay.items.append(Item("light_%d" % (i + 1), u"Ceiling light", None, u=u, v=v, z0=h, z1=h,
                              plane="ceiling"))
    wcs = 1
    urs = 1 if lay.item("urinal") else 0
    cfm, cont = P.exhaust_cfm(wcs, urs)
    fu = min(lay.cfg.wc_cl + 18.0, W - 12.0)
    fv = min(lay.cfg.wc.depth + 6.0, D - 12.0)
    for (lu, lv) in pts:
        if abs(lu - fu) < 18.0 and abs(lv - fv) < 18.0:
            fv = min(fv + 24.0, D - 12.0)
    lay.items.append(Item("exhaust_fan", u"Exhaust fan {0} cfm".format(cfm), C.EXHAUST_FAN.family,
                          u=fu, v=fv, z0=h, z1=h, plane="ceiling", params={"Airflow": float(cfm)},
                          width=C.EXHAUST_FAN.width, proj=C.EXHAUST_FAN.length))
    lay.exhaust = (cfm, cont)
    lay.supply = None
    if extras and "supply" in lay.cfg.acc:
        _add_supply_grille(lay, pts, (fu, fv), cfm)
    if extras and "occ_ceiling" in lay.cfg.acc:
        _add_ceiling_sensor(lay)


def _add_ceiling_sensor(lay):
    """Ceiling occupancy sensor near the room centre, clear of the other ceiling devices."""
    W, D, h = lay.W, lay.D, lay.cfg.ceiling_h
    taken = [(it.u, it.v, max(it.width, it.proj, 24.0 if it.key.startswith("light") else 0.0) / 2.0)
             for it in lay.items if it.plane == "ceiling"]
    best, best_d = None, None
    u = 12.0
    while u <= W - 12.0 + 1e-6:
        v = 12.0
        while v <= D - 12.0 + 1e-6:
            if all(max(abs(u - tu), abs(v - tv)) >= r + 6.0 for (tu, tv, r) in taken):
                dd = math.hypot(u - W / 2.0, v - D / 2.0)
                if best_d is None or dd < best_d:
                    best, best_d = (u, v), dd
            v += 6.0
        u += 6.0
    if best is None:
        best = (W / 2.0, 12.0)
    oc = C.OCC_SENSOR_CEILING
    lay.items.append(Item("occ_ceiling", oc.Label, oc.family, u=best[0], v=best[1], z0=h, z1=h, plane="ceiling",
                          width=oc.width, proj=oc.length))


def _add_supply_grille(lay, light_pts, fan_pt, exhaust_cfm):
    """Supply grille near the door, as far from the exhaust as possible, clear of the lights."""
    W, D, h = lay.W, lay.D, lay.cfg.ceiling_h
    sg = C.SUPPLY_GRILLE
    half_w, half_l = sg.width / 2.0, sg.length / 2.0
    d = lay.door
    du, dv = wall_point(d["wall"], d["center"], 0.0, W, D)
    best, best_score = None, None
    u = half_w
    while u <= W - half_w + 1e-6:
        v = half_l
        while v <= D - half_l + 1e-6:
            clash = any(abs(u - lu) < (half_w + 12.0) and abs(v - lv) < (half_l + 12.0) for (lu, lv) in light_pts)
            clash = clash or (abs(u - fan_pt[0]) < half_w + 6.0 + 6.0 and abs(v - fan_pt[1]) < half_l + 6.0 + 6.0)
            if not clash:
                score = math.hypot(u - fan_pt[0], v - fan_pt[1]) - 0.5 * math.hypot(u - du, v - dv)
                if best_score is None or score > best_score:
                    best, best_score = (u, v), score
            v += 6.0
        u += 6.0
    if best is None:
        # too tight for a 24x24 lay-in next to the lights: use the corner farthest from the fan
        corners = [(half_w, half_l), (W - half_w, half_l), (half_w, D - half_l), (W - half_w, D - half_l)]
        best = max(corners, key=lambda p: math.hypot(p[0] - fan_pt[0], p[1] - fan_pt[1]))
    cfm = int(5 * round(exhaust_cfm * C.SUPPLY_RATIO / 5.0))
    lay.items.append(Item("supply_grille", u"Supply air grille {0} cfm".format(cfm), sg.family,
                          u=best[0], v=best[1], z0=h, z1=h, plane="ceiling", params={"Airflow": float(cfm)},
                          width=sg.width, proj=sg.length))
    lay.supply = cfm


def _add_ref_planes(lay):
    rp = lay.ref_planes
    W, D = lay.W, lay.D
    rp.append(("Finish Face - Wet Wall", "v", 0.0))
    rp.append(("Finish Face - Front", "v", D))
    rp.append(("Finish Face - WC Side", "u", 0.0))
    rp.append(("Finish Face - Opposite", "u", W))
    rp.append(("WC CL", "u", lay.cfg.wc_cl))
    rp.append(("WC Clearance Edge 60in", "u", C.WC_CLEAR_WIDTH))
    rp.append(("WC Clearance Edge 56in", "v", C.WC_CLEAR_DEPTH))
    for key, name in (("lav", "Lavatory CL"), ("urinal", "Urinal CL")):
        it = lay.item(key)
        if it is not None:
            rp.append((name, "u" if it.wall in ("back", "front") else "v", it.along))
    d = lay.door
    if d is not None:
        rp.append(("Door CL", "u" if d["wall"] in ("front", "back") else "v", d["center"]))
    if lay.turning is not None:
        rp.append(("Turning Space CL U", "u", lay.turning[0]))
        rp.append(("Turning Space CL V", "v", lay.turning[1]))


# ---------------------------------------------------------------------------
# Compliance checks
# ---------------------------------------------------------------------------
def obstacles_of(cfg, W, D):
    if not cfg.obstacles:
        return []
    return [o for o in (SP.obstacle(n, box, W, D, eid) for n, box, eid in cfg.obstacles) if o is not None]


def scene_of(lay):
    """The layout as a rules Scene: one sprite instance per placed item (ceiling devices and the floor
    drain carry no rules)."""
    insts = []
    for it in lay.items:
        if it.wall is None:
            continue
        spr = SP.sprite(it.key, lay.cfg)
        if spr is None:
            continue
        insts.append(SP.Inst(spr, it.wall, it.along, lay.W, lay.D, w=it.width, d=it.proj, z0=it.z0, z1=it.z1))
    sc = SP.Scene(lay.cfg, lay.W, lay.D, lay.door, insts + obstacles_of(lay.cfg, lay.W, lay.D))
    sc.placement_failures = list(lay.failed_place)
    return sc


def _turns(lay):
    return R.find_turning(SP.Scene(lay.cfg, lay.W, lay.D, lay.door, lay.insts), 3.0, False) is not None


def feasible(cfg, W, D, tpl, ignore=()):
    """True when the template works at this size: what the size search asks thousands of times. Same placement
    and rules as `evaluate`, stopped at the first failure (check texts in `ignore` don't count)."""
    lay = build_layout(cfg, W, D, *tpl, extras=False, trial=True)
    if lay is None:
        return False
    if not R.passes(SP.Scene(cfg, lay.W, lay.D, lay.door, lay.insts), ignore):
        return False
    return (lay.item("baby") is None and not cfg.obstacles) or _turns(lay)


def run_checks(lay, quick=False):
    """Check the layout with the rule set (rules.RULES) - the same rules that check a placed room."""
    sc = scene_of(lay)
    lay.checks.extend(R.check(sc, quick))
    lay.turning = sc.turning
    if lay.turning is not None:
        u, v, r = lay.turning
        lay.clearances.append(Clearance("turning", u'60" turning space (ADA 304.3.1)', circle=(u, v, r), owner="room"))
        _add_ref_planes_turning(lay)
    return lay


def _add_ref_planes_turning(lay):
    lay.ref_planes = [rp for rp in lay.ref_planes if not rp[0].startswith("Turning")]
    lay.ref_planes.append(("Turning Space CL U", "u", lay.turning[0]))
    lay.ref_planes.append(("Turning Space CL V", "v", lay.turning[1]))


# ---------------------------------------------------------------------------
# Optimizer
# ---------------------------------------------------------------------------
FIXTURE_WALLS = ("back", "right", "front", "left")


def door_positions(cfg):
    if cfg.door_pos != "auto":
        return (LEGACY_DOOR.get(cfg.door_pos, cfg.door_pos),)
    out = []
    for w in cfg.door_walls:
        for e in ("hi", "lo"):
            if (w, e) in (("back", "lo"), ("left", "lo")) and not (
                    cfg.door_stands and cfg.hinge_off > cfg.wc_cl + cfg.wc.width / 2.0):
                continue                    # on top of the WC / its grab bars; a door that stands may be well clear
            out.append(w + "_" + e)
    return tuple(out)


def corridor_blocks(cfg, swing):
    """Corridor checks that fail for this swing whatever the room (they depend on the corridor only)."""
    door = {"wall": cfg.door_walls[0], "swing": swing, "leaf": cfg.door_leaf}
    return [c for c in R.corridor_checks(cfg, door) if not c.ok and c.severity == "fail"]


def templates(cfg):
    """(lav wall, door position, swing, urinal wall) combinations to search."""
    if cfg.lav_pos == "beside":
        lavs = ("back",)
    elif cfg.lav_pos in FIXTURE_WALLS:
        lavs = (cfg.lav_pos,)
    else:
        lavs = FIXTURE_WALLS
    swings = ("in", "out") if cfg.swing == "auto" else (cfg.swing,)
    if cfg.swing == "auto":
        swings = tuple(sw for sw in swings if not corridor_blocks(cfg, sw)) or ("in",)   # neither: shown, failing
    urs = FIXTURE_WALLS if cfg.urinal is not None else (None,)
    out = []
    for s in swings:
        for d in door_positions(cfg):
            for l in lavs:
                for u in urs:
                    if allowed(cfg, (l, d, s, u)):
                        out.append((l, d, s, u))
    return out


def allowed(cfg, tpl):
    """Does the template keep to the user's placement steps (cfg.only)? Without a urinal only the
    lavatory and door are compared."""
    if cfg.only is None:
        return True
    l, d, _s, u = tpl
    if u is None:
        return any(o[0] == l and o[1] == d for o in cfg.only)
    return (l, d, u) in cfg.only


# ---------------------------------------------------------------------------
# Placement steps: the user's choices, as seen from the corridor
# ---------------------------------------------------------------------------
VIEW_WALLS = ("back", "left", "right", "door")      # back = the wall facing the door
WC_ORIENT = {"front": "facing", "back": "door", "left": "side", "right": "side"}
_VIEW_MAP = {}


def view_map(cfg, door_pos, hand):
    """({canonical wall: view wall}, door end 'left' | 'right') for a door position and hand. The
    mapping does not depend on the room size (see `view`), so it is read once off a probe room."""
    key = (door_pos, hand, cfg.door_leaf, cfg.wc_cl, cfg.wc.Key)
    if key in _VIEW_MAP:
        return _VIEW_MAP[key]
    lay = Layout(_relaxed(cfg, hinge_off=C.HINGE_RETURN), 120.0, 120.0, "back", door_pos, "in")
    lay.door = _door_geometry(lay)
    f, Wx, Dy = view(lay, hand)
    out = _view_walls(f, 120.0, 120.0, Wx, Dy)
    d = lay.door
    dx = f(*wall_point(d["wall"], d["center"], 0.0, 120.0, 120.0))[0]
    res = (out, "left" if dx < Wx / 2.0 else "right")
    _VIEW_MAP[key] = res
    return res


def step_templates(cfg, steps, hands=("right", "left")):
    """Templates (lav wall, door position, urinal wall) that keep to the placement steps, each with the
    hands that show it that way.

    steps: door   None | 'left' | 'right'            door at that end of the corridor wall
           wc     None | 'facing' | 'side' | 'door'  wall the WC is on, seen from the door
           wc_at  None | (view wall it backs onto, view wall beside it): that corner, that way round
           lav    None | 'beside' | a view wall      'beside' = on the WC's wall
           urinal None | a view wall
    Returns {(lav, door, urinal): [hand, ...]}."""
    out = {}
    lavs = FIXTURE_WALLS
    urs = FIXTURE_WALLS if cfg.urinal is not None else (None,)
    for d in door_positions(cfg):
        dw = parse_door(d)[0]
        if steps.get("wc") and WC_ORIENT[dw] != steps["wc"]:
            continue
        for h in hands:
            vm, end = view_map(cfg, d, h)
            if steps.get("door") and end != steps["door"]:
                continue
            if steps.get("wc_at") and (vm["back"], vm["left"]) != tuple(steps["wc_at"]):
                continue
            for l in lavs:
                lv = steps.get("lav")
                if lv == "beside" and l != "back":
                    continue
                if lv and lv != "beside" and vm[l] != lv:
                    continue
                for u in urs:
                    if u is not None and steps.get("urinal") and vm[u] != steps["urinal"]:
                        continue
                    out.setdefault((l, d, u), []).append(h)
    return out


def evaluate(cfg, W, D, tpl, quick=False):
    lay = build_layout(cfg, W, D, *tpl, extras=not quick)
    return run_checks(lay, quick)


def _lower_bounds(cfg, tpl):
    """Cheap minimum W and D for a template (WC clearance, turning circle, lavatory beside the WC)."""
    lav_pos, door_pos, swing, ur = tpl
    w = C.WC_CLEAR_WIDTH
    d = max(C.WC_CLEAR_DEPTH, C.TURNING_DIAMETER)
    w = max(w, C.TURNING_DIAMETER)
    if lav_pos == "back":
        w = max(w, C.WC_CLEAR_WIDTH + cfg.lav.width + CORNER_GAP)
    if ur == "back":
        w = max(w, C.WC_CLEAR_WIDTH + cfg.urinal.width + CORNER_GAP)
    return w, d


WSTEP = 4                 # widths tried every WSTEP x cfg.step, then each width within WSTEP of the best


def _template_best(cfg, tpl, bound=None):
    """Smallest passing layout for one template.

    Walks W up from its lower bound in WSTEP steps (then every width near the best); at each W only the
    depth that could still beat `bound` (the area to beat) is tried, then the shallowest passing depth is
    found by halving. Returns a full (checked) Layout or None."""
    step = cfg.step
    hi = cfg.max_size
    wlo, dlo = _lower_bounds(cfg, tpl)
    best = None

    # Corridor failures for this swing do not depend on the room: size the room on everything else and
    # keep them on the result (the dialog shows the violation).
    fixed = set(c.text for c in corridor_blocks(cfg, tpl[2]))

    def passes(lay):
        return not [c for c in lay.failures if c.text not in fixed]

    def ok(W, D):
        return feasible(cfg, W, D, tpl, fixed)

    def try_w(W, best):
        """Smallest passing depth at width W that beats `best`: the deepest allowed first (if that fails,
        nothing smaller is tried), then a binary search down to the shallowest that passes."""
        lim = bound if best is None else min(bound or 1e18, best[0] * best[1])
        Dt = hi if lim is None else min(hi, math.floor((lim / W - 1e-6) / step) * step)
        if Dt >= dlo - 1e-9 and ok(W, Dt):
            n = int(round((Dt - dlo) / step))               # depths dlo + k * step, k = 0..n
            lo_k, hi_k = -1, n                              # lo_k: known to fail (or below range), hi_k: passes
            while hi_k - lo_k > 1:
                mid = (lo_k + hi_k) // 2
                if ok(W, dlo + mid * step):
                    hi_k = mid
                else:
                    lo_k = mid
            Dt = dlo + hi_k * step
            if best is None or W * Dt < best[0] * best[1] - 1e-6:
                return (W, Dt)
        return best

    W = wlo
    wstep = WSTEP * step
    while W <= hi + 1e-9:
        lim = bound if best is None else min(bound or 1e18, best[0] * best[1])
        if lim is not None and W * dlo >= lim - 1e-6:
            break
        best = try_w(W, best)
        W += wstep
    if best is not None:
        b0 = best[0]
        for k in range(1, int(WSTEP)):
            for Wr in (b0 - k * step, b0 + k * step):
                if wlo - 1e-9 <= Wr <= hi:
                    best = try_w(Wr, best)
    if best is None:
        return None
    lay = evaluate(cfg, best[0], best[1], tpl)
    return lay if passes(lay) else None


_CACHE = {}

PARALLEL = True           # IronPython (Revit): search templates on several cores; CPython: one by one


def pmap(fn, items):
    """[fn(x) for x in items], in parallel under IronPython (no GIL: .NET Parallel.For), else in order."""
    items = list(items)
    if not PARALLEL or len(items) < 2 or sys.platform != "cli":
        return [fn(x) for x in items]
    try:
        import clr
        try:
            clr.AddReference("System.Threading.Tasks.Parallel")       # .NET 8 (Revit 2025+)
        except Exception:
            pass                                                      # .NET Framework: in mscorlib
        from System import Action, Environment
        from System.Threading.Tasks import Parallel, ParallelOptions
    except Exception:
        return [fn(x) for x in items]
    out = [None] * len(items)
    errs = []

    def body(i):
        try:
            out[i] = fn(items[i])
        except Exception:
            errs.append(sys.exc_info())

    opts = ParallelOptions()
    opts.MaxDegreeOfParallelism = max(1, min(8, Environment.ProcessorCount - 1))
    Parallel.For(0, len(items), opts, Action[int](body))
    if errs:
        raise errs[0][1]
    return out


def _cfg_key(cfg):
    return (C.REVISION[0], cfg.room_type, cfg.wc.Key, cfg.wc_cl, cfg.lav.Key, cfg.urinal.Key if cfg.urinal else None,
            cfg.door_leaf, cfg.hinge_off, cfg.door_stands, cfg.lav_pos, cfg.door_pos, cfg.swing, tuple(sorted(cfg.acc)), tuple(sorted(cfg.acc_drop)),
            cfg.grab_vert, cfg.floor_drain, cfg.ceiling_h, cfg.step, cfg.max_size, cfg.mirror_privacy,
            cfg.door_walls, cfg.row, cfg.corridor_w, cfg.only, cfg.obstacles, cfg.sewer,
            tuple(sorted((k, tuple(v)) for k, v in (cfg.sewer_hands or {}).items())) if cfg.sewer else None,
            tuple(sorted((k, tuple(sorted(v.items()))) for k, v in cfg.pins.items())))


URINAL_STAGE_KEEP = 12  # fewer missed the smallest room with a baby changing station


def _without_urinal(cfg):
    c = copy.copy(cfg)
    c.urinal = None
    return c


ALT_MARGIN = 1.35      # alternatives up to 35 % larger than the best are worth showing


def _along_walls(wall, along, W, D):
    """A place on a wall as a distance round the room's walls, from the WC's side corner."""
    return {"back": along, "right": W + along, "front": 2.0 * W + D - along, "left": 2.0 * (W + D) - along}[wall]


def wet_gap(lay, key):
    """Inches of wall between the WC and a fixture, edge to edge, the shorter way round the room: None without it."""
    wc, it = lay.item("wc"), lay.item(key)
    if wc is None or it is None or it.wall is None:
        return None
    round_ = 2.0 * (lay.W + lay.D)
    d = abs(_along_walls(it.wall, it.along, lay.W, lay.D) - _along_walls(wc.wall, wc.along, lay.W, lay.D))
    return max(0.0, min(d, round_ - d) - (it.width + wc.width) / 2.0)


def wet_spread(lay):
    """How far the lavatory and the urinal are from the WC along the walls: 0 for one near it (C.WET_TOGETHER), on the
    same wall or round the corner alike, 1 for one farther, 2 for one far off (C.WET_FAR). The WC stays put."""
    n = 0
    for k in ("lav", "urinal"):
        g = wet_gap(lay, k)
        if g is not None:
            n += 0 if g <= C.WET_TOGETHER else (1 if g <= C.WET_FAR else 2)
    return n


def sewer_side(cfg, lay, hand):
    """Where the WC's wall (the drain runs along it) stands for the sewer, the room shown with `hand`: 0 on the
    sewer's side, 1 square to it, 2 across the room from it."""
    if not cfg.sewer:
        return 0
    f = view(lay, hand)[0]
    (ox, oy), (x, y) = f(0.0, 0.0), f(0.0, 1.0)             # from the WC's wall into the room
    toward = (ox - x) * cfg.sewer[0] + (oy - y) * cfg.sewer[1]
    return 0 if toward > 0.5 else (1 if toward > -0.5 else 2)


def hands_of(cfg, tpl):
    """The hands a template may be shown with."""
    al = cfg.sewer_hands
    if al is None:
        return (cfg.hand,)
    return al.get((tpl[0], tpl[1], tpl[3])) or al.get((tpl[0], tpl[1], None)) or ("right", "left")


def sewer_hand(cfg, lay, hands, pref):
    """The hand (of `hands`) that puts the WC's wall nearest the sewer; `pref` when it does as well."""
    if not cfg.sewer or not hands:
        return pref
    return min(hands, key=lambda h: (sewer_side(cfg, lay, h), h != pref))


SAME_AREA = 1.05         # layouts this close to the smallest count as the same size


def least_area(lays):
    """The area the others are measured against: the smallest that passes with the door that is preferred."""
    ok = [l for l in lays if l.passed] or lays
    return min(l.W * l.D for l in ([l for l in ok if l.swing == "in"] or ok)) if ok else None


def rank(cfg, lay, least=None):
    """Sort key: passing first; then the in-swing door (preferred whenever it complies, ADA 603.2.3); then the wet
    fixtures near each other (short pipe runs); then a baby station behind the open door (out of the way, folded flat);
    then the WC's wall toward the sewer, when its direction is set; then the smallest area, fewest warnings, squarest
    room.
    least: no room is given, and the smallest area (sq in) there is: the area counts first, and the rest only chooses
    among the layouts within SAME_AREA of it."""
    swing_pref = 0 if (cfg.swing != "auto" or lay.swing == "in") else 1
    sewer = min(sewer_side(cfg, lay, h) for h in hands_of(cfg, lay.tpl)) if cfg.sewer else 0
    over = 0.0
    if least is not None and lay.W * lay.D > least * SAME_AREA + 1e-6:
        over = round(lay.W * lay.D, 3)
    return (0 if lay.passed else 1, swing_pref, over, wet_spread(lay), baby_aside(lay), sewer, round(lay.W * lay.D, 3),
            len(lay.warnings), abs(lay.W - lay.D))


def baby_aside(lay):
    """0 when there is no baby station or it folds behind the open door, else 1."""
    if "baby" not in lay.cfg.acc:
        return 0
    b = lay.item("baby")
    return 0 if b is not None and b.rect is not None and R.behind_leaf_gap(lay.door, b.rect) is not None else 1


def optimize(cfg, use_cache=True, bound=None):
    """Best layout across the allowed templates, and the best of every template that came within
    ALT_MARGIN of it. Returns (best, per_template).

    bound: nothing larger than this area (sq in) is wanted."""
    key = _cfg_key(cfg) + (bound,)
    if use_cache and key in _CACHE:
        best_key, per_keys = _CACHE[key]
        best = evaluate(cfg, *best_key) if best_key else None
        return best, [evaluate(cfg, *k) for k in per_keys]
    tpls = templates(cfg)
    if cfg.urinal is not None and cfg.lav_pos not in FIXTURE_WALLS and cfg.door_pos == "auto":
        # Stage 1: arrangements without the urinal; stage 2: the urinal on every wall of the best few
        # (the urinal goes where it costs the least area).
        _b, base_per = optimize(_without_urinal(cfg), use_cache=use_cache, bound=bound)
        keep = [l.tpl for l in sorted(base_per, key=lambda l: l.W * l.D)[:URINAL_STAGE_KEEP]]
        tpls = [(t[0], t[1], t[2], u) for t in keep for u in FIXTURE_WALLS
                if allowed(cfg, (t[0], t[1], t[2], u))] or tpls
    # Search in-swing templates first: their best is the one to beat (and the bound for the rest).
    tpls.sort(key=lambda t: (0 if t[2] == "in" else 1, 0 if t[0] == "back" else 1))
    # The first template sets the area to beat; the others are searched side by side (Revit: one per CPU
    # core), each bounded by the best area found so far. Which templates are kept does not depend on the
    # order they finish in: everything more than ALT_MARGIN above the best is dropped at the end.
    state = {"area": None}
    lock = threading.Lock()

    def one(tpl):
        a = state["area"]
        lim = a * ALT_MARGIN if a is not None else None
        if bound is not None:
            lim = bound if lim is None else min(lim, bound)
        lay = _template_best(cfg, tpl, lim)
        if lay is not None:
            with lock:
                if state["area"] is None or lay.W * lay.D < state["area"]:
                    state["area"] = lay.W * lay.D
        return lay

    found = [one(tpls[0])] if tpls else []
    found += pmap(one, tpls[1:])
    per = [l for l in found if l is not None]
    if per:
        top = min(l.W * l.D for l in per) * ALT_MARGIN + 1e-6
        per = [l for l in per if l.W * l.D <= top]
    least = least_area(per)
    per.sort(key=lambda l: rank(cfg, l, least))     # stable: ties keep the search order
    best = per[0] if per else None
    if use_cache:
        def k(l):
            return (l.W, l.D, l.tpl)
        _CACHE[key] = (k(best) if best else None, [k(l) for l in per])
    return best, per


def alternatives(cfg, best, per, n=4):
    """Up to n other layouts that differ from `best` in a way the user can see (orientation, lavatory or
    urinal wall, swing), best first; each one distinct."""
    out, seen = [], set()
    if best is not None:
        seen.add(best.short())
    for lay in per:
        k = lay.short()
        if k in seen:
            continue
        seen.add(k)
        out.append(lay)
        if len(out) >= n:
            break
    # Always offer the other door swing when it exists (in-swing costs area; out-swing costs corridor).
    if best is not None and not any(l.swing != best.swing for l in out):
        for lay in per:
            if lay.swing != best.swing and lay.short() not in [o.short() for o in out]:
                out = out[:n - 1] + [lay]
                break
    return out


def fit_fixed(cfg, W, D):
    """Evaluate all allowed templates at a fixed canonical size; best passing or least-failing layout."""
    best = None
    for tpl in templates(cfg):
        lay = evaluate(cfg, W, D, tpl)
        key = (len(lay.failures),) + rank(cfg, lay)[1:]
        if best is None or key < best[0]:
            best = (key, lay)
    return best[1] if best else None


def explain(cfg, lay):
    """Why the room is this size: the rule that fails one inch smaller in each direction."""
    out = []
    for axis, W, D in (("width", lay.W - 1.0, lay.D), ("depth", lay.W, lay.D - 1.0)):
        size = lay.W if axis == "width" else lay.D
        smaller = evaluate(cfg, W, D, lay.tpl)
        f = smaller.failures
        name = C.fmt_ft_in(size)
        along = (axis == "width") == (lay.door_wall in ("front", "back"))
        label = u"Along the corridor" if along else u"Depth"
        if f:
            out.append(u"{0} {1}: 1\" less fails {2} ({3})".format(label, name, f[0].text, f[0].ref))
        else:
            out.append(u"{0} {1}: set by the smallest total area".format(label, name))
    return out


def user_dims(lay):
    """(along the corridor wall, depth from it) for the user's view of the room."""
    return (lay.W, lay.D) if lay.door_wall in ("front", "back") else (lay.D, lay.W)


def _view_base(lay):
    """(f, Wx, Dy, side) - the room seen from the corridor without mirroring; side: is the WC right of the door."""
    W, D, dw = lay.W, lay.D, lay.door_wall

    def base(u, v):
        if dw == "front":
            return u, D - v
        if dw == "back":
            return W - u, v
        if dw == "right":
            return v, W - u
        return v, u

    Wx, Dy = (W, D) if dw in ("front", "back") else (D, W)
    wcx = base(lay.cfg.wc_cl, lay.cfg.wc.depth / 2.0)[0]
    d = lay.door
    dx = base(*wall_point(d["wall"], d["center"], 0.0, W, D))[0]
    return base, Wx, Dy, wcx > dx


def _mirrored(base, Wx, flip):
    def f(u, v):
        x, y = base(u, v)
        return (Wx - x if flip else x), y
    return f


def view(lay, hand=None):
    """The room as the user sees it from the corridor: returns (f, Wx, Dy) where f(u, v) -> (x, y),
    x along the corridor wall to the viewer's right, y away from the corridor wall (into the room).
    `hand` ('left' | 'right', default the config's) puts the WC on that side of the door."""
    base, Wx, Dy, side = _view_base(lay)
    return _mirrored(base, Wx, ((hand or lay.cfg.hand) == "right") != side), Wx, Dy


def _view_walls(f, W, D, Wx, Dy):
    """{canonical wall: 'door' | 'back' | 'left' | 'right' as seen from the corridor}."""
    out = {}
    for w in WALLS:
        x, y = f(*wall_point(w, wall_length(w, W, D) / 2.0, 0.0, W, D))
        out[w] = "door" if y < 1.0 else ("back" if y > Dy - 1.0 else ("left" if x < Wx / 2.0 else "right"))
    return out


def box_map(f, b):
    """A box (x0, y0, x1, y1, z0, z1) through f(u, v) -> (x, y)."""
    (xa, ya), (xb, yb) = f(b[0], b[1]), f(b[2], b[3])
    return (min(xa, xb), min(ya, yb), max(xa, xb), max(ya, yb)) + tuple(b[4:])


def inverse(f):
    """(x, y) -> (u, v) of a view f (a turn, a mirror and a shift)."""
    (ox, oy), (ax, ay), (bx, by) = f(0.0, 0.0), f(1.0, 0.0), f(0.0, 1.0)

    def g(x, y):
        return (x - ox) * (ax - ox) + (y - oy) * (ay - oy), (x - ox) * (bx - ox) + (y - oy) * (by - oy)
    return g


def turned(lay0, hand0, lay1, hand1):
    """lay1 stands in the same room as lay0 with the WC in another corner: f(u, v) of lay1 -> (u, v) of lay0."""
    g, f = inverse(view(lay0, hand0)[0]), view(lay1, hand1)[0]
    return lambda u, v: g(*f(u, v))


def standing_space(lay, hand, obstacles=()):
    """The room a placed restroom stands in, as room_layouts takes it: its door and size as they are, seen from the
    corridor. obstacles in the layout's frame."""
    f, Wx, Dy = view(lay, hand)
    d = lay.door
    hx, lx = [f(*wall_point(d["wall"], d[k], 0.0, lay.W, lay.D))[0] for k in ("hinge_a", "latch_a")]
    return dict(along=Wx, deep=Dy, wc=None, obstacles=tuple((n, box_map(f, b), i) for n, b, i in obstacles),
                door=dict(hinge=hx, left=hx < lx, leaf=d["leaf"], swing=d["swing"], off=hx if hx < lx else Wx - hx))


HOLD_BACK = 4.0          # inches: a WC this close to a wall has its back to it (the wet wall)


def room_layouts(cfg, space, allow):
    """Every arrangement in an existing room, best first (see _room_layouts). A WC standing there (space['wc']) is
    held: only the arrangements with it on their wet wall, its centreline where it is; none: it is planned around."""
    if space.get("wc"):
        out = _room_layouts(cfg, space, allow, space["wc"])
        if out:
            return out
        space = dict(space, obstacles=tuple(space.get("obstacles") or ()) + (tuple(space["wc"][:3]),), wc=None)
    return _room_layouts(cfg, space, allow, None)


def room_passes(cfg, space, allow):
    """An arrangement (layout template) that passes in the room, or None. Stops at the first one."""
    if space.get("wc"):
        for t in _room_frames(cfg, space, allow, space["wc"]):
            if feasible(*t):
                return t[3]
        space = dict(space, obstacles=tuple(space.get("obstacles") or ()) + (tuple(space["wc"][:3]),), wc=None)
    for t in _room_frames(cfg, space, allow, None):
        if feasible(*t):
            return t[3]
    return None


MOVE_SIDES = ("back", "right", "left", "front")     # walls that may move, seen from the corridor ("front": its own
                                            # wall, the door going with it: only when limits say how far)
MOVE_MAX = 48                               # inches one wall is moved at most
MOVE_PAIRS = (("right", "back"), ("left", "back"), ("left", "right"))      # two walls, when no single one does it


def moved_space(space, moves):
    """The room with walls moved out: {side: inches}. Its door and what stands in it stay where they are."""
    dx, dy = float(moves.get("left", 0.0)), float(moves.get("front", 0.0))
    out = dict(space, along=space["along"] + dx + moves.get("right", 0.0), deep=space["deep"] + dy + moves.get("back", 0.0))

    def shift(o):
        b = o[1]
        return (o[0], (b[0] + dx, b[1] + dy, b[2] + dx, b[3] + dy, b[4], b[5])) + tuple(o[2:])
    if dx or dy:
        out["obstacles"] = tuple(shift(o) for o in space.get("obstacles") or ())
        if space.get("wc"):
            out["wc"] = shift(space["wc"])
        if space.get("door") is not None:
            d = dict(space["door"], hinge=space["door"]["hinge"] + dx)
            if d.get("off") is not None and d["left"]:
                d["off"] += dx
            out["door"] = d
    if dx or moves.get("right"):
        d = out.get("door")
        if d is not None and d.get("off") is not None and not d["left"]:
            out["door"] = dict(d, off=out["along"] - d["hinge"])
    return out


def least_moves(cfg, space, allow, limits=None):
    """The least wall moves that make the room pass: [{side: inches}], least first. One wall, each side that does it;
    two only when no single one does. limits: {side: inches it can go, 0: not at all}. An inch less fails."""
    limits = limits or {}

    def top(side):
        x = limits.get(side, 0 if side == "front" else None)
        return MOVE_MAX if x is None else int(min(MOVE_MAX, math.floor(x + 1e-6)))

    def ok(moves):
        sp = moved_space(space, moves)
        c = cfg
        if moves.get("front") and cfg.corridor_w:
            c = _relaxed(cfg, corridor_w=cfg.corridor_w - moves["front"])
        if sp.get("door") is not None and sp["door"].get("off") is not None:
            c = copy.copy(c)
            c.hinge_off = float(sp["door"]["off"])
        return room_passes(c, sp, allow) is not None

    def sizes(side):
        n = range(1, top(side) + 1)
        if side != "front" or not cfg.corridor_w:
            return list(n)
        ways = ("in", "out") if cfg.swing == "auto" else (cfg.swing,)   # the corridor stays wide enough for the door
        return [i for i in n if not all(corridor_blocks(_relaxed(cfg, corridor_w=cfg.corridor_w - i), s) for s in ways)]
    out = LM.find(ok, dict((s, top(s)) for s in MOVE_SIDES), MOVE_PAIRS, sizes=sizes, pmap=pmap)
    out.sort(key=lambda m: (len(m), sum(m.values()), min(MOVE_SIDES.index(s) for s in m)))
    return out


def _room_layouts(cfg, space, allow, held):
    """Every arrangement in an existing room, best first. space: dict(along, deep, door, obstacles) seen from the
    corridor, between the finish faces: door dict(hinge (x), left (hinge side), leaf, swing) of the door that is
    there or None, obstacles ((name, (x0, y0, x1, y1, z0, z1), id)...). allow: step_templates().

    What stands in the room breaks the symmetry, so both mirror images are tried; each layout's cfg has its hand
    and the obstacles in the layout's own frame."""
    frames, at, once = list(_room_frames(cfg, space, allow, held)), {}, []
    keys = [(W, D, tpl, c.obstacles, c.wc_cl, c.held_wc) for c, W, D, tpl in frames]
    for k, f in zip(keys, frames):              # with nothing in the room to tell them apart both mirror images are one layout
        if k not in at:
            at[k] = len(once)
            once.append(f)
    lays = pmap(lambda f: evaluate(*f), once)
    out = []
    for k, (c, _W, _D, _tpl) in zip(keys, frames):
        lay = lays[at[k]]
        lay = lay if lay.cfg is c else _same_for(lay, c)
        out.append(((len(lay.failures),) + rank(c, lay)[1:] + (c.hand != cfg.hand,), lay))
    out.sort(key=lambda x: x[0])
    return [lay for _k, lay in out]


_WARM = []


def warm_up():
    """Arrange a stand-in room on a background thread, once: IronPython compiles the engine only after it has run it a few
    times, so the user's first room would take over a second. Started before the window is built (it takes longer than
    this); nothing of Revit is read, and the window does not wait for it. Returns the thread, or None."""
    if _WARM:
        return None
    _WARM.append(True)

    def run():
        try:
            d = dict(hinge=14.0, left=True, leaf=36.0, swing="in", off=14.0)
            cfg = Config(acc=("mirror", "soap", "towel", "hook", "switch", "gfci", "sign"), room_type="men",
                         urinal=C.URINALS[0], door_leaf=36.0, swing="in", door_at=14.0)
            room_layouts(cfg, dict(along=84.0, deep=84.0, obstacles=(), door=d, wc=None), None)
        except Exception:
            pass
    th = threading.Thread(target=run)
    th.daemon = True
    th.start()
    return th


def _same_for(lay, cfg):
    """The layout for a cfg that differs in its hand only (which no placement and no rule reads), with items of its own."""
    out = copy.copy(lay)
    out.cfg = cfg
    for k in ("clearances", "checks", "ref_planes", "failed_place", "insts", "blockers"):
        setattr(out, k, list(getattr(lay, k)))
    out.items = [copy.copy(i) for i in lay.items]
    out._walls = dict((w, list(v)) for w, v in lay._walls.items())
    return out


def _room_frames(cfg, space, allow, held):
    """(cfg, W, D, template) of every arrangement to try in the room: each mirror image, its door where it is."""
    for tpl in templates(cfg):                  # (no more than this in here: IronPython cannot compile a longer generator)
        for flip in (False, True):
            at = _room_frame(cfg, space, allow, held, tpl, flip)
            if at is not None:
                yield at


def _room_frame(cfg, space, allow, held, tpl, flip):
    """One of _room_frames, or None: not what the steps ask for, or the door or the WC is not there in it."""
    l, pos, sw, u = tpl
    hands = allow.get((l, pos, u)) if allow else ("right", "left")
    wall = parse_door(pos)[0]
    W, D = (space["along"], space["deep"]) if wall in ("front", "back") else (space["deep"], space["along"])
    probe = Layout(cfg, W, D, l, pos, sw)
    probe.door = _door_geometry(probe)
    base, Wx, Dy, side = _view_base(probe)
    f = _mirrored(base, Wx, flip)
    vm = _view_walls(f, W, D, Wx, Dy)
    if not any(view_map(cfg, pos, h)[0] == vm for h in hands or ()):
        return None                                    # not what the placement steps ask for
    d = space.get("door")
    if d is not None:
        hx, lx = [f(*wall_point(wall, probe.door[k], 0.0, W, D))[0] for k in ("hinge_a", "latch_a")]
        if (hx < lx) != d["left"] or abs(hx - d["hinge"]) > 0.5:
            return None
    c = copy.copy(cfg)
    c.hand = "right" if flip != side else "left"
    c.sewer_hands = None                            # this mirror image, as it is
    (ox, oy), (ax, ay), (bx, by) = f(0.0, 0.0), f(1.0, 0.0), f(0.0, 1.0)
    obs = []
    for name, (x0, y0, x1, y1, z0, z1), eid in space.get("obstacles") or ():
        us = [(x - ox) * (ax - ox) + (y - oy) * (ay - oy) for x, y in ((x0, y0), (x1, y1))]
        vs = [(x - ox) * (bx - ox) + (y - oy) * (by - oy) for x, y in ((x0, y0), (x1, y1))]
        obs.append((name, (min(us), min(vs), max(us), max(vs), z0, z1), eid))
    c.obstacles = tuple(obs)
    c.held_wc = None
    if held is not None:
        (x0, y0, x1, y1, _z0, _z1), eid = held[1], held[2]
        us = [(x - ox) * (ax - ox) + (y - oy) * (ay - oy) for x, y in ((x0, y0), (x1, y1))]
        vs = [(x - ox) * (bx - ox) + (y - oy) * (by - oy) for x, y in ((x0, y0), (x1, y1))]
        uc = (min(us) + max(us)) / 2.0
        if min(vs) > HOLD_BACK or uc > W / 2.0:
            return None                                # this frame does not have it on its wet wall
        du, dv = max(us) - min(us), max(vs) - min(vs)
        if du > dv * 1.1:
            return None                                # a WC is deeper than wide: its back is on another wall
        c.wc_cl, c.held_wc = uc, eid
    return c, W, D, tpl


# ---------------------------------------------------------------------------
# Target area: does everything fit, and if not, what would
# ---------------------------------------------------------------------------
RELAX_ACC = ("baby", "dryer", "towel", "seat_cover", "napkin", "gfci", "hook", "soap", "strobe", "emergency",
             "grab_vert")


def _relaxed(cfg, **changes):
    c = copy.copy(cfg)
    c.acc = set(cfg.acc)
    for k, v in changes.items():
        setattr(c, k, v)
    if "acc" in changes:
        c.grab_vert = "grab_vert" in c.acc
    return c


def relaxations(cfg, best=None):
    """(label, cfg) pairs: one change each that can shrink the room. The door swing of `best` is held
    for the other changes, so each one is compared like with like."""
    out = []
    held = best.swing if (best is not None and cfg.swing == "auto") else cfg.swing
    if cfg.swing != "out" and not corridor_blocks(cfg, "out"):
        out.append((u"Swing the door out (into the corridor)", _relaxed(cfg, swing="out")))
    base = _relaxed(cfg, swing=held)
    if cfg.lav_pos != "auto":
        out.append((u"Let the lavatory go on any wall", _relaxed(base, lav_pos="auto")))
    if cfg.urinal is not None:
        out.append((u"Leave out the urinal", _relaxed(base, urinal=None)))
    for k in RELAX_ACC:
        if k in cfg.acc:
            label = C.ACC[k].Label if k in C.ACC else k
            out.append((u"Leave out: {0}".format(label.split(",")[0].split("(")[0].strip()),
                        _relaxed(base, acc=set(cfg.acc) - set([k]))))
    return out


def target_report(cfg, target_sf, best=None):
    """Check a target area. Returns dict(fits, area, target, lines, options[(label, area, layout)]).

    When the smallest compliant room is larger than the target, every single change from `relaxations`
    is solved; those that reach the target are recommended, smallest first. If none does alone, all of
    them together are tried, so the report says whether the target is reachable at all."""
    if best is None:
        best, _per = optimize(cfg)
    area = best.area_sf if best is not None else None
    rep = {"fits": area is not None and area <= target_sf + 1e-6, "area": area, "target": target_sf,
           "options": [], "lines": []}
    if best is None:
        rep["lines"].append(u"No compliant layout up to {0}.".format(C.fmt_ft_in(cfg.max_size)))
        return rep
    if rep["fits"]:
        rep["lines"].append(u"Fits: everything needs {0:.1f} sf of the {1:g} sf target ({2:.1f} sf spare).".format(
            area, target_sf, target_sf - area))
        return rep
    rep["lines"].append(u"Does not fit: everything needs {0:.1f} sf, {1:.1f} sf over the {2:g} sf target.".format(
        area, area - target_sf, target_sf))
    opts = []
    rel = relaxations(cfg, best)
    for label, c in rel:
        b, _p = optimize(c, bound=area * 144.0 - 1.0)
        if b is not None and b.passed and b.area_sf < area - 0.05:
            opts.append((label, b.area_sf, b))
    opts.sort(key=lambda o: o[1])
    reach = [o for o in opts if o[1] <= target_sf + 1e-6]
    rep["options"] = reach or opts[:4]
    if reach:
        rep["lines"].append(u"Any one of these brings it within the target:")
    elif opts:
        rep["lines"].append(u"No single change reaches it; these help most:")
    else:
        rep["lines"].append(u"Nothing you can leave out makes the room smaller: {0:.1f} sf is the code "
                            u"minimum for this arrangement.".format(area))
    for label, a, _b in rep["options"]:
        rep["lines"].append(u"  {0}: {1:.1f} sf".format(label, a))
    if not reach and rel:
        out_ok = cfg.swing != "in" and not corridor_blocks(cfg, "out")
        c = _relaxed(cfg, swing="auto" if out_ok else cfg.swing, lav_pos="auto", urinal=None,
                     acc=set(cfg.acc) - set(RELAX_ACC))
        b, _p = optimize(c)
        if _p:
            b = min(_p, key=lambda l: l.W * l.D)          # smallest, whatever the swing
        if b is not None and b.passed:
            rep["lines"].append(u"With all of them: {0:.1f} sf{1}".format(
                b.area_sf, u" - fits." if b.area_sf <= target_sf + 1e-6 else
                u" - still over: {0:g} sf is below the code minimum for this room type.".format(target_sf)))
    return rep


def plumbing_loads(lay):
    loads = [P.FixtureLoad("WC", lay.cfg.wc), P.FixtureLoad("LAV", lay.cfg.lav)]
    if lay.item("urinal") is not None:
        loads.append(P.FixtureLoad("UR", lay.cfg.urinal))
    if lay.item("floor_drain") is not None:
        loads.append(P.FixtureLoad("FD", C.FLOOR_DRAIN))
    return loads
