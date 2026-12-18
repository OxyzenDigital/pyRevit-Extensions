# -*- coding: utf-8 -*-
"""Sprites: every kitchen item as data - footprint, heights, the zones it carries - and the Scene the rules
look at. The same Scene is built by the layout engine (planned) and by the reader (bounding boxes of what
is really in a Revit room: ODI families, your own families, items moved by hand).

Pure Python, inches. Room frame: u along the back (hood) wall from the left corner, v from the back wall
into the room. Walls: back (v = 0), front (v = D), left (u = 0), right (u = W); an L has two more (Wall).

Wall-local coordinates: x along the wall from the item centre line (+x toward the wall's high end), y out
from the wall face into the room. A zone is a rectangle in those coordinates.
"""

import math

from commkitchen import catalog as C

GRID = 640000.0        # positions are kept on a fine grid that holds every 1/1024" and every 0.0001" exactly: read back
                       # from Revit (a little float noise) they are the numbers Place planned, so a tie in the routing falls
                       # the same way after Update


def snap(x):
    """x on the grid (the same in both Pythons)."""
    return math.floor(float(x) * GRID + 0.5) / GRID

# Zone kinds
WORK = "work"          # aisle / access in front: at least WORK_WIDTH of it must stay free of other bodies
KEEP = "keep"          # keep clear: no other floor body inside
INFO = "info"          # drawn only (door swing of a reach-in, fryer flame distance)

WALLS = ("back", "right", "front", "left")


class Wall(str):
    """A wall that does not stand on the edge of the W x D rectangle: the inner walls and the wing ends of an L. It is
    its name (compares and stores as one) and knows where it stands.
      base  the side of a rectangle it faces like;  at  its v (back / front) or u (left / right);  lo, hi  its run"""

    def __new__(cls, name, base, at, lo, hi):
        o = str.__new__(cls, name)
        o.base, o.at, o.lo, o.hi = base, float(at), float(lo), float(hi)
        return o


def ell_walls(left, W, D, b, s):
    """The six walls of an L in order round the room, from the (0, 0) corner along the hood wall. b: depth of the hood
    wing, s: width of the side wing. front and the inner side wall are the inner edges of the bend, end and end2 close
    the hood wing and the side wing."""
    if left:
        return (Wall("back", "back", 0.0, 0.0, W), Wall("end", "right", W, 0.0, b), Wall("front", "front", b, s, W),
                Wall("right", "right", s, b, D), Wall("end2", "front", D, 0.0, s), Wall("left", "left", 0.0, 0.0, D))
    return (Wall("back", "back", 0.0, 0.0, W), Wall("right", "right", W, 0.0, D), Wall("end2", "front", D, W - s, W),
            Wall("left", "left", W - s, b, D), Wall("front", "front", b, 0.0, W - s), Wall("end", "left", 0.0, 0.0, b))


def base(wall):
    """back | front | left | right: the way the wall faces."""
    return wall.base if type(wall) is Wall else wall


def horiz(wall):
    """Does it run along u (like the hood wall)?"""
    return (wall.base if type(wall) is Wall else wall) in ("back", "front")


def span(wall, W, D):
    """(low end, high end) of the wall along its direction."""
    if type(wall) is Wall:
        return wall.lo, wall.hi
    return 0.0, (W if wall in ("back", "front") else D)


def wall_len(wall, W, D):
    if type(wall) is Wall:
        return wall.hi - wall.lo
    return W if wall in ("back", "front") else D


def wall_rect(wall, a0, a1, y0, y1, W, D):
    """Room rect for along a0..a1 and y0..y1 from the face of `wall`, as (u0, v0, u1, v1)."""
    if type(wall) is Wall:
        W = D = wall.at
        at0 = wall.at
        wall = wall.base
    else:
        at0 = 0.0
    if wall == "back":
        r = (a0, at0 + y0, a1, at0 + y1)
    elif wall == "front":
        r = (a0, D - y1, a1, D - y0)
    elif wall == "left":
        r = (at0 + y0, a0, at0 + y1, a1)
    else:
        r = (W - y1, a0, W - y0, a1)
    return (min(r[0], r[2]), min(r[1], r[3]), max(r[0], r[2]), max(r[1], r[3]))


def wall_point(wall, along, y, W, D):
    if type(wall) is Wall:
        nu, nv = wall_normal(wall)
        return (along, wall.at + nv * y) if nv else (wall.at + nu * y, along)
    if wall == "back":
        return (along, y)
    if wall == "front":
        return (along, D - y)
    if wall == "left":
        return (y, along)
    return (W - y, along)


def wall_xy(wall, u, v, W, D):
    """Room (u, v) -> (along, depth from the face of the wall)."""
    if type(wall) is Wall:
        nu, nv = wall_normal(wall)
        return (u, (v - wall.at) * nv) if nv else (v, (u - wall.at) * nu)
    if wall == "back":
        return u, v
    if wall == "front":
        return u, D - v
    if wall == "left":
        return v, u
    return v, W - u


def wall_normal(wall):
    """Unit vector (du, dv) from the wall into the room."""
    return {"back": (0.0, 1.0), "front": (0.0, -1.0), "left": (1.0, 0.0), "right": (-1.0, 0.0)}[base(wall)]


def screen_side(wall, M=((1.0, 0.0), (0.0, 1.0))):
    """Where a wall is on the plan as drawn through M (planview.turn_of; as planned: u to the right, v up)."""
    nu, nv = wall_normal(wall)
    (a, b), (c, d) = M
    x, y = -(a * nu + b * nv), -(c * nu + d * nv)
    return (u"right" if x > 0 else u"left") if abs(x) > abs(y) else (u"top" if y > 0 else u"bottom")


def wall_dir(wall):
    """Unit vector (du, dv) of increasing `along` on the wall."""
    return (1.0, 0.0) if horiz(wall) else (0.0, 1.0)


class ZoneDef(object):
    def __init__(self, name, label, ref, x0, x1, y0, y1, kind=WORK):
        self.name, self.label, self.ref = name, label, ref
        self.x0, self.x1, self.y0, self.y1 = x0, x1, y0, y1
        self.kind = kind


_ZCACHE = {}


def zone_defs(eq, w, d, aisle):
    """Zones an item carries, in wall-local coords for a body w wide and d deep (cached)."""
    ck = (eq.key, w, d, aisle)
    got = _ZCACHE.get(ck)
    if got is not None:
        return got
    out = _zone_defs(eq, w, d, aisle)
    if len(_ZCACHE) > 5000:
        _ZCACHE.clear()
    _ZCACHE[ck] = out
    return out


def _zone_defs(eq, w, d, aisle):
    out = []
    if eq.mount in (C.FLOOR, C.WALL) and eq.work:
        out.append(ZoneDef("work", u"Work aisle {0:g}\"".format(aisle), "aisle", -w / 2.0, w / 2.0, d, d + aisle, WORK))
    if eq.swing:
        out.append(ZoneDef("swing", u"Door swing", "door swing", -w / 2.0, w / 2.0, d, d + eq.swing, INFO))
    if eq.fryer:
        g = C.FRYER_FLAME_GAP
        out.append(ZoneDef("flame", u"16\" from surface flames", "NFPA 96 12.1.2.3", -w / 2.0 - g, w / 2.0 + g,
                           0.0, d, INFO))
    if eq.key == "water_heater":
        h = C.WH_CLEAR / 2.0
        out.append(ZoneDef("access", u"Water heater access 30\"x30\"", "IFGC 306", -h, h, 0.0, C.WH_CLEAR, KEEP))
    if eq.key in ("pull_station", "k_ext", "ansul"):
        out.append(ZoneDef("access", u"Access 24\"x30\"", "NFPA 10 / NFPA 17A", -12.0, 12.0, 0.0, 30.0, KEEP))
    return out


class Inst(object):
    """A placed item. body = plan footprint (u0, v0, u1, v1) - planned or measured from the model.

    wall / along / y0: the item stands against `wall`, centred at `along`, its back y0 from the wall face
    (0 for wall items; a floor sink sits further out)."""

    def __init__(self, eq, wall, along, W, D, w=None, d=None, z0=None, z1=None, y0=0.0, aisle=C.AISLE_WORK,
                 source="plan", elem_id=None, role=None):
        self.eq = eq
        self.key = eq.key
        self.wall = wall
        self.along = snap(along)
        self.y0 = snap(y0)
        self.w = eq.w if w is None else snap(w)
        self.d = eq.d if d is None else snap(d)
        self.z0 = eq.z0 if z0 is None else snap(z0)
        self.z1 = eq.h if z1 is None else snap(z1)
        self.source, self.elem_id = source, elem_id
        self.role = role                 # e.g. floor sink: 'indirect' / 'floor drain' / 'relief'
        self.serves = []                 # floor sink: keys of what drains to it
        self.guards = []                 # sinks: splash guard sides ('lo', 'hi')
        self.label = None
        self.family = eq.family          # a size variant may use another family (grease interceptor gallons)
        self.relocate(wall, along, W, D, aisle)

    def relocate(self, wall, along, W, D, aisle=C.AISLE_WORK):
        self.wall, self.along = wall, snap(along)
        along = self.along
        self.solid = self.eq.mount in (C.FLOOR, C.WALL)
        a0, a1 = along - self.w / 2.0, along + self.w / 2.0
        if self.eq.mount == C.BURIED:      # outside, its gap beyond the wall face, extending away from it
            g = buried_gap(self)
            self.body = wall_rect(wall, a0, a1, -(g + self.d), -g, W, D)
        elif self.eq.mount == C.EXTERIOR or self.source == "exterior":
            self.body = wall_rect(wall, a0, a1, -self.d, 0.0, W, D)
        else:
            self.body = wall_rect(wall, a0, a1, self.y0, self.y0 + self.d, W, D)
        self.zones = {}
        self.zdefs = zone_defs(self.eq, self.w, self.d, aisle)             if self.source != "exterior" and self.eq.mount not in (C.BURIED, C.ROOF) else []
        for z in self.zdefs:
            self.zones[z.name] = wall_rect(wall, along + z.x0, along + z.x1, self.y0 + z.y0, self.y0 + z.y1, W, D)

    @property
    def mount(self):
        return self.eq.mount

    @property
    def lo(self):
        return self.along - self.w / 2.0

    @property
    def hi(self):
        return self.along + self.w / 2.0

    def centre(self):
        b = self.body
        return ((b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0)

    def front_point(self, W, D):
        """Where a worker stands: middle of the front edge."""
        return wall_point(self.wall, self.along, self.y0 + self.d + 12.0, W, D)

    @property
    def name(self):
        return self.label or self.eq.Label

    def __repr__(self):
        return "<Inst %s %s@%.1f>" % (self.key, self.wall, self.along)


class _Stuff(object):
    """What a Block answers where an item's equipment is asked for: nothing a rule is about."""
    mount = cat = key = None
    hood = "ok"
    Label = u"obstacle"
    work = station = cold = fryer = open_flame = indirect = gas = swing = kw = 0


class Block(object):
    """Something in the room that is not the kitchen's and stays where it is: a column, a chase, a jog of the wall, a piece
    of other equipment. In the way like a floor item; no clearance of its own. z0, z1: inches above the floor."""
    key, wall, solid, source, elem_id, role = "block", "", True, "block", None, None
    eq, zones, zdefs, guards, serves = _Stuff, {}, (), (), ()
    along = y0 = w = d = lo = hi = 0.0

    def __init__(self, name, rect, z0=0.0, z1=120.0):
        self.name = self.label = name
        self.body = tuple(snap(x) for x in rect)
        self.z0, self.z1 = float(z0), float(z1)


class Door(object):
    """The way in. swing: both (one leaf that swings both ways) | out | in. leaf: the width of the opening; leaves: 1, or
    2 for a pair."""

    def __init__(self, wall, along, leaf=C.DOOR_LEAF, swing="both", hinge="lo", leaves=1):
        self.wall, self.along, self.leaf, self.swing, self.hinge = wall, float(along), float(leaf), swing, hinge
        self.leaves = leaves
        self.opening = False         # an opening in an open / counter side: no leaf

    @property
    def lo(self):
        return self.along - self.leaf / 2.0

    @property
    def hi(self):
        return self.along + self.leaf / 2.0

    def zones(self, W, D, depth):
        """Keep-clear rects inside the room: egress approach (opening + latch side) and the leaf that swings in."""
        latch = 18.0 if self.leaves == 1 else 0.0
        a0 = self.lo - (latch if self.hinge == "hi" else 0.0)
        a1 = self.hi + (latch if self.hinge == "lo" else 0.0)
        out = [("egress", wall_rect(self.wall, a0, a1, 0.0, depth, W, D))]
        if self.swing in ("in", "both") and not self.opening:
            out.append(("swing", wall_rect(self.wall, self.lo, self.hi, 0.0, self.leaf / self.leaves, W, D)))
        return out


class Scene(object):
    """What the rules look at: room size, door, placed items, settings."""

    def __init__(self, cfg, W, D, door, insts):
        self.cfg, self.W, self.D, self.door = cfg, snap(W), snap(D), door
        self.insts = list(insts)
        self.failures = []           # (key, why) the engine found no place for
        self.notes = []
        self.strays = []             # read from the model: companions away from their parent (key, name, parent, in)
        self.needs = []              # set by the rules: assembly.Need, with suggested spots
        self.blocks = [Block(*b) for b in getattr(cfg, "blocks", None) or ()]       # what stands there and stays
        self.built = None            # read from the model: mepcheck.Built (pipes / ducts as built)

    def of(self, *keys):
        return [i for i in self.insts if i.key in keys]

    def get(self, key):
        for i in self.insts:
            if i.key == key:
                return i
        return None

    def solids(self):
        """What stands on the floor: the equipment, then what is in the room besides it."""
        return [i for i in self.insts if i.solid] + self.blocks

    def doors(self):
        """The way in, then the other doors of the room."""
        from commkitchen import layout as L
        return ([self.door] if self.door is not None else []) + L.other_doors(self.cfg, self.W, self.D)

    @property
    def hood(self):
        return self.get("hood")

    def area_sf(self):
        from commkitchen import layout as L
        return L.area(self.cfg, self.W, self.D) / 144.0


# ---------------------------------------------------------------------------
# Family-local -> room coordinates (how the builder places every family)
# ---------------------------------------------------------------------------
def buried_gap(inst):
    """Wall face to the near face of a buried item: the interceptor GGI_GAP out, the chamber past it."""
    g = getattr(inst, "gap", None)
    return C.GGI_GAP if g is None else g


def base_of(inst, W, D, ceiling_h, roof_h=None, t_wall=6.0):
    """(u, v, z, nu, nv): the family origin in the room and the direction its local -Y faces."""
    m = inst.eq.mount
    nu, nv = wall_normal(inst.wall)
    if m in (C.CEILING, C.INFLOOR, C.ROOF):
        u, v = inst.centre()
        z = {C.CEILING: ceiling_h, C.INFLOOR: 0.0, C.ROOF: roof_h or ceiling_h}[m]
        return u, v, z + (getattr(inst, "zoff", 0.0) or 0.0), nu, nv
    if m == C.BURIED:
        z = getattr(inst, "zoff", 0.0) or 0.0
        at, face = getattr(inst, "origin", None), getattr(inst, "face", None)
        if at is not None and face is not None:      # where it is in the model, turned as it is (moved by hand)
            return at[0], at[1], z, face[0], face[1]
        u, v = wall_point(inst.wall, inst.along, -buried_gap(inst), W, D)
        return u, v, z, -nu, -nv
    if inst.source == "exterior":
        u, v = wall_point(inst.wall, inst.along, -t_wall, W, D)
        return u, v, inst.z0 - inst.eq.z0, -nu, -nv
    u, v = wall_point(inst.wall, inst.along, inst.y0, W, D)
    return u, v, inst.z0 - inst.eq.z0, nu, nv


def local_to_room(base, x, y, z):
    """Family-local inches -> room (u, v, z). Local -Y turns to the facing normal (nu, nv); local +X to (-nv, nu)."""
    bu, bv, bz, nu, nv = base
    xu, xv = -nv, nu
    return (bu + x * xu - y * nu, bv + x * xv - y * nv, bz + z)


def local_dir(base, d):
    _bu, _bv, _bz, nu, nv = base
    xu, xv = -nv, nu
    return (d[0] * xu - d[1] * nu, d[0] * xv - d[1] * nv, d[2])
