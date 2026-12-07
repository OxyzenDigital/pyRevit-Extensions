# -*- coding: utf-8 -*-
"""Sprites: every kitchen item as data - footprint, heights, the zones it carries - and the Scene the rules
look at. The same Scene is built by the layout engine (planned) and by the reader (bounding boxes of what
is really in a Revit room: ODI families, your own families, items moved by hand).

Pure Python, inches. Room frame: u along the back (hood) wall from the left corner, v from the back wall
into the room. Walls: back (v = 0), front (v = D, the door wall), left (u = 0), right (u = W).

Wall-local coordinates: x along the wall from the item centre line (+x toward the wall's high end), y out
from the wall face into the room. A zone is a rectangle in those coordinates.
"""

from commkitchen import catalog as C

# Zone kinds
WORK = "work"          # aisle / access in front: at least WORK_WIDTH of it must stay free of other bodies
KEEP = "keep"          # keep clear: no other floor body inside
INFO = "info"          # drawn only (door swing of a reach-in, fryer flame distance)

WALLS = ("back", "right", "front", "left")


def wall_len(wall, W, D):
    return W if wall in ("back", "front") else D


def wall_rect(wall, a0, a1, y0, y1, W, D):
    """Room rect for along a0..a1 and y0..y1 from the face of `wall`, as (u0, v0, u1, v1)."""
    if wall == "back":
        r = (a0, y0, a1, y1)
    elif wall == "front":
        r = (a0, D - y1, a1, D - y0)
    elif wall == "left":
        r = (y0, a0, y1, a1)
    else:
        r = (W - y1, a0, W - y0, a1)
    return (min(r[0], r[2]), min(r[1], r[3]), max(r[0], r[2]), max(r[1], r[3]))


def wall_point(wall, along, y, W, D):
    if wall == "back":
        return (along, y)
    if wall == "front":
        return (along, D - y)
    if wall == "left":
        return (y, along)
    return (W - y, along)


def wall_normal(wall):
    """Unit vector (du, dv) from the wall into the room."""
    return {"back": (0.0, 1.0), "front": (0.0, -1.0), "left": (1.0, 0.0), "right": (-1.0, 0.0)}[wall]


def wall_dir(wall):
    """Unit vector (du, dv) of increasing `along` on the wall."""
    return (1.0, 0.0) if wall in ("back", "front") else (0.0, 1.0)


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
        self.along = float(along)
        self.y0 = float(y0)
        self.w = eq.w if w is None else float(w)
        self.d = eq.d if d is None else float(d)
        self.z0 = eq.z0 if z0 is None else float(z0)
        self.z1 = eq.h if z1 is None else float(z1)
        self.source, self.elem_id = source, elem_id
        self.role = role                 # e.g. floor sink: 'indirect' / 'floor drain' / 'relief'
        self.serves = []                 # floor sink: keys of what drains to it
        self.guards = []                 # hand sink: splash guard sides ('lo', 'hi')
        self.label = None
        self.family = eq.family          # a size variant may use another family (grease interceptor gallons)
        self.relocate(wall, along, W, D, aisle)

    def relocate(self, wall, along, W, D, aisle=C.AISLE_WORK):
        self.wall, self.along = wall, float(along)
        self.solid = self.eq.mount in (C.FLOOR, C.WALL)
        a0, a1 = along - self.w / 2.0, along + self.w / 2.0
        if self.eq.mount == C.BURIED:      # outside, GGI_GAP beyond the wall face, extending away from it
            self.body = wall_rect(wall, a0, a1, -(C.GGI_GAP + self.d), -C.GGI_GAP, W, D)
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


class Door(object):
    def __init__(self, wall, along, leaf=C.DOOR_LEAF, swing="out", hinge="lo"):
        self.wall, self.along, self.leaf, self.swing, self.hinge = wall, float(along), float(leaf), swing, hinge
        self.opening = False         # an opening in an open / counter side: no leaf

    @property
    def lo(self):
        return self.along - self.leaf / 2.0

    @property
    def hi(self):
        return self.along + self.leaf / 2.0

    def zones(self, W, D, depth):
        """Keep-clear rects inside the room: egress approach (opening + latch side) and the in-swing leaf."""
        latch = 18.0
        a0 = self.lo - (latch if self.hinge == "hi" else 0.0)
        a1 = self.hi + (latch if self.hinge == "lo" else 0.0)
        out = [("egress", wall_rect(self.wall, a0, a1, 0.0, depth, W, D))]
        if self.swing == "in":
            out.append(("swing", wall_rect(self.wall, self.lo, self.hi, 0.0, self.leaf, W, D)))
        return out


class Scene(object):
    """What the rules look at: room size, door, placed items, settings."""

    def __init__(self, cfg, W, D, door, insts):
        self.cfg, self.W, self.D, self.door = cfg, float(W), float(D), door
        self.insts = list(insts)
        self.failures = []           # (key, why) the engine found no place for
        self.notes = []
        self.strays = []             # read from the model: companions away from their parent (key, name, parent, in)
        self.needs = []              # set by the rules: assembly.Need, with suggested spots
        self.built = None            # read from the model: mepcheck.Built (pipes / ducts as built)

    def of(self, *keys):
        return [i for i in self.insts if i.key in keys]

    def get(self, key):
        for i in self.insts:
            if i.key == key:
                return i
        return None

    def solids(self):
        return [i for i in self.insts if i.solid]

    @property
    def hood(self):
        return self.get("hood")

    def area_sf(self):
        return self.W * self.D / 144.0


# ---------------------------------------------------------------------------
# Family-local -> room coordinates (how the builder places every family)
# ---------------------------------------------------------------------------
def base_of(inst, W, D, ceiling_h, roof_h=None, t_wall=6.0):
    """(u, v, z, nu, nv): the family origin in the room and the direction its local -Y faces."""
    m = inst.eq.mount
    nu, nv = wall_normal(inst.wall)
    if m in (C.CEILING, C.INFLOOR, C.ROOF):
        u, v = inst.centre()
        z = {C.CEILING: ceiling_h, C.INFLOOR: 0.0, C.ROOF: roof_h or ceiling_h}[m]
        return u, v, z + (getattr(inst, "zoff", 0.0) or 0.0), nu, nv
    if m == C.BURIED:
        u, v = wall_point(inst.wall, inst.along, -C.GGI_GAP, W, D)
        return u, v, getattr(inst, "zoff", 0.0) or 0.0, -nu, -nv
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
