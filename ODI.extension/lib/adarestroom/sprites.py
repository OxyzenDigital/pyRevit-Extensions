# -*- coding: utf-8 -*-
"""Sprites: every restroom item as data - footprint, heights, the zones it carries, where its body may sit,
and how it is placed. Rules (rules.py) are checked on a Scene of sprite instances, whether the instances
come from the layout engine (planned) or from the Revit model (bounding boxes of what is really there:
the ODI families, your own families, items moved by hand).

Pure Python, inches. Room frame as layout.py: u across from the WC side wall, v from the wet wall.

Wall-local coordinates of a sprite: x along its wall measured from the item centre line (+x toward the
wall's high end), y out from the wall face into the room. A zone is a rectangle in those coordinates.
"""

from adarestroom import catalog as C

# Zone kinds
KEEP_CLEAR = "keep_clear"    # no other body inside, except sprites that list the zone in allowed_in
FLOOR_SPACE = "floor_space"  # inside the room, no fixture body inside; may overlap other zones

# Sprite kinds
FIXTURE, ACCESSORY, BAR, CEILING, EXTERIOR, FLOOR = ("fixture", "accessory", "bar", "ceiling", "exterior", "floor")


class ZoneDef(object):
    def __init__(self, name, label, ref, x0, x1, y0, y1, kind=FLOOR_SPACE, from_front=False):
        self.name, self.label, self.ref = name, label, ref
        self.x0, self.x1, self.y0, self.y1 = x0, x1, y0, y1
        self.kind = kind
        self.from_front = from_front    # y measured with the sprite's depth: moves with a deeper / shallower product


class Sprite(object):
    """Definition of one item.

    place: how the engine places it - ("corner",) WC; ("scan", walls) first spot on a wall that passes
    the rules; ("relative", anchor, how) tied to another sprite; ("slot", [(wall-ref, target-ref)...])
    nearest free wall slot to a target; ("ceiling",); ("exterior",)."""

    def __init__(self, key, label, family, kind, w, d, z0=0.0, z1=0.0, oper=None, zones=(), allowed_in=(),
                 blocks_turning=False, place=("slot",), **extra):
        self.key, self.label, self.family, self.kind = key, label, family, kind
        self.w, self.d, self.z0, self.z1, self.oper = float(w), float(d), float(z0), float(z1), oper
        self.zones = list(zones)
        self.allowed_in = tuple(allowed_in)
        self.blocks_turning = blocks_turning
        self.place = place
        for k, v in extra.items():
            setattr(self, k, v)

    def zone(self, name):
        for z in self.zones:
            if z.name == name:
                return z
        return None


# Bodies allowed inside the WC clearance (ADA 604.3.2: the clearance may hold grab bars, dispensers,
# coat hooks, shelves... - not other fixtures)
WC_ZONE_OK = ("wc_clear",)


def wc_sprite(cfg):
    wc = cfg.wc
    cl = cfg.wc_cl
    return Sprite("wc", wc.Label, wc.family, FIXTURE, wc.width, wc.depth, 0.0, wc.seat + 15.0,
                  zones=[ZoneDef("wc_clear", u'WC clearance 60" x 56"', "ADA 604.3",
                                 -cl, C.WC_CLEAR_WIDTH - cl, 0.0, C.WC_CLEAR_DEPTH, KEEP_CLEAR)],
                  allowed_in=WC_ZONE_OK, blocks_turning=True, place=("corner",), spec=wc, seat=wc.seat,
                  flush_h=wc.flush_h)


def lav_sprite(cfg):
    lav = cfg.lav
    under = min(C.LAV_CFS_UNDER, lav.depth)
    return Sprite("lav", lav.Label, lav.family, FIXTURE, lav.width, lav.depth, 0.0, lav.rim,
                  zones=[ZoneDef("cfs", u'Lavatory clear floor 30" x 48"', "ADA 305.3 / 606.2",
                                 -C.CFS_WIDTH / 2.0, C.CFS_WIDTH / 2.0, lav.depth - under,
                                 lav.depth - under + C.CFS_DEPTH, from_front=True)],
                  blocks_turning=False,          # knee / toe space under it counts (ADA 304.3)
                  place=("scan",), spec=lav, rim=lav.rim, knee=lav.knee)


def urinal_sprite(cfg):
    ur = cfg.urinal
    return Sprite("urinal", ur.Label, ur.family, FIXTURE, ur.width, ur.depth, 0.0, ur.flush_h + 6.0,
                  zones=[ZoneDef("cfs", u'Urinal clear floor 30" x 48"', "ADA 605.3",
                                 -C.CFS_WIDTH / 2.0, C.CFS_WIDTH / 2.0, ur.depth, ur.depth + C.CFS_DEPTH,
                                 from_front=True)],
                  blocks_turning=True, place=("scan",), spec=ur, rim=ur.rim)


def acc_sprite(key):
    a = C.ACC[key]
    kind = BAR if key.startswith("grab") else (EXTERIOR if key == "sign" else ACCESSORY)
    z0 = getattr(a, "z0", None)
    z1 = getattr(a, "z1", None)
    if key in ("grab_side", "grab_rear"):
        z1 = a.top
        z0 = a.top - a.dia
    allowed = WC_ZONE_OK if key in ("grab_side", "grab_rear", "grab_vert", "tp", "napkin", "seat_cover", "hook",
                                    "switch", "sign") else ()
    zones = []
    extra = {}
    if key == "baby":
        # Open table: its own clear floor parallel to it; the wall above it stays clear.
        zones.append(ZoneDef("cfs", u'Baby changing clear floor 30" x 48" parallel', "ADA 305 / 902.2",
                             -24.0, 24.0, a.proj_open, a.proj_open + 30.0))
        extra = dict(d_open=a.proj_open, wall_clear_to=C.BABY_ZONE_TOP, side_gap=C.BABY_SIDE_GAP,
                     dryer_gap=C.BABY_DRYER_GAP, surface=a.surface)
    return Sprite(key, a.Label, a.family, kind, a.width, a.proj, z0 or 0.0, z1 or 0.0, oper=getattr(a, "oper", None),
                  zones=zones, allowed_in=allowed, blocks_turning=(key == "baby"), spec=a, **extra)


_SPRITES = {}


def sprite(key, cfg):
    """Sprite definition for a layout key (wc, lav, urinal, an accessory key). Sprites are read-only data:
    one per product choice is built and reused (the layout search asks for them thousands of times)."""
    if key == "wc":
        ck = (key, id(cfg.wc), cfg.wc_cl)
    elif key == "lav":
        ck = (key, id(cfg.lav))
    elif key == "urinal":
        ck = (key, id(cfg.urinal))
    elif key in C.ACC:
        ck = (key, id(C.ACC[key]))
    else:
        return None
    spr = _SPRITES.get(ck)
    if spr is None:
        if key == "wc":
            spr = wc_sprite(cfg)
        elif key == "lav":
            spr = lav_sprite(cfg)
        elif key == "urinal":
            spr = urinal_sprite(cfg)
        else:
            spr = acc_sprite(key)
        if len(_SPRITES) > 500:
            _SPRITES.clear()
        _SPRITES[ck] = spr
    return spr


def obstacle(label, box, W, D, elem_id=None):
    """Inst of a thing in the room the tool has no sprite for (box: u0, v0, u1, v1, z0, z1 as measured), or None
    when it is in nobody's way: overhead, flush with the floor, or inside a wall. Its key is its name, so the
    checks say what is in the way. Standing on the floor (or lower than knee height) it counts as a fixture;
    mounted higher, as a wall item."""
    u0, v0, u1, v1, z0, z1 = box
    u0, v0, u1, v1 = max(u0, 0.0), max(v0, 0.0), min(u1, W), min(v1, D)          # the part inside the room
    if z0 >= C.HEADROOM - 0.01 or z1 <= 0.5 or u1 - u0 < 0.25 or v1 - v0 < 0.25:
        return None
    gaps = {"back": v0, "front": D - v1, "left": u0, "right": W - u1}
    wall = min(gaps, key=lambda k: gaps[k])
    along, w, d = ((u0 + u1) / 2.0, u1 - u0, v1 - v0) if wall in ("back", "front") else \
        ((v0 + v1) / 2.0, v1 - v0, u1 - u0)
    low = z0 < C.KNEE_MIN - 0.01
    spr = Sprite(label, label, None, FIXTURE if low else ACCESSORY, w, d, z0, z1,
                 blocks_turning=low or d > C.PROTRUSION_MAX + 0.01)
    inst = Inst(spr, wall, along, W, D, source="model", elem_id=elem_id)
    inst.d = d + gaps[wall]                              # reaches this far from the wall
    inst.body = inst.body_open = (u0, v0, u1, v1)
    inst.other = True
    return inst


# ---------------------------------------------------------------------------
# Instances and the scene
# ---------------------------------------------------------------------------
def wall_rect(wall, a0, a1, y0, y1, W, D):
    """Room rect for along a0..a1 and y0..y1 from the face of `wall` (a0 <= a1, y0 <= y1), as (u0, v0, u1, v1)."""
    if wall == "back":
        return (a0, y0, a1, y1)
    if wall == "front":
        return (a0, D - y1, a1, D - y0)
    if wall == "left":
        return (y0, a0, y1, a1)
    return (W - y1, a0, W - y0, a1)


class Inst(object):
    """A placed sprite. `body` is the plan footprint (u0, v0, u1, v1) - planned, or measured from the
    model's bounding box (then w / d are the real ones, not the sprite's)."""

    other = False            # True: something the tool has no sprite for (see obstacle)

    def __init__(self, spr, wall, along, W, D, w=None, d=None, z0=None, z1=None, source="plan", elem_id=None):
        self.spr = spr
        self.key = spr.key
        self.wall = wall
        self.along = float(along)
        self.w = spr.w if w is None else float(w)
        self.d = spr.d if d is None else float(d)
        self.z0 = spr.z0 if z0 is None else float(z0)
        self.z1 = spr.z1 if z1 is None else float(z1)
        self.source = source
        self.elem_id = elem_id
        self.body = wall_rect(wall, along - self.w / 2.0, along + self.w / 2.0, 0.0, self.d, W, D) if wall else None
        self.zones = {}
        for z in spr.zones:
            dy = (self.d - spr.d) if z.from_front else 0.0
            self.zones[z.name] = wall_rect(wall, along + z.x0, along + z.x1, z.y0 + dy, z.y1 + dy, W, D)
        # operable height moves with the item: the product's offset over its bottom, on the measured bottom
        self.oper = None if spr.oper is None else spr.oper + (self.z0 - spr.z0)
        if getattr(spr, "d_open", None):
            self.body_open = wall_rect(wall, along - self.w / 2.0, along + self.w / 2.0, 0.0, spr.d_open, W, D)
        else:
            self.body_open = self.body

    @property
    def kind(self):
        return self.spr.kind

    def __repr__(self):
        return "<Inst %s %s@%.1f %s>" % (self.key, self.wall, self.along, self.source)


class Scene(object):
    """What the rules look at: room size, door, placed sprites (+ the config for code values that are
    choices, like the WC centreline the user asked for)."""

    def __init__(self, cfg, W, D, door, insts, ceiling=()):
        self.cfg, self.W, self.D, self.door = cfg, float(W), float(D), door
        self.insts = list(insts)
        self.ceiling = list(ceiling)
        self.turning = None
        self.outline = None                  # real room outline [(u, v)...] when not rectangular
        self.placement_failures = []         # keys the engine found no room for

    def get(self, key):
        for i in self.insts:
            if i.key == key:
                return i
        return None

    def fixtures(self):
        return [i for i in self.insts if i.kind == FIXTURE and i.body is not None]

    def zone_rects(self, kinds=(KEEP_CLEAR, FLOOR_SPACE)):
        out = []
        for i in self.insts:
            for z in i.spr.zones:
                if z.kind in kinds:
                    out.append((i, z, i.zones[z.name]))
        return out
