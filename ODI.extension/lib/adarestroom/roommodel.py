# -*- coding: utf-8 -*-
"""A restroom read from the model, without groups: the Revit Room is the container, the sprites say what
each element in it is, and the rules check what really stands there.

Pure Python (plan inches); the Revit side is roomscene.py. Here:
- recognize(): which sprite an element is, from its tag, category and family / type name;
- room_frame(): the room's (u, v) frame from its boundary and where the WC stands;
- door_in_frame(): the door dict the rules use, from a real door's position and orientation;
- build_scene(): sprite instances from measured footprints, ready for rules.check().
"""

import math

from adarestroom import catalog as C
from adarestroom import layout as L
from adarestroom import rules as R
from adarestroom import sprites as SP

IGNORE = "ignore"
IGNORE_CATS = ("Pipe Fittings", "Pipe Accessories", "Duct Fittings", "Duct Accessories", "Conduit Fittings",
               "Cable Tray Fittings", "Curtain Panels", "Curtain Wall Mullions", "Windows", "Detail Items")
EDGE_TOL = 3.0          # inches: an item centre this far outside the finish face still belongs to the room

# Ordered: the first match wins ("toilet paper" before "toilet", "paper towel" before "towel").
# (key, category names it may have (empty = any), name keywords)
RECOGNIZERS = [
    (IGNORE, (), ("clearance zone", "ada clearance", "ada clear floor space", "ada turning space", "clear floor", "turning space", "troffer",
                  "exhaust fan", "supply grille", "air terminal", "frame marker")),
    ("tp", (), ("toilet paper", "tissue", "toilet roll", "paper dispenser")),
    ("seat_cover", (), ("seat cover",)),
    ("napkin", (), ("napkin", "sanitary disposal", "feminine")),
    ("grab", (), ("grab bar", "grabbar", "grab-bar")),
    ("baby", (), ("baby", "diaper", "changing station", "changing table", "koala")),
    ("urinal", (), ("urinal",)),
    ("wc", (), ("water closet", "toilet", "wc ", "w.c", "-wc", "_wc", "commode")),
    ("lav", (), ("lavatory", "lavatories", "basin", "sink", "lav ", "-lav", "_lav", "vanity")),
    ("floor_drain", (), ("floor drain",)),
    ("dryer", (), ("hand dryer", "dryer")),
    ("towel", (), ("paper towel", "towel")),
    ("soap", (), ("soap",)),
    ("mirror", (), ("mirror",)),
    ("hook", (), ("coat hook", "hook")),
    ("strobe", ("Fire Alarm Devices",), ()),
    ("strobe", (), ("strobe", "horn")),
    ("emergency", (), ("emergency", "battery unit", "egress light")),
    ("switch", ("Lighting Devices",), ()),
    ("switch", (), ("switch", "occupancy sensor", "occ sensor", "vacancy")),
    ("gfci", (), ("gfci", "receptacle", "duplex", "outlet")),
    ("sign", (), ("room sign", "ada sign", "signage")),
]


def recognize(category, family, type_name, role=None):
    """Sprite key for an element ('grab' is resolved later by where the bar is), IGNORE, or None."""
    if role:
        if role.startswith(("clear_", "dwv_")) or role in ("turning", "clearance", "ref", "host", "frame_u", "frame_v"):
            return IGNORE
        return role
    name = u" {0} {1} ".format(family or u"", type_name or u"").lower()
    cat = category or u""
    if cat in IGNORE_CATS:
        return IGNORE
    for key, cats, words in RECOGNIZERS:
        if cats and cat not in cats:
            continue
        if not words or any(w in name for w in words):
            return key
    if cat == "Plumbing Fixtures":
        return None              # a fixture we can't name: listed for the user to say what it is
    return None


# ---------------------------------------------------------------------------
# Frame
# ---------------------------------------------------------------------------
def _sides(pts, d, p):
    a = [x * d[0] + y * d[1] for x, y in pts]
    b = [x * p[0] + y * p[1] for x, y in pts]
    return min(a), max(a), min(b), max(b)


FINISH_JOG = 2.0       # inches: boundary steps this small are finish thickness, not a different wall
MIN_FACE = 12.0        # inches of boundary needed to count as a wall face


def _wall_lines(pts, d, p, near=12.0):
    """(amin, amax, bmin, bmax): each side of the room at the wall line that carries the most boundary length
    near that side - a door opening or a recess in the finish (a short jog) does not move the wall."""
    amin, amax, bmin, bmax = _sides(pts, d, p)
    lines = {"a0": {}, "a1": {}, "b0": {}, "b1": {}}
    n = len(pts)
    for i in range(n):
        x0, y0 = pts[i]
        x1, y1 = pts[(i + 1) % n]
        a0, b0 = x0 * d[0] + y0 * d[1], x0 * p[0] + y0 * p[1]
        a1, b1 = x1 * d[0] + y1 * d[1], x1 * p[0] + y1 * p[1]
        if abs(a1 - a0) < 1e-3:              # edge along p: a wall at a = const
            key = "a0" if abs(a0 - amin) <= near else ("a1" if abs(a0 - amax) <= near else None)
            ln = abs(b1 - b0)
            val = round(a0, 3)
        elif abs(b1 - b0) < 1e-3:            # edge along d: a wall at b = const
            key = "b0" if abs(b0 - bmin) <= near else ("b1" if abs(b0 - bmax) <= near else None)
            ln = abs(a1 - a0)
            val = round(b0, 3)
        else:
            key = None
        if key is not None:
            lines[key][val] = lines[key].get(val, 0.0) + ln
    out = []
    for key, dflt, inner in (("a0", amin, max), ("a1", amax, min), ("b0", bmin, max), ("b1", bmax, min)):
        cand = lines[key]
        if not cand:
            out.append(dflt)
            continue
        dom = max(cand, key=lambda k: cand[k])
        # A finish face a few inches in from the dominant line (the finish stops at a door opening, so the
        # opening's longer stretch sits at the base wall) is where the items are mounted: use the inner one.
        close = [k for k in cand if abs(k - dom) <= FINISH_JOG and cand[k] >= MIN_FACE]
        out.append(inner(close) if close else dom)
    return tuple(out)


def polygon_area(pts):
    s = 0.0
    for i in range(len(pts)):
        x0, y0 = pts[i]
        x1, y1 = pts[(i + 1) % len(pts)]
        s += x0 * y1 - x1 * y0
    return abs(s) / 2.0


def room_frame(boundary, wc_pts=None):
    """Frame of a (nearly) rectangular room from its boundary polygon [(x, y)...] in plan inches.

    The longest boundary edge gives the room's axes. With a WC: the wall its back is against is the wet
    ('back') wall, the nearer side wall is the 'left' (grab bar) wall. Returns dict(origin (x, y), U, V,
    W, D, rect (boundary area / rectangle area), back, left) - back / left as 'a0', 'a1', 'b0', 'b1'."""
    best, d = -1.0, (1.0, 0.0)
    n = len(boundary)
    for i in range(n):
        x0, y0 = boundary[i]
        x1, y1 = boundary[(i + 1) % n]
        ln = math.hypot(x1 - x0, y1 - y0)
        if ln > best:
            best, d = ln, ((x1 - x0) / ln, (y1 - y0) / ln) if ln > 1e-9 else (1.0, 0.0)
    if d[0] < -1e-9 or (abs(d[0]) <= 1e-9 and d[1] < 0):
        d = (-d[0], -d[1])
    p = (-d[1], d[0])
    amin, amax, bmin, bmax = _wall_lines(boundary, d, p)
    back, left = "b0", "a0"
    if wc_pts:
        wa0, wa1, wb0, wb1 = _sides(wc_pts, d, p)
        gaps = {"a0": wa0 - amin, "a1": amax - wa1, "b0": wb0 - bmin, "b1": bmax - wb1}
        back = min(gaps, key=lambda k: gaps[k])
        cand = ("b0", "b1") if back[0] == "a" else ("a0", "a1")
        left = min(cand, key=lambda k: gaps[k])
    axis = {"a0": d, "a1": (-d[0], -d[1]), "b0": p, "b1": (-p[0], -p[1])}
    value = {"a0": amin, "a1": amax, "b0": bmin, "b1": bmax}
    V = axis[back]
    U = axis[left]
    av = value[back] if back[0] == "a" else value[left]
    bv = value[back] if back[0] == "b" else value[left]
    origin = (d[0] * av + p[0] * bv, d[1] * av + p[1] * bv)
    ext_a, ext_b = amax - amin, bmax - bmin
    W = ext_a if left[0] == "a" else ext_b
    D = ext_a if back[0] == "a" else ext_b
    rect = polygon_area(boundary) / (W * D) if W * D > 1e-9 else 0.0
    return {"origin": origin, "U": U, "V": V, "W": W, "D": D, "rect": rect, "back": back, "left": left}


def to_frame(fr, x, y):
    dx, dy = x - fr["origin"][0], y - fr["origin"][1]
    return dx * fr["U"][0] + dy * fr["U"][1], dx * fr["V"][0] + dy * fr["V"][1]


def vec_to_frame(fr, vx, vy):
    return vx * fr["U"][0] + vy * fr["U"][1], vx * fr["V"][0] + vy * fr["V"][1]


def from_frame(fr, u, v):
    return (fr["origin"][0] + fr["U"][0] * u + fr["V"][0] * v,
            fr["origin"][1] + fr["U"][1] * u + fr["V"][1] * v)


def side_of(fr, W, D, mid, direction, thick):
    """Which side of the room ('back', 'front', 'left', 'right') a wall is (centre line through mid, plan inches),
    or None when it is not one of its walls."""
    u, v = to_frame(fr, mid[0], mid[1])
    du, dv = vec_to_frame(fr, direction[0], direction[1])
    near = thick / 2.0 + 6.0                # finish layers may stand between the room and the wall
    gaps = {"back": abs(v), "front": abs(D - v)} if abs(du) > 0.99 else (
        {"left": abs(u), "right": abs(W - u)} if abs(dv) > 0.99 else {})
    side = min(gaps, key=lambda k: gaps[k]) if gaps else None
    return side if side is not None and gaps[side] <= near else None


def corridor_view(fr, W, D, side):
    """The room as seen from the corridor outside its wall `side`: (corner at the viewer's left on that wall, unit
    vector to the right, unit vector into the room, size along the wall, depth, to_view) with
    to_view(u, v) -> (x, y) from that corner. Plan inches; x / y as layout.view."""
    nu, nv = L.wall_normal(side)
    o, p = from_frame(fr, 0.0, 0.0), from_frame(fr, nu, nv)
    y = (p[0] - o[0], p[1] - o[1])
    r = (y[1], -y[0])
    ends = [from_frame(fr, *L.wall_point(side, a, 0.0, W, D)) for a in (0.0, L.wall_length(side, W, D))]
    a = min(ends, key=lambda e: e[0] * r[0] + e[1] * r[1])

    def to_view(u, v):
        x_, y_ = from_frame(fr, u, v)
        dx, dy = x_ - a[0], y_ - a[1]
        return dx * r[0] + dy * r[1], dx * y[0] + dy * y[1]
    along = L.wall_length(side, W, D)
    return a, r, y, along, (D if side in ("back", "front") else W), to_view


# ---------------------------------------------------------------------------
# Door
# ---------------------------------------------------------------------------
def nearest_wall(u, v, W, D):
    gaps = {"back": abs(v), "front": abs(D - v), "left": abs(u), "right": abs(W - u)}
    return min(gaps, key=lambda k: gaps[k])


def door_in_frame(fr, W, D, center_xy, facing_xy, hand_xy, width):
    """Rules door dict for a model door: centre (on its host wall), FacingOrientation (the side it swings
    to), HandOrientation (toward the hinge), leaf width - all plan inches / unit vectors."""
    u, v = to_frame(fr, center_xy[0], center_xy[1])
    wall = nearest_wall(u, v, W, D)
    fu, fv = vec_to_frame(fr, facing_xy[0], facing_xy[1])
    hu, hv = vec_to_frame(fr, hand_xy[0], hand_xy[1])
    nu, nv = L.wall_normal(wall)
    swing = "in" if fu * nu + fv * nv > 0 else "out"
    if wall in ("back", "front"):
        along, h = u, hu
    else:
        along, h = v, hv
    return L.door_dict(wall, along - width / 2.0, along + width / 2.0, h > 0, swing, W, D, width)


# ---------------------------------------------------------------------------
# Scene
# ---------------------------------------------------------------------------
class Found(object):
    """An element standing in the room: what we think it is and its measured box in the frame."""

    def __init__(self, elem_id, key, box, family=u"", type_name=u"", category=u"", source="name"):
        self.elem_id, self.key, self.box = elem_id, key, box      # box: (u0, v0, u1, v1, z0, z1)
        self.family, self.type_name, self.category, self.source = family, type_name, category, source
        self.outside = False         # it belongs to the room but hangs outside it (room sign)
        self.rid = None              # restroom it was placed with (None: yours)
        self.rec = None              # what the tool noted when it placed it (track.py)
        self.at = None               # (u, v, z) of its insertion point and
        self.turn = None             # its direction (degrees), in the frame it was placed in

    @property
    def label(self):
        return u"{0} : {1}".format(self.family, self.type_name) if self.type_name else (self.family or u"")


    @property
    def name(self):
        return self.family or self.category or u"object {0}".format(self.elem_id)


def in_room(box, W, D, tol=EDGE_TOL):
    cu, cv = (box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0
    return -tol <= cu <= W + tol and -tol <= cv <= D + tol


def box_wall(box, W, D):
    """(wall, along, width, depth) of a plan box (u0, v0, u1, v1, ...): on the wall it is closest to."""
    u0, v0, u1, v1 = box[:4]
    gaps = {"back": v0, "front": D - v1, "left": u0, "right": W - u1}
    wall = min(gaps, key=lambda k: abs(gaps[k]))
    if wall in ("back", "front"):
        return wall, (u0 + u1) / 2.0, u1 - u0, (v1 if wall == "back" else D - v0)
    return wall, (v0 + v1) / 2.0, v1 - v0, (u1 if wall == "left" else W - u0)


def resolve_grab(box, wc_wall, W, D):
    """A grab bar is vertical, rear (on the WC's wall) or side."""
    u0, v0, u1, v1, z0, z1 = box
    if (z1 - z0) > max(u1 - u0, v1 - v0):
        return "grab_vert"
    return "grab_rear" if box_wall(box, W, D)[0] == wc_wall else "grab_side"


def build_scene(W, D, door, found, cfg_kw=None):
    """(Scene, cfg, unknown) from the elements found in the room. The config takes the WC centreline and the
    door wall from what is built (the corridor is assumed on the door's wall unless cfg_kw says otherwise)."""
    wc = [f for f in found if f.key == "wc"]
    wc_wall, wc_along = None, None
    if wc:
        wc_wall, wc_along, _w, _d = box_wall(wc[0].box, W, D)
    for f in found:
        if f.key == "grab":
            f.key = resolve_grab(f.box, wc_wall or "back", W, D)
    kw = dict(cfg_kw or {})
    if wc_along is not None:
        L_ = W if wc_wall in ("back", "front") else D
        kw.setdefault("wc_cl", round(min(wc_along, L_ - wc_along), 2))
    if door is not None:
        kw.setdefault("door_walls", (door["wall"],))
    acc = set(f.key for f in found if f.key in C.ACC)
    kw.setdefault("acc", acc)
    has_urinal = any(f.key == "urinal" for f in found)
    if has_urinal:
        kw.setdefault("room_type", "men")
        kw.setdefault("urinal", C.URINALS[0])
    cfg = L.Config(**kw)
    insts, unknown, seen = [], [], set()
    for f in found:
        if f.outside:
            continue
        if f.key in (None, IGNORE):
            if f.key is None:
                unknown.append(f)
                o = SP.obstacle(f.name, f.box, W, D, f.elem_id)
                if o is not None:
                    o.found = f
                    insts.append(o)
            continue
        spr = SP.sprite(f.key, cfg)
        if spr is None:
            continue
        u0, v0, u1, v1, z0, z1 = f.box
        wall, along, w, d = box_wall(f.box, W, D)
        inst = SP.Inst(spr, wall, along, W, D, w=w, d=d, z0=z0, z1=z1, source="model", elem_id=f.elem_id)
        inst.family = f.family
        inst.found = f
        if f.key in seen:
            inst.duplicate = True
        seen.add(f.key)
        insts.append(inst)
    sc = SP.Scene(cfg, W, D, door, insts)
    return sc, cfg, unknown


def fixture_presence_checks(sc):
    """Single-user restroom essentials, including fixtures the reader could not recognize."""
    return [R.Check(False, "Restroom", label + u" not found or recognized", keys=(key,))
            for key, label in (("wc", u"Water closet"), ("lav", u"Lavatory"))
            if sc.get(key) is None]


def existing_item_conflicts(found, planned_keys, held_wc=None):
    """Items that cannot safely be reused by the existing-room placement path."""
    keys = set(planned_keys)
    conflicts = []
    for f in found:
        if f.outside or f.elem_id == held_wc:
            continue
        is_grab = f.key == "grab" and any(k.startswith("grab_") for k in keys)
        unknown_fixture = f.key is None and (f.category or u"").lower() == "plumbing fixtures"
        if f.key in keys or is_grab or unknown_fixture:
            conflicts.append(f)
    return conflicts


def fixture_connector_checks(records):
    """Report only connector state; connectivity does not establish a compliant network."""
    out = []
    expected = {"wc": ("san", "cw"), "lav": ("san", "cw", "hw"),
                "urinal": ("san", "cw"), "floor_drain": ("san",),
                "sink": ("san", "cw", "hw"), "mop_sink": ("san", "cw", "hw")}
    labels = {"san": u"sanitary", "cw": u"cold water", "hw": u"hot water"}
    for record in records:
        start = len(out)
        key, name = record["key"], record["name"]
        conns = record["connectors"]
        if conns is None:
            out.append(R.Check(False, "Pipes", u"{0}: connectors could not be read ({1}).".format(
                               name, record.get("error") or u"unknown error"),
                               "warn", keys=(key,)))
            continue
        if not conns:
            out.append(R.Check(False, "Pipes", u"{0}: no piping connectors found; verify the family and systems."
                               .format(name), "warn", keys=(key,)))
            continue
        for conn in conns:
            label = labels.get(conn["system"], u"unclassified")
            if conn["connected"] is None:
                out.append(R.Check(False, "Pipes", u"{0}: {1} connector state could not be read."
                                   .format(name, label), "warn", keys=(key,)))
            elif not conn["connected"]:
                out.append(R.Check(False, "Pipes", u"{0}: {1} connector is open.".format(name, label),
                                   keys=(key,)))
            elif not conn["system"] or conn["assigned"] is not True:
                out.append(R.Check(False, "Pipes", u"{0}: connected {1} connector has no verified piping system."
                                   .format(name, label), "warn", keys=(key,)))
        systems = set(c["system"] for c in conns if c["system"])
        for system in expected.get(key, ()):
            if system not in systems:
                out.append(R.Check(False, "Pipes", u"{0}: no {1} connector recognized; verify the family and "
                                   u"system, including any mixed or waterless fixture.".format(name, labels[system]),
                                   "warn", keys=(key,)))
        if len(out) == start:
            out.append(R.Check(True, "Pipes", u"{0}: piping connectors are connected; network and sizing "
                               u"remain to be checked.".format(name), keys=(key,)))
    return out
