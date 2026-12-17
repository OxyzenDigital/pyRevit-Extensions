# -*- coding: utf-8 -*-
"""A multi-stall room (multistall.MultiLayout) in the window's plan (planview.PlanView): the same drawing as a
single-user room - fixtures, partitions, grab bars, clear floor spaces, the turning circle, the entry door and
its maneuvering clearance, review markers on what a check is about - seen from the corridor (the entry wall at
the bottom). Pure Python apart from what planview draws; also gives the room frame for placing."""

from adarestroom import layout as L
from adarestroom import sprites as SP

LABELS = {"wc": u"WC", "urinal": u"UR", "lav": u"LAV", "baby": u"BABY"}


class Inst(object):
    """What planview reads of a placed item (sprites.Inst's drawing side)."""

    def __init__(self, key, kind, body, wall=None, along=0.0, d=0.0, label=None, z0=0.0, z1=0.0):
        self.key, self.kind, self.body = key, kind, body
        self.wall, self.along, self.d = wall, along, d
        self.label = label
        self.other = False
        self.elem_id = None                     # the model element (Check tab)
        self.found = None
        self.w = (body[2] - body[0]) if body else 0.0
        self.z0, self.z1 = z0, z1
        self.spr = _NoSprite


class _NoSprite(object):
    zones = ()


class Zone(object):
    def __init__(self, name):
        self.name = name


class Scene(object):
    """planview's view of the room: W, D, insts, door, turning, zone_rects()."""

    def __init__(self, lay):
        self.W, self.D = lay.W, lay.D
        self.insts = insts(lay)
        self.door = entry_door(lay)
        t = lay.turning
        self.turning = (t[0], t[1], 30.0) if t else None
        self.placement_failures = []
        self._zones = []
        by_key = dict((i.key, i) for i in self.insts)
        for cl in lay.clearances:
            if cl.rect is None:
                continue
            owner = by_key.get(cl.owner) or Inst(cl.owner or cl.key, SP.FIXTURE, None)
            r = cl.rect
            self._zones.append((owner, Zone(cl.key if cl.key == "wc_clear" else "cfs"), (r.u0, r.v0, r.u1, r.v1)))

    def zone_rects(self):
        return list(self._zones)


def _label(key):
    for k, lab in LABELS.items():
        if key == k or key.endswith("_" + k) or (key.startswith(k) and key[len(k):].isdigit()):
            return lab
    if "grab" in key:
        return u"GB"
    return None


def _body(it, W, D):
    """(u0, v0, u1, v1) of an item."""
    r = getattr(it, "rect", None)
    if r is not None:
        return (r.u0, r.v0, r.u1, r.v1)
    if it.wall is not None:
        a0, a1 = it.along - it.width / 2.0, it.along + it.width / 2.0
        pts = [L.wall_point(it.wall, a, o, W, D) for a in (a0, a1) for o in (0.0, it.proj)]
        us, vs = [p[0] for p in pts], [p[1] for p in pts]
        return (min(us), min(vs), max(us), max(vs))
    n = getattr(it, "length", 0.0) / 2.0
    if getattr(it, "dir", "u") == "v":
        return (it.u - 0.75, it.v - n, it.u + 0.75, it.v + n)
    return (it.u - n, it.v - 0.75, it.u + n, it.v + 0.75)


def insts(lay):
    out = []
    for it in lay.items:
        lab = _label(it.key)
        if "grab" in it.key:
            kind = SP.BAR
        elif lab is not None:
            kind = SP.FIXTURE
        else:
            kind = SP.ACCESSORY                 # partitions, stall doors, screens: grey, unlabelled
        wall = it.wall if (lab is not None and kind != SP.FIXTURE) else None
        out.append(Inst(it.key, kind, _body(it, lay.W, lay.D), wall, it.along, it.proj, lab, it.z0, it.z1))
    return out


def entry_door(lay):
    """planview's door dict for the entry: on its wall, hinge at the state's end of the opening."""
    d = lay.door
    if d is None:
        return None
    m = d["man"]
    hinge_a, latch_a = (d["u1"], d["u0"]) if d["hinge"] == "hi" else (d["u0"], d["u1"])
    return {"wall": d["wall"], "hinge": L.wall_point(d["wall"], hinge_a, 0.0, lay.W, lay.D), "hinge_a": hinge_a,
            "latch_a": latch_a, "swing": d["swing"], "leaf": d["leaf"], "center": d["along"],
            "clear": d["leaf"] - 3.0,
            "man": (m.u0, m.v0, m.u1, m.v1)}


def view_f(lay):
    """(u, v) -> (x, y): seen from the corridor, the entry wall at the bottom, u to the right."""
    D = lay.D

    def f(u, v):
        return u, D - v
    return f


def stall_doors(lay):
    """[(hinge (u, v), latch (u, v), swing)] of the stall doors, for the swing arcs."""
    out = []
    for s in lay.stalls:
        d0, d1, swing, hinge = s["door"]
        latch = d1 if abs(hinge - d0) < abs(hinge - d1) else d0
        out.append(((hinge, s["depth"]), (latch, s["depth"]), swing))
    return out


def frame_from(a, b, c, lay, t_in, XYZ, IN):
    """Room frame (origin, U, V) from the start corner a on the corridor wall's room-side face, b along it, c on
    the room side: the entry wall on the corridor, the stalls' back wall away from it, u running from a to b."""
    P_ = XYZ(b.X - a.X, b.Y - a.Y, 0.0)
    if P_.GetLength() < 1e-3:
        return None
    P_ = P_.Normalize()
    Y = XYZ(-P_.Y, P_.X, 0.0)
    if XYZ(c.X - a.X, c.Y - a.Y, 0.0).DotProduct(Y) < 0:
        Y = XYZ(-Y.X, -Y.Y, 0.0)
    # RoomFrame.pt(u, v) = origin + U (u + t) + V (v + t): the front finish face (v = D) stands t in front of
    # the corridor wall's face, so that face is origin + V (D + 2t), V pointing from the back wall to the corridor
    origin = XYZ(a.X, a.Y, 0.0) + Y.Multiply((lay.D + 2.0 * t_in) * IN)
    return origin, P_, Y.Negate()
