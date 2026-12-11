# -*- coding: utf-8 -*-
"""A placed restroom as it stands now: what you changed, and whether it still passes.

read() measures it the way the Check tab does - the real walls, the real door, everything standing in the room,
whoever placed it. review() runs the rules on that and sorts your changes: items you changed that still pass are
pinned (an update plans around them and keeps them), the others are put back. Elements of your own are never
deleted: one that stands in for an item (your lavatory) is used as that item, anything else is an obstacle the
new layout has to work around. (Revit / IronPython.)"""

from adarestroom import editmath as EM
from adarestroom import layout as L
from adarestroom import roommodel as RM
from adarestroom import roomscene as RS
from adarestroom import rules as R
from adarestroom import sprites as SP

NEVER_PIN = ("wc", "grab_side", "grab_rear")   # the WC corner sets the room frame; bars are fixed to it
REQUIRED = ("wc", "lav", "grab_side", "grab_rear", "tp")


class Reading(object):
    """tool / mine / extra: see roomscene.sort_found. changed {key: what}. missing: keys that were placed and are
    gone. door (rules dict) and door_elem: the real ones, or None."""

    def obstacles(self, with_mine=False):
        fs = self.extra + (list(self.mine.values()) if with_mine else [])
        return tuple((f.name, f.box, f.elem_id) for f in fs)


def read(doc, info):
    rd = Reading()
    fr = info.rm_frame()
    lo, hi = info.extent()
    items, doors = RS.candidates(doc, lo, hi, phase=info.phase)
    found = RS.measure(items, fr, info.W, info.D, info.placed_frame())
    rd.tool, rd.mine, rd.extra = RS.sort_found(found, info.rid)
    rd.door, rd.door_elem = RS.room_door(doors, fr, info.W, info.D)
    rd.changed = {}
    for key, f in rd.tool.items():
        what = EM.change(f.rec, f.at, f.turn, f.family, f.type_name)
        if not what and not f.rec:                       # placed before the records: the saved positions
            at = ((info.settings or {}).get("pos") or {}).get(key)
            what = EM.change({"at": at}, f.at, None, None, None) if at else u""
        if what:
            rd.changed[key] = what
    for key in rd.mine:
        rd.changed[key] = u"yours: {0}".format(rd.mine[key].name)
    built = (info.settings or {}).get("pos") or REQUIRED
    rd.missing = EM.deleted(built, set(rd.tool) | set(rd.mine))
    return rd


def door_choice(door, W, D):
    """(door position, swing, leaf, hinge side offset) of a real door, as the layout engine describes one."""
    Lw = L.wall_length(door["wall"], W, D)
    hi = door["hinge_a"] > door["latch_a"]
    off = (Lw - door["hinge_a"]) if hi else door["hinge_a"]
    return door["wall"] + ("_hi" if hi else "_lo"), door["swing"], door["leaf"], off


# ---------------------------------------------------------------------------
# Review
# ---------------------------------------------------------------------------
def failing_keys(checks):
    out = set()
    for c in checks:
        if not c.ok and c.severity == "fail":
            out |= set(c.keys)
    return out


def scene(rd, info, cfg, door):
    """Rules Scene of what stands in the room."""
    W, D = float(info.W), float(info.D)
    insts = []
    for f in list(rd.tool.values()) + list(rd.mine.values()):
        spr = SP.sprite(f.key, cfg)
        if spr is None or f.outside:
            continue
        wall, along, w, d = RM.box_wall(f.box, W, D)
        inst = SP.Inst(spr, wall, along, W, D, w=w, d=d, z0=f.box[4], z1=f.box[5], source="model", elem_id=f.elem_id)
        inst.family = f.family
        insts.append(inst)
    sc = SP.Scene(cfg, W, D, rd.door or door, insts + [
        o for o in (SP.obstacle(n, b, W, D, i) for n, b, i in rd.obstacles()) if o is not None])
    sc.outline = info.outline
    return sc


def pin_of(m):
    return dict(wall=m.wall, along=round(m.along, 2), w=round(m.w, 2), d=round(m.d, 2), z0=round(m.z0, 2),
                z1=round(m.z1, 2))


def wanted(key, cfg):
    """True when the layout has this item, so one of yours can take its place."""
    if key == "urinal":
        return cfg.urinal is not None
    return key in ("wc", "lav", "tp", "grab_side", "grab_rear", "floor_drain") or key in cfg.acc


def review(rd, info, cfg, plan_door=None):
    """Returns dict(checks, changed {key: what}, pins {key: pin}, keep {key: element id}, redo {key: reasons},
    scene). keep: what an update leaves as it is."""
    sc = scene(rd, info, cfg, plan_door)
    checks = R.check(sc)
    bad = failing_keys(checks)
    at = dict((m.key, m) for m in sc.insts if not m.other)
    pins, keep, redo = {}, {}, {}
    for key in rd.changed:
        f = rd.mine.get(key) or rd.tool.get(key)
        yours = key in rd.mine
        if yours and not wanted(key, cfg):
            continue
        m = at.get(key)
        if m is None or (yours and key in NEVER_PIN):    # ceiling items, floor drain: no rule to fail
            keep[key] = f.elem_id
        elif key not in NEVER_PIN and (yours or key not in bad):
            pins[key] = pin_of(m)
            keep[key] = f.elem_id
        else:
            redo[key] = [c.text for c in checks if not c.ok and c.severity == "fail" and key in c.keys] or \
                [u"fixed to the WC corner"]
    return {"checks": checks, "changed": rd.changed, "pins": pins, "keep": keep, "redo": redo, "scene": sc}


def eid(i):
    return RS._eid(i)
