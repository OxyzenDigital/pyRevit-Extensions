# -*- coding: utf-8 -*-
"""The Check tab for a placed multi-user (multi-stall) room: where its stalls, urinals, lavatories and entry door
stand now, measured in the room's frame (its markers), as an arrangement (a multistall state), checked with the
same rules as in Create. Read-only. read_room() gives an object shaped like roomscene.RoomRead, so the Check tab
draws and lists it the same way; None for a room that is not a multi-user restroom.

What it reads:
    stallN     its WC (by the key multibuild stored on it): the stall moves with its WC
    urinalN    the urinal
    lavN       the lavatory, on the wall it is nearest
    door       the entry door: its wall, where along it, which end the hinge is, which way it swings
Something deleted is left out (the fixture count check then says so); a move shows under Changed."""

from Autodesk.Revit.DB import FamilyInstance, XYZ

from adarestroom import builder as B
from adarestroom import edit as E
from adarestroom import multiedit as ME
from adarestroom import multistall as M
from adarestroom import multiview as MV
from adarestroom import track as TR

IN = B.IN
class MultiRead(object):
    """roomscene.RoomRead's fields, for the Check tab."""

    multi = True

    def __init__(self):
        self.ok = True
        self.message = u""
        self.room_id = None
        self.name = u""
        self.frame = None            # builder.RoomFrame
        self.W = self.D = 0.0
        self.boundary = []
        self.scene = None
        self.cfg = None
        self.checks = []
        self.found = []
        self.unknown = []
        self.door_id = None
        self.walls = set()
        self.watch = set()
        self.rid = None
        self.settings = None
        self.changes = []
        self.corridor = None
        self.lay = None

    def world(self, u, v):
        """(u, v) -> model plan (x, y) inches."""
        p = self.frame.pt(u, v)
        return p.X / IN, p.Y / IN


class _Found(object):
    """What the Check tab needs of an element the tool placed (roomscene's found item)."""
    source = "tag"

    def __init__(self, elem_id):
        self.elem_id = elem_id


def _name(key):
    return u"Entry door" if key == "door" else M.nice(key)


def multi_marker(doc, room):
    """(restroom ID, U marker, V marker or None, settings) of the multi-user restroom this Room belongs to."""
    rid, _role = TR.parse_tag(room)
    if not rid:
        return None
    for pu, pv in B.markers(doc).get(rid, ()):
        st = (TR.record(pu) or {}).get("settings") or {}
        if st.get("multi") and st.get("state"):
            return rid, pu, pv, st
    return None


def _door_of(e, fr, W, D):
    """dict(wall, along, hinge, swing) of the placed entry door, in the frame."""
    p = B.element_point(e)
    u, v, _z = B.frame_coords(fr, p)
    wall, along = ME.nearest_wall(u, v, W, D)
    from adarestroom import layout as L
    n = fr.vec(*L.wall_normal(wall))
    swing = "in" if e.FacingOrientation.DotProduct(n) > 0 else "out"          # doors swing toward Facing
    a = fr.vec(*({"back": (1.0, 0.0), "front": (1.0, 0.0)}.get(wall, (0.0, 1.0))))
    hinge = "hi" if e.HandOrientation.DotProduct(a) > 0 else "lo"             # Hand points to the hinge
    return {"wall": wall, "along": along, "hinge": hinge, "swing": swing}


def measure(doc, rid, fr, state):
    """(arrangement as it stands, changes [(key, what)], {item key: element id int}, entry door element or None,
    element ids to watch) of the restroom `rid` placed with `state`, in frame fr."""
    W, D = float(state["W"]), float(state["D"])
    at, ids, door, watch = {}, {}, None, set()
    for e in E._tagged(doc).get(rid, []):
        watch.add(B.eid_val(e.Id))
        role = TR.parse_tag(e)[1]
        if not isinstance(e, FamilyInstance):
            continue
        if role == "door":
            door = e
            continue
        key = (TR.record(e) or {}).get("key") or role
        ids[key] = B.eid_val(e.Id)
        if role in ("wc", "lav", "urinal", "baby"):
            p = B.element_point(e)
            if p is not None:
                u, v, _z = B.frame_coords(fr, p)
                at[key] = (u, v)
    d = _door_of(door, fr, W, D) if door is not None else None
    state2, changes = ME.measured_state(state, at, d)
    return state2, changes, ids, door, watch


def read_state(doc, info):
    """For Edit: (arrangement as it stands, [what changed since it was placed]) of a placed multi-user restroom
    (edit.Info), or None when it is not one."""
    st = info.settings or {}
    if not st.get("multi") or not st.get("state"):
        return None
    from adarestroom import multibuild as MB
    f = MB.frame_of(doc, info)
    if f is None:
        return None
    o, U, V = f
    fr = B.RoomFrame(o, U, V, info.level, float(st.get("t", info.t or 0.0)))
    state2, changes, _ids, _door, _w = measure(doc, info.rid, fr, st["state"])
    return state2, [u"{0}: {1}".format(_name(k), w) for k, w in changes]


def read_room(doc, room):
    m = multi_marker(doc, room)
    if m is None:
        return None
    rid, pu, pv, st = m
    rr = MultiRead()
    rr.rid, rr.settings = rid, st
    rr.room_id = B.eid_val(room.Id)
    try:
        rr.name = u"{0} {1}".format(room.Number or u"", B.elem_name(room) or u"").strip()
    except Exception:
        rr.name = u"Room"
    o, U, V = B.marker_frame(pu, pv) if pv is not None else (None, None, None)
    if o is None:
        o = XYZ(pu.BubbleEnd.X, pu.BubbleEnd.Y, 0.0)
        U = XYZ(pu.FreeEnd.X - o.X, pu.FreeEnd.Y - o.Y, 0.0).Normalize()
        V = XYZ(-U.Y, U.X, 0.0)
    fr = B.RoomFrame(o, U, V, room.Level, float(st.get("t", 0.0)))
    rr.frame = fr
    state = st["state"]
    W, D = float(state["W"]), float(state["D"])
    rr.W, rr.D = W, D
    rr.boundary = [(0.0, 0.0), (W, 0.0), (W, D), (0.0, D)]
    state2, changes, ids, door, watch = measure(doc, rid, fr, state)
    rr.watch |= watch
    rr.watch.add(rr.room_id)
    lay = M.realize(state2)
    rr.lay = lay
    rr.checks = lay.checks
    rr.scene = MV.Scene(lay)
    for inst in rr.scene.insts:
        inst.elem_id = ids.get(inst.key)
    if door is not None:
        rr.door_id = B.eid_val(door.Id)
    rr.changes = [(None, u"{0}: {1}".format(_name(k), what),
                   ids.get(k + "_wc") or ids.get(k) or (B.eid_val(door.Id) if k == "door" and door else None))
                  for k, what in changes]
    rr.found = [_Found(i) for i in sorted(ids.values())]
    rr.message = lay.describe()
    return rr


def plan_data(rr, PV, wall_t):
    """The Check tab's PlanData for a MultiRead: as the Revit view shows it, items clickable by element id."""
    f = PV.as_in_view(rr.world)
    ids = dict((id(i), i.elem_id) for i in rr.scene.insts if i.elem_id is not None)
    return PV.PlanData(rr.scene, f, boundary=rr.boundary, wall_t=wall_t, checks=rr.checks, ids=ids,
                       view_note=u"As in the Revit view")
