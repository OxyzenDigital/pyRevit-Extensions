# -*- coding: utf-8 -*-
"""Edit a placed ADA restroom: find it, read it back as it stands, rebuild it in place.

A restroom is the elements that carry its ODI Restroom ID (track.py); its settings are on a frame marker (a
reference plane). Restrooms placed by earlier versions are Groups whose type holds the settings; they are read the
same way and become plain elements when they are updated.

update() in one transaction:
  1. finds every ODI restroom on the same wet-wall line (the row) and how far each moves when the edited rooms
     grow or shrink;
  2. moves the walls past each grown room (and the front wall when the depth changes), the rooms after it in the
     row, Room elements and doors;
  3. in each restroom updated, deletes what the tool placed - except the items you changed that still pass, and
     the finish walls when they are already right - and builds the new contents. Elements of your own stay.
"""

import math

from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    ElementParameterFilter,
    ElementId,
    ElementTransformUtils,
    FamilyInstance,
    FilteredElementCollector,
    Group,
    Level,
    Line,
    ParameterFilterRuleFactory,
    ReferencePlane,
    SharedParameterElement,
    Transaction,
    TransactionStatus,
    Wall,
    XYZ,
)
from Autodesk.Revit.DB.Architecture import Room
from Autodesk.Revit.DB.Structure import StructuralType

from adarestroom import builder as B
from adarestroom import catalog as C
from adarestroom import editmath as EM
from adarestroom import layout as L
from adarestroom import modelscene as MS
from adarestroom import roommodel as RM
from adarestroom import roomscene as RS
from adarestroom import track as TR
from odishared import clearance as CL
from odishared import params as PA

IN = B.IN
AWAY = 24.0             # inches outside the room: an item you took somewhere else, not part of it any more
NOT_INSIDE = ("base_wall", "door", "room", "clearance")       # tagged with the ID, but not the room's contents


# ---------------------------------------------------------------------------
# Finding and reading a restroom
# ---------------------------------------------------------------------------
def _is_restroom_group(doc, g):
    if not isinstance(g, Group):
        return False
    gt = doc.GetElement(g.GetTypeId())
    if gt is None:
        return False
    if B.get_data(gt):
        return True
    return B.elem_name(gt).startswith("ODI ADA Restroom")


def _top_group(doc, e):
    while e is not None and e.GroupId is not None and e.GroupId != ElementId.InvalidElementId:
        e = doc.GetElement(e.GroupId)
    return e


def type_instances(doc, gt_id):
    return [g for g in FilteredElementCollector(doc).OfClass(Group) if g.GetTypeId() == gt_id]


def belongs(doc, ids):
    """The first of these elements that is part of a placed restroom (its id), or None."""
    for i in ids:
        e = doc.GetElement(i)
        if e is None:
            continue
        if B.parse_tag(e)[0] or _is_restroom_group(doc, _top_group(doc, e)):
            return e.Id
    return None


def find(doc, eid, infos):
    """The restroom an element belongs to, among infos. An element tagged with an ID several rooms have (copies)
    belongs to the nearest."""
    e = doc.GetElement(eid)
    if e is None:
        return None
    top = _top_group(doc, e)
    for i in infos:
        if i.grp is not None and top is not None and i.gid == top.Id:
            return i
    for i in infos:
        if eid in i.ids:
            return i
    rid = B.parse_tag(e)[0]
    same = [i for i in infos if rid is not None and i.rid == rid]
    pt = B.element_point(e)
    if not same or pt is None:
        return same[0] if same else None
    return min(same, key=lambda i: i.distance(pt))


def _contains(pid, text):
    try:
        return ParameterFilterRuleFactory.CreateContainsRule(pid, text)
    except TypeError:                                              # Revit 2022 and older: case flag
        return ParameterFilterRuleFactory.CreateContainsRule(pid, text, False)


def _tagged(doc):
    """{restroom ID: [elements]} of everything tagged (reference planes included), but not in an old-style group."""
    rules = [_contains(ElementId(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS), TR.TAG_KEY + "=")]
    spe = SharedParameterElement.Lookup(doc, PA.guid(PA.RESTROOM_ID))
    if spe is not None:
        rules.append(ParameterFilterRuleFactory.CreateHasValueParameterRule(spe.Id))
    els = list(FilteredElementCollector(doc).OfClass(ReferencePlane))
    for rule in rules:
        els += list(FilteredElementCollector(doc).WhereElementIsNotElementType().WherePasses(
            ElementParameterFilter(rule)))
    out, seen = {}, set()
    for e in els:
        v = B.eid_val(e.Id)
        if v in seen or isinstance(e, Group):
            continue
        seen.add(v)
        rid, _role = B.parse_tag(e)
        if not rid or (e.GroupId != ElementId.InvalidElementId and _is_restroom_group(doc, _top_group(doc, e))):
            continue
        out.setdefault(rid, []).append(e)
    return out


def _contents(e):
    """True for what stands in the room or makes its finishes (not base walls, the door, the Room, drains)."""
    role = B.parse_tag(e)[1] or ""
    return role not in NOT_INSIDE and not role.startswith("dwv_")


def all_infos(doc, level_fallback=None):
    """Every placed restroom whose position can be read."""
    rooms = [r for r in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Rooms)
             if isinstance(r, Room) and r.Location is not None and r.Area > 0]
    out = [Info(doc, level_fallback, rooms, grp=g) for g in FilteredElementCollector(doc).OfClass(Group)
           if _is_restroom_group(doc, g) and g.GetMemberIds().Count]
    marks = B.markers(doc)
    for rid, els in _tagged(doc).items():
        ids = set(B.eid_val(e.Id) for e in els)
        pairs = [m for m in marks.get(rid, ()) if B.eid_val(m[0].Id) in ids]
        mine = [e for e in els if _contents(e)]
        if not mine:
            continue
        if len(pairs) < 2:
            out.append(Info(doc, level_fallback, rooms, marker=pairs[0] if pairs else None, elems=mine, rid=rid))
            continue
        for pair, es in zip(pairs, _share_out(doc, pairs, mine, level_fallback)):      # the room was copied
            out.append(Info(doc, level_fallback, rooms, marker=pair, elems=es, rid=rid))
    return [i for i in out if i.ok]


def _share_out(doc, pairs, elems, level):
    """Elements of rooms with the same ID, per room: each goes where it stands closest to where it was placed."""
    frames = [_pair_frame(doc, p, level) for p in pairs]
    sets = [[] for _p in pairs]
    for e in elems:
        if isinstance(e, ReferencePlane):
            at = e.BubbleEnd if B.parse_tag(e)[1] in (B.FRAME_U, B.FRAME_V) else (e.BubbleEnd + e.FreeEnd) * 0.5
            k = min(range(len(pairs)), key=lambda j: pairs[j][0].BubbleEnd.DistanceTo(at))
        else:
            pt = B.element_point(e)
            k = EM.nearest([B.frame_coords(f, pt) for f in frames], (TR.record(e) or {}).get("at")) \
                if pt is not None else 0
        sets[k].append(e)
    return sets


def _pair_frame(doc, pair, level):
    pu, pv = pair
    st = (TR.record(pu) or {}).get("settings") or {}
    if pv is not None:
        o, U, V = B.marker_frame(pu, pv)
    else:
        o, U = pu.BubbleEnd, pu.FreeEnd - pu.BubbleEnd
        V = XYZ.BasisZ.CrossProduct(U)
    return B.RoomFrame(o, U, V, _level_at(doc, pu.BubbleEnd.Z) or level, st.get("t") or 0.0)


def _level_at(doc, z):
    ls = list(FilteredElementCollector(doc).OfClass(Level))
    return min(ls, key=lambda l: abs(l.Elevation - z)) if ls else None


def _level_of(doc, grp, fallback):
    try:
        lv = doc.GetElement(grp.LevelId)
        if isinstance(lv, Level):
            return lv
    except Exception:
        pass
    return fallback


class Info(object):
    """One placed restroom as it stands: its elements, its frame, and the size its walls really have now.

    gid tells restrooms apart: the U marker's id, or the group's for one placed by an earlier version (grp)."""

    def __init__(self, doc, level, rooms, grp=None, marker=None, elems=(), rid=None):
        self.grp = grp
        self.gt = doc.GetElement(grp.GetTypeId()) if grp is not None else None
        if grp is not None:
            self.gid = grp.Id
            self.settings = EM.loads(B.get_data(self.gt))
            elems = [e for e in (doc.GetElement(i) for i in grp.GetMemberIds()) if e is not None]
            self.level = _level_of(doc, grp, level)
        else:
            self.settings = (TR.record(marker[0]) or {}).get("settings") if marker is not None else None
            self.gid = marker[0].Id if marker is not None else min([e.Id for e in elems], key=B.eid_val)
            wall = [e for e in elems if isinstance(e, Wall)]
            self.level = _level_at(doc, marker[0].BubbleEnd.Z) if marker is not None else \
                (doc.GetElement(wall[0].LevelId) if wall else level)
        s = self.settings or {}
        self.rid = rid or s.get("rid")
        self.roles = set()
        for e in elems:
            r, role = B.parse_tag(e)
            if role:
                self.roles.add(role)
                self.rid = self.rid or r
        self.design = B.eid_val(self.gt.Id) if grp is not None else (s.get("design") or self.rid)
        self.member_ids = [e.Id for e in elems]
        self.phase = ([p for p in (TR.phase_of(e) for e in elems) if p is not None] or [None])[0]
        rooms = [r for r in rooms if TR.phase_of(r) == self.phase or self.phase is None]
        self.ids = set(self.member_ids)
        self.t, self.W, self.D = s.get("t"), s.get("W"), s.get("D")
        self.frame = None              # (origin, U, V) at the base-wall corner
        self.outline = None            # [(u, v)] when the room is not a rectangle
        self.away = []                 # items you took out of the room
        mk = B.frame_from_markers(doc, self.member_ids)
        fw = B.frame_from_finish_walls(doc, self.member_ids)
        self.frame = mk or (fw[:3] if fw is not None else None)
        if fw is not None:
            self.t = fw[3] if self.t is None else self.t
            self.W = round(fw[4], 2) if self.W is None else self.W
            self.D = round(fw[5], 2) if self.D is None else self.D
        self.t = self.t or 0.0
        self.built = (self.W, self.D)
        self.placed = self.frame       # where it was placed: what "moved" is measured from
        self.legacy = self.settings is None
        if self.ok:
            wc = self._item(elems, "wc")
            if fw is not None and mk is not None and wc is not None and self.distance(B.element_point(wc)) > 12.0:
                self.frame = self.placed = fw[:3]      # you moved the room but not its markers
            self._leave_out(elems)
            try:
                self._real_size(rooms, elems)
            except Exception:
                pass                                   # the saved size holds

    @property
    def ok(self):
        return self.frame is not None and self.W is not None and self.D is not None and self.level is not None

    @property
    def name(self):
        return u"ADA Restroom {0}".format(self.rid or u"?")

    def room_frame(self, t=None, origin=None):
        o, U, V = self.frame
        return B.RoomFrame(origin or o, U, V, self.level, self.t if t is None else t)

    def placed_frame(self):
        o, U, V = self.placed
        return B.RoomFrame(o, U, V, self.level, self.t)

    def rm_frame(self):
        """The finished room's frame as roommodel uses it (plan inches)."""
        fr = self.room_frame()
        p = fr.pt(0.0, 0.0)
        return {"origin": (p.X * 12.0, p.Y * 12.0), "U": (fr.U.X, fr.U.Y), "V": (fr.V.X, fr.V.Y), "W": self.W,
                "D": self.D, "rect": 1.0, "z0": self.level.Elevation}

    def extent(self, height=120.0):
        fr = self.room_frame()
        ps = [fr.pt(u, v) for u in (0.0, self.W) for v in (0.0, self.D)]
        z = self.level.Elevation
        return (XYZ(min(p.X for p in ps), min(p.Y for p in ps), z),
                XYZ(max(p.X for p in ps), max(p.Y for p in ps), z + height * IN))

    def box(self):
        """Base-wall box size along U and V (inches)."""
        return self.W + 2.0 * self.t, self.D + 2.0 * self.t

    def distance(self, pt):
        """Inches from pt to the room in plan (0 inside)."""
        u, v, _z = B.frame_coords(self.room_frame(), pt)
        return math.hypot(max(-u, 0.0, u - self.W), max(-v, 0.0, v - self.D))

    @staticmethod
    def _item(elems, role):
        for e in elems:
            if B.parse_tag(e)[1] == role:
                return e
        return None

    def _leave_out(self, elems):
        for e in elems:
            p = B.element_point(e) if isinstance(e, FamilyInstance) else None
            if p is not None and self.distance(p) > AWAY:
                self.away.append(e.Id)
        gone = set(self.away)
        self.member_ids = [i for i in self.member_ids if i not in gone]
        self.ids = set(self.member_ids)

    def _real_size(self, rooms, elems):
        """The size between the walls as they are now: from the Room standing here, else from the finish walls."""
        fr = self.room_frame()
        probes = [fr.pt(self.W / 2.0, self.D / 2.0, 12.0)]
        wc = self._item(elems, "wc")
        if wc is not None and wc.Id in self.ids:
            u, v, _z = B.frame_coords(fr, B.element_point(wc))
            probes.insert(0, fr.pt(max(u, 6.0), max(v, 6.0), 12.0))
        sides, pts = None, None
        for q in probes:
            here = [r for r in rooms if r.IsPointInRoom(q)]
            bnd = RS.boundary_xy(here[0])[0] if here else None
            if bnd:
                rf = self.rm_frame()
                pts = [RM.to_frame(rf, x, y) for x, y in bnd]
                sides = RM._wall_lines(pts, (1.0, 0.0), (0.0, 1.0))
                break
        if sides is None:
            sides = self._finish_faces(fr, elems)
        if sides is None:
            return
        u0, u1, v0, v1 = sides
        W, D = u1 - u0, v1 - v0
        off = max(abs(u0), abs(v0), abs(W - self.W), abs(D - self.D))
        if off < 0.25 or off > 120.0 or W < 36.0 or D < 36.0:
            return                     # as built; or not this room (walls taken down, one Room around everything)
        o, U, V = self.frame
        self.frame = (o.Add(fr.vec(u0 * IN, v0 * IN)), U, V)
        self.W, self.D = round(W, 2), round(D, 2)
        if pts and RM.polygon_area(pts) < 0.97 * W * D:
            self.outline = [(u - u0, v - v0) for u, v in pts]

    @staticmethod
    def _finish_faces(fr, elems):
        got = {}
        for e in elems:
            role = (B.parse_tag(e)[1] or "") if isinstance(e, Wall) else ""
            if role.startswith("finish_wall_") and isinstance(e.Location.Curve, Line):
                u, v, _z = B.frame_coords(fr, e.Location.Curve.Evaluate(0.5, True))
                h, side = e.Width / IN / 2.0, role[12:]
                got[side] = {"left": u + h, "right": u - h, "back": v + h, "front": v - h}[side]
        return tuple(got[k] for k in ("left", "right", "back", "front")) if len(got) == 4 else None


def legacy_settings(info, last):
    """Dialog settings for a restroom built before settings were saved: start from the last-used
    dialog values and overwrite what the model shows (size, room type, fixtures, accessories)."""
    st = dict(last or {})
    rt = EM.room_type_from_roles(info.roles)
    if rt:
        st["room_type"] = rt
    st["chkUrinal"] = "urinal" in info.roles
    st["chkFloorDrain"] = "floor_drain" in info.roles
    st["acc"] = EM.acc_from_roles(info.roles)
    st["chkClearances"] = any(r.startswith("clear_") or r == "turning" for r in info.roles)
    for o in C.WALL_FINISHES:
        if abs(o.thickness - info.t) < 0.01:
            st["wall_finish"] = o.Key
            break
    return st


# ---------------------------------------------------------------------------
# Row: neighbours, walls, rooms and doors
# ---------------------------------------------------------------------------
def _dot(a, b):
    return a.X * b.X + a.Y * b.Y


def _row_members(doc, sel, others):
    """ODI restrooms on the selected room's wet-wall line, same side."""
    o, U, V = sel.frame
    out = []
    for inf in others:
        if not inf.ok:
            continue
        o2, U2, V2 = inf.frame
        if _dot(V2, V) < 0.99 or abs(_dot(o2.Subtract(o), V)) / IN > 1.0:
            continue
        out.append(inf)
    return out


def _neighbours(doc, inf, infos):
    """Restrooms sharing a side wall with this one (same wet-wall line, boxes within the row gap)."""
    o, U, V = inf.frame
    bu, _bv = inf.box()
    a0, a1 = 0.0, bu                      # own box along its own U
    out = []
    for other in _row_members(doc, inf, infos):
        if other.gid == inf.gid:
            continue
        o2, U2, _V2 = other.frame
        b = _dot(o2.Subtract(o), U) / IN
        bu2, _ = other.box()
        b0, b1 = (b - bu2, b) if _dot(U2, U) < 0 else (b, b + bu2)
        if b0 - a1 <= EM.ROW_GAP_MAX and a0 - b1 <= EM.ROW_GAP_MAX:
            out.append(other)
    return out


def alike(info, infos):
    """The restrooms built alike with this one (a row, or copies), itself included."""
    return [i for i in infos if i.design == info.design]


def in_row(doc, info, infos, all_copies=True):
    """True when the room (or, updating all that are alike, any of them) has a neighbour beside it: its side
    walls are shared, so its door has to stay in the front wall."""
    mine = alike(info, infos) if all_copies else [info]
    return any(_neighbours(doc, i, infos) for i in mine)


def shared_wall_doors(doc, info, infos):
    """Doors of this room standing in a side wall it shares with a neighbouring restroom (they open from
    one room into the other)."""
    if not _neighbours(doc, info, infos):
        return []
    o, U, V = info.frame
    out = []
    for d in _doors_for(doc, info):
        crv = getattr(d.Host.Location, "Curve", None)
        if isinstance(crv, Line) and abs(_dot(crv.Direction, V)) > 0.98:      # wall runs into the room: side wall
            out.append(d)
    return out


def is_finish(w):
    """A finish wall of a placed restroom: never a wall to host a door or to move for a new size."""
    return (B.parse_tag(w)[1] or "").startswith("finish_wall")


def _wall_line(w):
    crv = getattr(w.Location, "Curve", None)
    if not isinstance(crv, Line):
        return None
    return crv.GetEndPoint(0), crv.GetEndPoint(1)


def plan_row(doc, sel, updated_ids, grow, all_infos):
    """Work out the moves. grow: {gid: (inches along U, along V)} of the rooms updated. Returns dict with boxes
    (per room), wall moves and notes."""
    dU = max([abs(g[0]) for g in grow.values()] or [0.0])
    dV = grow[sel.gid][1]
    o, A, P = sel.frame                   # P = into the room
    row = _row_members(doc, sel, all_infos)
    # Row axis A: the U of the first-built room in the row (lowest id), so the row always grows away
    # from the same end whichever room - mirrored or not - is being edited.
    if row:
        ref = min(row, key=lambda i: B.eid_val(i.gid))
        if _dot(ref.frame[1], A) < 0.0:
            A = A.Negate()
    boxes = []
    for inf in row:
        o2, U2, V2 = inf.frame
        a = _dot(o2.Subtract(o), A) / IN
        bu, bv = inf.box()
        mirrored = _dot(U2, A) < 0.0
        a0, a1 = (a - bu, a) if mirrored else (a, a + bu)
        upd = inf.gid in updated_ids
        boxes.append({"info": inf, "a0": a0, "a1": a1, "bv": bv, "mirrored": mirrored, "updated": upd,
                      "grow": grow[inf.gid][0] if upd else 0.0})
    plan = {"boxes": boxes, "walls": [], "notes": [], "A": A, "P": P, "o": o}
    if not boxes:
        return plan
    sel_box = [b for b in boxes if b["info"].gid == sel.gid][0]
    rows = EM.rows(boxes)
    shift_fns = []
    for r in rows:
        shift_fns.append((r, EM.row_shifts(r)))

    if dU < 0.01 and abs(dV) < 0.01:
        return plan

    for w in FilteredElementCollector(doc).OfClass(Wall):
        if w.GroupId != ElementId.InvalidElementId or is_finish(w) or not TR.stands(w, sel.phase):
            continue
        ln = _wall_line(w)
        if ln is None:
            continue
        p0, p1 = ln
        d = XYZ(p1.X - p0.X, p1.Y - p0.Y, 0.0)
        if d.GetLength() < 1e-6:
            continue
        d = d.Normalize()
        a_0, a_1 = sorted((_dot(p0.Subtract(o), A) / IN, _dot(p1.Subtract(o), A) / IN))
        q_0, q_1 = sorted((_dot(p0.Subtract(o), P) / IN, _dot(p1.Subtract(o), P) / IN))
        half = w.Width / IN / 2.0
        if abs(_dot(d, A)) < 0.02 and dU >= 0.01:            # cross wall (perpendicular to the row)
            x = (a_0 + a_1) / 2.0
            for r, fn in shift_fns:
                # only walls standing at the far end of a box, overlapping the rooms' depth
                at_end = any(b["a1"] - 1.0 <= x - half <= b["a1"] + 1.0 for b in r)
                if not at_end or q_1 < 1.0 or q_0 > max(b["bv"] for b in r) - 1.0:
                    continue
                s = fn(x)
                if s:
                    plan["walls"].append((w, A.Multiply(s * IN)))
                break
        elif abs(_dot(d, P)) < 0.02 and abs(dV) >= 0.01:          # wall parallel to the row
            y = (q_0 + q_1) / 2.0 - half
            if not (sel_box["bv"] - 1.0 <= y <= sel_box["bv"] + 1.0):
                continue
            over = [b for b in boxes if a_1 > b["a0"] + 1.0 and a_0 < b["a1"] - 1.0]
            if not any(b["updated"] for b in over):
                continue
            if not all(b["updated"] for b in over):
                plan["notes"].append(u"Front wall {0} also bounds rooms that are not being updated - not moved; "
                                     u"adjust it by hand.".format(B.eid_val(w.Id)))
                continue
            plan["walls"].append((w, P.Multiply(dV * IN)))
    return plan


def _doors_for(doc, inf):
    """Doors standing in this room's walls: those tagged with its ID, else by where they are."""
    fr = inf.room_frame()
    W, D, t = inf.W, inf.D, inf.t
    m = t + 24.0
    tagged, near, other = [], [], []
    for e in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Doors).OfClass(FamilyInstance):
        if e.GroupId != ElementId.InvalidElementId or not isinstance(e.Host, Wall) or not TR.stands(e, inf.phase):
            continue
        pt = getattr(e.Location, "Point", None)
        if pt is None:
            continue
        u, v, z = B.frame_coords(fr, pt)
        if not (-m <= u <= W + m and -m <= v <= D + m) or abs(z) > 60.0:
            continue
        rid = B.parse_tag(e)[0]
        if rid and rid == inf.rid and inf.grp is None and (PA.get_text(e, PA.RESTROOM_ID)):
            tagged.append(e)
        elif (-t <= u <= W + t and v >= D) or (u >= W and 0.0 <= v <= D):
            near.append(e)
        elif (-t <= u <= W + t and v < 0.0) or (u < 0.0 and 0.0 <= v <= D):
            other.append(e)
    return tagged or near or other


def _rooms_for(doc, inf):
    fr = inf.room_frame()
    out = []
    for r in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Rooms):
        if not isinstance(r, Room) or r.Location is None or (inf.phase and TR.phase_of(r) != inf.phase):
            continue
        pt = getattr(r.Location, "Point", None)
        if pt is None:
            continue
        u, v, _z = B.frame_coords(fr, pt)
        if 0.0 <= u <= inf.W and 0.0 <= v <= inf.D:
            out.append(r)
    return [r for r in out if r.Area > 0] or out            # not a redundant one lying in the same place


def _clearances_by_room(doc, infos):
    """{gid: ids} of the tool's clearances standing in each room: shared zones, and the 2D detail items
    of restrooms placed before them."""
    old = [e for e in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_DetailComponents)
           .WhereElementIsNotElementType() if B.is_clearance_role(B.parse_tag(e)[1])]
    pts = [(e.Id, e.Location.Point) for e in old + CL.zones(doc, B.SOURCE) if hasattr(e.Location, "Point")]
    out = dict((i.gid, []) for i in infos)
    for inf in infos:
        fr = inf.room_frame()
        for eid, pt in pts:
            u, v, z = B.frame_coords(fr, pt)
            if -1.0 <= u <= inf.W + 1.0 and -1.0 <= v <= inf.D + 1.0 and abs(z) < 96.0:      # detail items sit at the cut plane
                out[inf.gid].append(eid)
    return out


def _door_target(lay, fr, bt):
    """Door centre in the base wall, the direction into the room, and the hinge point (any wall)."""
    d = lay.door
    u, v, (nu, nv) = L.door_outside(lay, fr.t + bt / 2.0)
    hu, hv = L.wall_point(d["wall"], d["hinge_a"], 0.0, lay.W, lay.D)
    return fr.pt(u, v), fr.vec(nu, nv), fr.pt(hu, hv)


def _nearest_wall(doc, pt, max_ft, phase=None):
    best, bd = None, max_ft
    for w in FilteredElementCollector(doc).OfClass(Wall):
        if w.GroupId != ElementId.InvalidElementId or is_finish(w) or not TR.stands(w, phase):
            continue
        crv = getattr(w.Location, "Curve", None)
        if crv is None:
            continue
        z = crv.GetEndPoint(0).Z
        dist = crv.Distance(XYZ(pt.X, pt.Y, z))
        if dist < bd:
            best, bd = w, dist
    return best


def _orient_door(doc, inst, lay, pt, into, hinge_pt):
    swing_dir = into if lay.door["swing"] == "in" else XYZ(-into.X, -into.Y, 0.0)
    if inst.FacingOrientation.DotProduct(swing_dir) < 0.0:
        inst.flipFacing()
    doc.Regenerate()
    to_hinge = XYZ(hinge_pt.X - pt.X, hinge_pt.Y - pt.Y, 0.0)
    if inst.HandOrientation.DotProduct(to_hinge) < 0.0:
        inst.flipHand()


def set_door(doc, door, sym, lay, fr, level, notes, label, phase=None, wall=None):
    """Put the room's door where the new layout wants it: slide it along its wall, or re-host it
    when the door moved to another wall. Creates one when the room has none and `sym` is given."""
    bt = B.DEFAULT_PARTITION_IN
    host = door.Host if door is not None else wall
    if isinstance(host, Wall):
        bt = host.Width / IN
    pt, into, hinge_pt = _door_target(lay, fr, bt)
    wall = wall or _nearest_wall(doc, pt, (bt / 2.0 + 3.0) * IN, phase)
    if wall is None:
        if door is not None:
            notes.append(u"{0}: no wall where the door now goes - door left where it was.".format(label))
        return door
    leaf = lay.door["leaf"]
    if door is not None and wall.Id == door.Host.Id:
        cur = door.Location.Point
        ElementTransformUtils.MoveElement(doc, door.Id, XYZ(pt.X - cur.X, pt.Y - cur.Y, 0.0))
        doc.Regenerate()
        _resize_door(doc, door, leaf, notes)
        _orient_door(doc, door, lay, pt, into, hinge_pt)
        B.fit_door_instance(door, leaf, notes)
        return door
    if door is not None:
        sym = door.Symbol
        doc.Delete(door.Id)
    if sym is None:
        notes.append(u"{0}: no door in the wall and no door family chosen - add one.".format(label))
        return None
    sym = B.door_type_for(doc, sym, leaf, notes)
    if not sym.IsActive:
        sym.Activate()
        doc.Regenerate()
    inst = doc.Create.NewFamilyInstance(XYZ(pt.X, pt.Y, level.Elevation), sym, wall, level,
                                        StructuralType.NonStructural)
    doc.Regenerate()
    _orient_door(doc, inst, lay, pt, into, hinge_pt)
    B.fit_door_instance(inst, leaf, notes)
    return inst


def _resize_door(doc, door, leaf, notes):
    """Swap the door to a type of its family with the planned leaf (keeps the family you chose)."""
    w = B.door_width_in(door.Symbol)
    if w is None or abs(w - leaf) <= B.DOOR_TOL:
        return
    sym = B.door_type_for(doc, door.Symbol, leaf, notes)
    if sym.Id != door.Symbol.Id:
        if not sym.IsActive:
            sym.Activate()
        door.ChangeTypeId(sym.Id)
        doc.Regenerate()


# ---------------------------------------------------------------------------
# Update
# ---------------------------------------------------------------------------
def whole(doc, info, infos):
    """(ids, notes) of everything to select to move a restroom: its contents, door, Room, clearances and what of
    yours stands in it - and, when it stands alone, its base walls and drain network."""
    notes = []
    ids = [info.gid] if info.grp is not None else list(info.member_ids)
    ids += _standing(doc, info)
    ids += [d.Id for d in _doors_for(doc, info)] + [r.Id for r in _rooms_for(doc, info)]
    ids += _clearances_by_room(doc, [info])[info.gid]
    if _neighbours(doc, info, infos):
        notes.append(u"It shares walls with the restrooms beside it: those walls are not selected.")
    else:
        for e in _tagged(doc).get(info.rid, ()):
            role = B.parse_tag(e)[1] or ""
            if role.startswith("dwv_") or role == "base_wall":
                p = B.element_point(e)
                if p is not None and info.distance(p) < 240.0:
                    ids.append(e.Id)
    seen, out = set(), []
    for i in ids:
        if B.eid_val(i) not in seen and doc.GetElement(i) is not None:
            seen.add(B.eid_val(i))
            out.append(i)
    return out, notes


def _standing(doc, info, inside=False):
    """Ids of your own elements standing in the room that do not ride with a wall around it. inside: also those
    the restroom knows as yours or that are in its (old-style) group - they are to be handled one by one."""
    items, _doors = RS.candidates(doc, *info.extent(), phase=info.phase)
    out = []
    for f in RS.measure(items, info.rm_frame(), info.W, info.D):
        e = doc.GetElement(MS.eid(f.elem_id))
        if f.outside:
            continue
        if e.Id in info.ids and not (inside and (f.rid is None or (f.rec or {}).get("own"))):
            continue
        if e.GroupId != ElementId.InvalidElementId and not (inside and e.Id in info.ids):
            continue
        host = getattr(e, "Host", None)
        if isinstance(host, Wall) and not is_finish(host):
            continue
        out.append(e.Id)
    return out


def _free(doc, infos):
    """A restroom you put in a group of your own cannot be rebuilt inside it."""
    for inf in infos:
        for i in (inf.member_ids if inf.grp is None else ()):
            e = doc.GetElement(i)
            if e is not None and e.GroupId != ElementId.InvalidElementId:
                g = _top_group(doc, e)
                raise Exception(u"{0} is inside your group '{1}'. Ungroup it, then update.".format(
                    inf.name, B.elem_name(doc.GetElement(g.GetTypeId()))))


def _move(doc, ids, vec):
    ids = [i for i in ids if doc.GetElement(i) is not None]
    if ids and vec.GetLength() > 1e-6:
        ElementTransformUtils.MoveElements(doc, List[ElementId](ids), vec)


class _Job(object):
    """One restroom being rebuilt. keep: {key: element id} that stays; copies: ids of tool items you copied in
    it (yours from then on)."""

    def __init__(self, inf, rid, keep, own_keys, copies):
        self.inf, self.rid, self.own_keys, self.copies = inf, rid, set(own_keys), list(copies)
        self.keep = dict((k, MS.eid(i) if not isinstance(i, ElementId) else i) for k, i in keep.items())
        self.standing = []              # ids of your elements standing in it


def update(doc, sel, lay, opts, fams, calc, settings, all_copies=True, move_walls=True, door_symbol=None,
           level_fallback=None, keep=None, own=()):
    """Rebuild the selected restroom (and those built alike) for layout `lay`. Opens its own transaction.

    keep: {item key: element id} of items that stay as they are (modelscene.review): yours, and those you changed
    that pass the rules. They only move with their wall when the size changes. own: the keys among them that are
    your own elements, not the tool's."""
    keep, own = dict(keep or {}), set(own)
    notes = []
    infos = all_infos(doc, level_fallback)
    sel = [i for i in infos if i.gid == sel.gid][0]
    same = alike(sel, infos)
    targets = [sel] + [i for i in same if i.gid != sel.gid] if all_copies else [sel]
    upd_ids = set(i.gid for i in targets)
    _free(doc, targets)

    t_new = opts.wall_finish.thickness
    grow = dict((i.gid, (lay.W + 2.0 * t_new - i.box()[0], lay.D + 2.0 * t_new - i.box()[1])) for i in targets)
    dU, dV = grow[sel.gid]
    # One plan per wet-wall line that holds an updated room (copies can sit in other rows).
    plans, covered = [], set()
    if move_walls:
        for inf in targets:
            if inf.gid in covered:
                continue
            pl = plan_row(doc, inf, upd_ids, grow, infos)
            covered |= set(b["info"].gid for b in pl["boxes"])
            plans.append(pl)

    taken = dict((i.rid, i.gid) for i in infos if i.rid and i.gid not in upd_ids)
    jobs = []
    for inf in targets:
        rid = inf.rid if inf.rid and inf.rid not in taken else B.new_rid()       # copies get an ID of their own
        taken[rid] = inf.gid
        rd = MS.read(doc, inf)
        copies = [MS.eid(f.elem_id) for f in rd.extra if f.rid is not None and f.rid == inf.rid]
        if inf.gid == sel.gid:
            jobs.append(_Job(inf, rid, keep, own, copies))
            continue
        # the rooms updated along follow the edited one; only your own elements there stay
        rv = MS.review(rd, inf, lay.cfg, lay.door)
        jobs.append(_Job(inf, rid, dict((k, i) for k, i in rv["keep"].items() if k in rd.mine), rd.mine, copies))
        lost = sorted(k for k in rd.changed if k not in rd.mine)
        if lost:
            notes.append(u"{0}: what you changed there now matches the edited room ({1}).".format(
                inf.name, u", ".join(lost)))
    others = [i for i in same if i.gid not in upd_ids]
    design = sel.design if (sel.grp is None and not others) else jobs[0].rid

    kit = CL.get_kit(doc, notes) if opts.clearances else None
    tx = Transaction(doc, "ODI ADA Restroom - update")
    tx.Start()
    try:
        TR.ensure(doc, notes)
        # Doors and rooms are found in the old geometry, before anything moves.
        doors = dict((i.gid, _doors_for(doc, i)) for i in infos)
        door_syms = dict((B.eid_val(d.Id), d.Symbol) for ds in doors.values() for d in ds)
        door_ids = dict((gid, [B.eid_val(d.Id) for d in ds]) for gid, ds in doors.items())
        rooms = dict((i.gid, _rooms_for(doc, i)) for i in infos)
        for job in jobs:
            job.standing = _standing(doc, job.inf, inside=True)
        CL.refresh(doc)                 # zones of a restroom you moved come along first
        doc.Regenerate()
        dets = _clearances_by_room(doc, infos)

        # 1. New frame origin for every room in the affected rows.
        new_origin = {}
        moved = []
        wall_moves = {}
        for pl in plans:
            ax = pl["A"]
            for b in pl["boxes"]:
                inf = b["info"]
                a_old = _dot(inf.frame[0].Subtract(pl["o"]), ax) / IN
                a_new = EM.new_origin_along(b["a0"], b["a1"], b.get("shift", 0.0), b["grow"], b["mirrored"])
                delta = ax.Multiply((a_new - a_old) * IN)
                new_origin[inf.gid] = inf.frame[0].Add(delta)
                if not b["updated"] and abs(a_new - a_old) > 0.01:
                    moved.append((inf, delta, ax))
            for w, mv in pl["walls"]:
                wall_moves.setdefault(w.Id, (w, mv))
        for inf in targets:
            new_origin.setdefault(inf.gid, inf.frame[0])

        # 2. Walls, rooms after the edited ones, their doors and Room elements.
        along = dict((inf.gid, _standing(doc, inf)) for inf, _d, _a in moved)
        for w, mv in wall_moves.values():
            try:
                ElementTransformUtils.MoveElement(doc, w.Id, mv)
            except Exception as ex:
                notes.append(u"Wall {0} not moved: {1}".format(B.eid_val(w.Id), ex))
        for pl in plans:
            for n in pl["notes"]:
                if n not in notes:
                    notes.append(n)
        if wall_moves:
            notes.append(u"Moved {0} wall(s) to fit the new size.".format(len(wall_moves)))
        for inf, delta, ax in moved:
            _move(doc, ([inf.gid] if inf.grp is not None else inf.member_ids) + along[inf.gid], delta)
            for dr in doors.get(inf.gid, []):
                crv = getattr(dr.Host.Location, "Curve", None)
                if isinstance(crv, Line) and abs(_dot(crv.Direction, ax)) > 0.98:
                    ElementTransformUtils.MoveElement(doc, dr.Id, delta)     # door in a wall along the row
            for rm in rooms.get(inf.gid, []):
                ElementTransformUtils.MoveElement(doc, rm.Id, delta)
            for i in dets[inf.gid]:
                ElementTransformUtils.MoveElement(doc, i, delta)
        if moved:
            notes.append(u"Shifted {0} neighbouring restroom(s) along the row.".format(len(moved)))
        doc.Regenerate()

        # 3. Every room: drop what the tool placed, keep yours, build anew.
        was_group = sel.grp is not None
        if was_group:                   # groups of earlier versions become plain elements
            gt = sel.gt.Id
            for inf in targets:
                inf.member_ids = list(inf.grp.UngroupMembers())
            doc.Regenerate()
            _drop_group_type(doc, gt, notes)
            notes.append(u"The restroom is no longer a group: its elements carry its ODI Restroom ID instead.")
        placed = []
        for job in jobs:
            fr = B.RoomFrame(new_origin[job.inf.gid], job.inf.frame[1], job.inf.frame[2], job.inf.level, t_new)
            pr = _rebuild(doc, job, fr, lay, opts, fams, calc, dets[job.inf.gid], notes,
                          (jobs[0], placed[0]) if placed else None)
            B.store_settings(doc, pr, lay, settings, design)
            placed.append(pr)
        if others:
            notes.append(u"{0} other restroom(s) built alike keep the old layout.".format(len(others)))

        # 4. Doors and Room elements of the updated rooms.
        done_doors = set()
        for job, pr in zip(jobs, placed):
            inf, fr2 = job.inf, pr.fr
            label = inf.name if len(targets) > 1 else u"Door"
            all_drs = doors.get(inf.gid, [])
            all_ids = door_ids.get(inf.gid, [])
            # A door in a wall shared by two rooms (side-wall door between rooms of a row) belongs to the
            # first room; the other one gets its own door of the same type where its layout puts it.
            drs = [d for d, i in zip(all_drs, all_ids) if i not in done_doors and d.IsValidObject]
            sym = door_symbol
            if all_drs and not drs:
                sym = door_syms.get(all_ids[0]) or door_symbol
                notes.append(u"{0}: its door was shared with the next room (it opened from one room into the other); "
                             u"it gets a door of its own.".format(label))
            if len(drs) > 1:
                notes.append(u"{0}: {1} doors found in its walls - only the first was adjusted.".format(label, len(drs)))
            if drs or sym is not None:
                try:
                    nd = set_door(doc, drs[0] if drs else None, sym, lay, fr2, inf.level, notes, label,
                                  phase=inf.phase)
                    for i in [i for d, i in zip(all_drs, all_ids) if drs and d is drs[0]]:
                        done_doors.add(i)
                    if nd is not None:
                        done_doors.add(B.eid_val(nd.Id))
                        B.tag(nd, job.rid, "door")
                except Exception as ex:
                    notes.append(u"{0}: door not adjusted ({1}).".format(label, ex))
            c = fr2.pt(lay.W / 2.0, lay.D / 2.0)
            for rm in rooms.get(inf.gid, []):
                cur = rm.Location.Point
                ElementTransformUtils.MoveElement(doc, rm.Id, XYZ(c.X - cur.X, c.Y - cur.Y, 0.0))
                B.tag(rm, job.rid, "room")
                try:
                    p = rm.get_Parameter(BuiltInParameter.ROOM_UPPER_OFFSET)
                    if p is not None and not p.IsReadOnly:
                        p.Set(opts.ceiling_h * IN)
                except Exception:
                    pass
        _retag(doc, jobs)
        doc.Regenerate()
        room_ids = []
        for inf in targets:
            for rm in rooms.get(inf.gid, []):
                if rm.IsValidObject:
                    room_ids.append(rm.Id)
                    if rm.Area <= 1e-6:
                        notes.append(u"Room {0} is no longer enclosed - check its bounding walls.".format(
                            B.eid_val(rm.Id)))
        if kit is not None:
            for lv in dict((B.eid_val(i.level.Id), i.level) for i in targets).values():
                B.place_clearances(doc, kit, lay, [p for p in placed if p.fr.level.Id == lv.Id], lv, t_new, notes)
        CL.refresh(doc)                 # neighbours shifted along the row
        tx.Commit()
    except Exception:
        if tx.GetStatus() == TransactionStatus.Started:
            tx.RollBack()
        raise
    return {"rid": jobs[0].rid, "restrooms": [p.gid for p in placed], "name": B.room_label(lay, jobs[0].rid),
            "rooms": room_ids, "notes": notes, "dU": dU, "dV": dV}


def _drop_group_type(doc, gt, notes):
    """Remove the group type once no restroom uses it (UngroupMembers leaves an empty Group behind)."""
    try:
        if not [g for g in type_instances(doc, gt) if g.GetMemberIds().Count]:
            for g in type_instances(doc, gt):
                doc.Delete(g.Id)
            if doc.GetElement(gt) is not None:
                doc.Delete(gt)
    except Exception as ex:
        notes.append(u"Old group type not removed: {0}".format(ex))


def _retag(doc, jobs):
    """Base walls and drains that an earlier version tagged in Comments get the parameters."""
    ids = dict((j.inf.rid, j.rid) for j in reversed(jobs))
    for rid, els in _tagged(doc).items():
        for e in els if rid in ids else ():
            role = B.parse_tag(e)[1] or ""
            if (role == "base_wall" or role.startswith("dwv_")) and not PA.get_text(e, PA.RESTROOM_ID):
                B.tag(e, ids[rid], role)


def _rebuild(doc, job, fr, lay, opts, fams, calc, old_zones, notes, first):
    """Rebuild one restroom's contents in frame fr. first: (job, Placed) of the edited room when this is one
    updated along with it. Returns Placed."""
    inf, keep = job.inf, job.keep
    fr_old = inf.room_frame()
    walls = B.same_finish(doc, lay, fr, opts, inf.member_ids)
    wall_ids = [w.Id for ws in (walls or {}).values() for w in ws]
    stay = set(B.eid_val(i) for i in list(keep.values()) + job.copies + wall_ids)
    mine = dict((B.eid_val(i), i) for i in job.standing + job.copies)
    names = dict((v, B.elem_name(doc.GetElement(i))) for v, i in mine.items())

    to_del = List[ElementId]()
    for i in inf.member_ids:
        e = doc.GetElement(i)
        if e is None or B.eid_val(i) in stay:
            continue
        if B.parse_tag(e)[1] is not None:
            if not (TR.record(e) or {}).get("own"):
                to_del.Add(i)
        elif isinstance(e, ReferencePlane) and inf.grp is not None:
            to_del.Add(i)
    for i in old_zones:
        if doc.GetElement(i) is not None:
            to_del.Add(i)
    if to_del.Count:
        doc.Delete(to_del)                              # takes the floor / ceiling sketches with it
    doc.Regenerate()

    # Yours move with the room's corner; what was mounted on a wall that had to be rebuilt may be gone.
    shift = fr.pt(0.0, 0.0).Subtract(fr_old.pt(0.0, 0.0))
    for v, i in mine.items():
        if doc.GetElement(i) is None and v not in set(B.eid_val(x) for x in keep.values()):
            notes.append(u"{0}: {1} went with the finish wall it was mounted on.".format(inf.name, names[v]))
    _move(doc, [i for v, i in mine.items() if i not in keep.values()], shift)
    for i in job.copies:
        e = doc.GetElement(i)
        if e is not None:
            role = B.parse_tag(e)[1]
            B.tag(e, job.rid, role, own=True)
            TR.set_record(e, {"own": True, "id": job.rid, "role": role})
    kept = {}
    for key, i in keep.items():
        e = doc.GetElement(i)
        if e is None:
            notes.append(u"{0}: your {1} was mounted on a wall that had to be rebuilt - the tool placed one.".format(
                inf.name, key))
            continue
        yours = key in job.own_keys
        rec = TR.record(e) or {}
        what = rec.get("mine") or _what(e, rec, inf) or u"changed by you"
        _move(doc, [i], _kept_move(lay.item(key), lay, inf, fr_old, fr) or shift)
        B.tag(e, job.rid, key, own=yours)
        TR.set_record(e, {"own": True, "id": job.rid, "role": key} if yours else
                      dict(rec, id=job.rid, role=key, mine=what))
        kept[key] = i

    if first is not None:                               # the edited room's changed items, the same way here
        job0, pr0 = first
        for key, i in job0.keep.items():
            if key in kept or key in job0.own_keys or doc.GetElement(i) is None:
                continue
            try:
                e = doc.GetElement(B.copy_to(doc, [i], (pr0.fr.origin, pr0.fr.U, pr0.fr.V),
                                             (fr.origin, fr.U, fr.V))[0])
                B.tag(e, job.rid, key)
                TR.set_record(e, dict(TR.record(e) or {}, id=job.rid, role=key))
                kept[key] = e.Id
            except Exception as ex:
                notes.append(u"{0}: your {1} could not be copied here ({2}); the tool placed one.".format(
                    inf.name, key, ex))

    opts.keep, opts.finish_walls = set(kept), walls
    new = []
    try:
        for i in wall_ids:
            w = doc.GetElement(i)
            B.tag(w, job.rid, B.parse_tag(w)[1])
        ids = B.build_room(doc, lay, fr, opts, fams, calc, job.rid, new)
    finally:
        opts.keep, opts.finish_walls = set(), None
    notes.extend(n for n in new if n not in notes)
    if kept and first is None:
        notes.append(u"Kept as you have them: {0}.".format(u", ".join(sorted(kept))))
    return B.Placed(job.rid, fr, ids + list(kept.values()))


def _kept_move(it, lay, inf, fr_old, fr):
    """How far a kept wall item goes when the room's size changes: it stays the same way on its wall."""
    if it is None or it.wall is None:
        return None
    pin = lay.cfg.pins.get(it.key) or {}
    was = pin.get("along", it.along)
    if pin.get("from_hi"):
        was = L.wall_length(it.wall, inf.W, inf.D) - was
    a = L.wall_point(it.wall, was, 0.0, inf.W, inf.D)
    b = L.wall_point(it.wall, it.along, 0.0, lay.W, lay.D)
    p0, p1 = fr_old.pt(a[0], a[1]), fr.pt(b[0], b[1])
    return XYZ(p1.X - p0.X, p1.Y - p0.Y, 0.0)


def _what(e, rec, inf):
    fr = inf.placed_frame()
    sym = getattr(e, "Symbol", None)
    return EM.change(rec, B.frame_coords(fr, B.element_point(e)), B.direction(e, fr),
                     sym.FamilyName if sym is not None else None, B.elem_name(sym) if sym is not None else None)
