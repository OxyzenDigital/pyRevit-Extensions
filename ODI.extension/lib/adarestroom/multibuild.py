# -*- coding: utf-8 -*-
"""Put a multi-stall room (multistall.MultiLayout) in the model: base walls and the entry door when asked, the
fixtures, the toilet partitions (panels, pilasters, stall doors, urinal screens: ODI - Toilet Partition), the grab
bars, a Room, and the frame markers holding the settings. Fixtures are tagged with their plumbing role (wc, lav,
urinal), so the DWV and water networks (dwv.py, supply.py) serve them like the single-user rooms'. Everything is
tagged with the room's ID, so Select Unit finds it."""

from Autodesk.Revit.DB import BuiltInParameter, Transaction, TransactionStatus, XYZ
from Autodesk.Revit.DB.Structure import StructuralType

from adarestroom import builder as B
from adarestroom import families as FM
from adarestroom import layout as L
from adarestroom import multistall as M
from adarestroom import track as TR

IN = B.IN
ROLE = {"wc": "wc", "urinal": "urinal", "lav": "lav"}


def needed_families(lay):
    return sorted(set(it.family for it in lay.items if it.family))


def _role(it):
    for k in ("wc", "urinal", "lav"):
        if it.key.endswith("_" + k) or it.key.startswith(k):
            return k
    return it.key


def _partition(doc, sym, fr, it, notes):
    """A partition piece: centred on (u, v), Width = its length along `dir`."""
    pt = fr.pt(it.u, it.v)
    inst = B.place_point_family(doc, sym, pt, fr.level)
    along = fr.vec(1.0, 0.0) if it.dir == "u" else fr.vec(0.0, 1.0)
    B.rotate_to(doc, inst, pt, XYZ(along.Y, -along.X, 0.0).Negate())     # local X along `along`
    B.set_param(inst, "Width", it.length * IN)
    if it.kind == "screen":
        B.set_param(inst, "Bottom", 12.0 * IN)
        B.set_param(inst, "Height", 48.0 * IN)
    else:
        B.set_param(inst, "Bottom", M.OFF_FLOOR * IN)
        B.set_param(inst, "Height", M.PART_H * IN)
    return inst


def _face_door(doc, inst, fr, d):
    """Swing the entry door into the room (or out) with its hinge at the state's end of the opening. Revit doors
    swing toward FacingOrientation; HandOrientation points toward the hinge (as builder.py reads them)."""
    try:
        doc.Regenerate()
        n = fr.vec(*L.wall_normal(d["wall"]))          # into the room
        want_in = d["swing"] == "in"
        if (inst.FacingOrientation.DotProduct(n) > 0) != want_in:
            inst.flipFacing()
        # hinge end: "hi" = the end where `along` grows; the hand flips when the door is the wrong way
        along = {"back": (1.0, 0.0), "front": (1.0, 0.0), "left": (0.0, 1.0), "right": (0.0, 1.0)}[d["wall"]]
        a = fr.vec(*along)
        hinge_hi = inst.HandOrientation.DotProduct(a) > 0      # HandOrientation points toward the hinge (builder)
        if hinge_hi != (d["hinge"] == "hi"):
            inst.flipHand()
    except Exception:
        pass


def _place_door(doc, fr, lay, walls, bt, keep, notes, sym):
    if sym is None or lay.door is None or not walls:
        return
    try:
        if not sym.IsActive:
            sym.Activate()
            doc.Regenerate()
        d = lay.door
        pt = fr.pt(*L.wall_point(d["wall"], d["along"], -(fr.t + bt / 2.0), lay.W, lay.D))
        inst = doc.Create.NewFamilyInstance(pt, sym, walls[d["wall"]], fr.level, StructuralType.NonStructural)
        _face_door(doc, inst, fr, d)
        B.fit_door_instance(inst, d["leaf"], notes)
        keep(inst, "door")
    except Exception as ex:
        notes.append(u"Entry door not placed: {0}".format(ex))


def _place_items(doc, fr, lay, opts, fams, keep, notes):
    """The fixtures, partitions and grab bars."""
    W, D = lay.W, lay.D
    part_sym = B._first_symbol(doc, fams, FM.PARTITION)
    for it in lay.items:
        if it.family == FM.PARTITION:
            if part_sym is None:
                continue
            try:
                keep(_partition(doc, part_sym, fr, it, notes), it.key)
            except Exception as ex:
                notes.append(u"{0} not placed: {1}".format(it.key, ex))
            continue
        sym = B._first_symbol(doc, fams, it.family) if it.family else None
        if sym is None:
            notes.append(u"Missing family: {0}".format(it.family))
            continue
        if it.wall is not None:
            pt, n = B.item_spot(fr, it, W, D, opts)
        else:                                   # on a partition: faces into the stall
            pt = fr.pt(it.u, it.v)
            stall = [s for s in lay.stalls if s["u0"] - 1.0 <= it.u <= s["u1"] + 1.0]
            mid = (stall[0]["u0"] + stall[0]["u1"]) / 2.0 if stall else it.u
            n = fr.vec(1.0 if it.u < mid else -1.0, 0.0)
        inst = B.place_point_family(doc, sym, pt, fr.level)
        B.rotate_to(doc, inst, pt, n)
        if it.z1 > it.z0 and it.plane in ("wall", "floor") and _role(it) not in ROLE:
            B.set_param(inst, "Mounting Height", it.z0 * IN)
        if getattr(it, "length", None) and "grab" in it.key:
            B.set_param(inst, "Length", it.length * IN)
        elif "grab" in it.key:
            B.set_param(inst, "Length", it.width * IN)
        keep(inst, ROLE.get(_role(it), it.key))      # wc / lav / urinal: what the pipe networks look for
        TR.set_record(inst, {"key": it.key})          # which one (multiread reads the room back by it)


def _settings(settings, lay, t_in, rid):
    st = dict(settings or {})
    st.update({"multi": True, "W": lay.W, "D": lay.D, "t": t_in, "rid": rid, "design": rid, "sex": lay.sex,
               "counts": [lay.counts.wc, lay.counts.urinals, lay.counts.lav, lay.counts.ambulatory],
               "state": lay.state})
    return st


def build_in_room(doc, lay, sp, opts, fams, settings=None):
    """Build in an existing room (roomscene.read_space): its walls and door stay, and they and the Room get the restroom's
    ID; a door is added when there is none. On the wall faces that are there: no finish walls are added."""
    import copy
    opts = copy.copy(opts)
    opts.base_walls, opts.rooms, opts.wall_finish = False, False, None
    R, Y, a = sp["R"], sp["Y"], sp["a"]
    origin = XYZ(a.X, a.Y, 0.0) + Y.Multiply(lay.D * IN)
    return build(doc, lay, origin, R, Y.Negate(), sp["level"], opts, fams, settings, sp)


def build_pair(doc, lay, other, axis, gap, frame, level, opts, fams, settings=None, settings2=None):
    """Two rooms, the second the first one's mirror neighbour (multipair). Returns build()'s dict for both, rid2 the
    second one's ID."""
    from adarestroom import multipair as MP
    o, U, V = frame
    t_in = opts.wall_finish.thickness if opts.wall_finish is not None else 0.0
    one = build(doc, lay, o, U, V, level, opts, fams, settings)
    du, dv, su, sv = MP.frame(axis, gap, lay.W, other.W, t_in)
    two = build(doc, other, o + U.Multiply(du * IN) + V.Multiply(dv * IN), U.Multiply(su), V.Multiply(sv), level, opts, fams,
                settings2, shared=() if axis == "back" else (axis,))
    out = dict((k, one[k] + two[k]) for k in ("ids", "restrooms", "notes", "rooms"))
    out.update(rid=one["rid"], rid2=two["rid"])
    return out


def build(doc, lay, origin, u_vec, v_vec, level, opts, fams, settings=None, sp=None, shared=()):
    """Own transaction. sp: see build_in_room. shared: base walls another room has built already. opts: builder.BuildOptions (base_walls, base_wall_type, door_symbol, rooms, wall_finish).
    Returns {rid, ids, restrooms: [marker id], notes}."""
    notes = []
    t_in = opts.wall_finish.thickness if opts.wall_finish is not None else 0.0
    fr = B.RoomFrame(origin, u_vec, v_vec, level, t_in)
    rid = B.new_rid()
    ids = []

    def keep(e, role):
        if e is not None:
            B.tag(e, rid, role)
            ids.append(e.Id)
        return e

    tx = Transaction(doc, "ODI multi-stall restroom")
    tx.Start()
    try:
        TR.ensure(doc, notes)
        marks = B.add_frame_markers(doc, fr, rid)
        ids += [m.Id for m in marks]
        W, D = lay.W, lay.D
        # base walls round the room and the entry door
        if opts.base_walls and opts.base_wall_type is not None:
            bt = opts.base_wall_type.Width / IN
            h = opts.ceiling_h + 12.0
            t = fr.t
            c = [(-t - bt / 2.0, -t - bt / 2.0), (W + t + bt / 2.0, -t - bt / 2.0),
                 (W + t + bt / 2.0, D + t + bt / 2.0), (-t - bt / 2.0, D + t + bt / 2.0)]
            walls = {}
            for name, (a, b) in zip(("back", "right", "front", "left"), zip(c, c[1:] + c[:1])):
                if name in shared:
                    continue
                walls[name] = keep(B.make_wall(doc, fr, fr.pt(*a), fr.pt(*b), opts.base_wall_type.Id, h),
                                   "base_wall_" + name)
            _place_door(doc, fr, lay, walls, bt, keep, notes, opts.door_symbol)
        rooms = []
        if sp is not None:
            door, room = doc.GetElement(sp["door_id"]) if sp["door_id"] is not None else None, doc.GetElement(sp["room"])
            if door is not None:
                keep(door, "door")
            else:
                wall = doc.GetElement(sp["wall"])
                _place_door(doc, fr, lay, {"front": wall}, wall.Width / IN, keep, notes, opts.door_symbol)
            keep(room, "room")
            rooms.append(room.Id)
        doc.Regenerate()
        _place_items(doc, fr, lay, opts, fams, keep, notes)
        if opts.rooms:
            doc.Regenerate()
            from Autodesk.Revit.DB import UV
            c = fr.pt(W / 2.0, D / 2.0)
            try:
                room = doc.Create.NewRoom(level, UV(c.X, c.Y))
                doc.Regenerate()
                if room.Area > 1e-6:
                    room.get_Parameter(BuiltInParameter.ROOM_NAME).Set(
                        u"{0}'S RESTROOM".format(lay.sex.upper()) if lay.sex else u"RESTROOM")
                    keep(room, "room")
                    rooms.append(room.Id)
                else:
                    doc.Delete(room.Id)
                    notes.append(u"Room not placed: no enclosing walls (turn on base walls).")
            except Exception as ex:
                notes.append(u"Room not placed: {0}".format(ex))
        TR.set_record(marks[0], {"role": B.FRAME_U, "id": rid, "settings": _settings(settings, lay, t_in, rid)})
        tx.Commit()
    except Exception:
        if tx.GetStatus() == TransactionStatus.Started:
            tx.RollBack()
        raise
    return {"rid": rid, "ids": ids, "restrooms": [marks[0].Id], "notes": notes, "rooms": rooms}


def frame_of(doc, info):
    """(origin, U, V) of a placed multi-stall room from its frame markers (as build() put them); else info.frame."""
    for pu, pv in B.markers(doc).get(info.rid, ()):
        if pv is not None:
            return B.marker_frame(pu, pv)
    return info.frame


def members(doc, rid):
    """Everything tagged with the restroom's ID (its entry door included)."""
    from adarestroom import edit as E
    return E._tagged(doc).get(rid, [])


STAYS = ("base_wall_back", "base_wall_right", "base_wall_front", "base_wall_left", "room")


def update(doc, info, lay, opts, fams, settings=None, door_symbol=None):
    """Rebuild a placed multi-stall room (edit.Info) for the edited arrangement `lay`, in place, with its ID. Its
    base walls and Room stay; the fixtures, partitions, grab bars, entry door and markers are placed again. The
    drains and water are rebuilt after (dwv). Own transaction. Returns build()'s dict."""
    from Autodesk.Revit.DB import FamilyInstance, ReferencePlane
    notes = []
    rid = info.rid
    o, U, V = frame_of(doc, info)
    t_in = float((info.settings or {}).get("t", info.t or 0.0))
    fr = B.RoomFrame(o, U, V, info.level, t_in)
    ids = []

    def keep(e, role):
        if e is not None:
            B.tag(e, rid, role)
            ids.append(e.Id)
        return e

    tx = Transaction(doc, "ODI multi-stall restroom - update")
    tx.Start()
    try:
        TR.ensure(doc, notes)
        walls, gone, door_sym, rooms, carry = {}, [], None, [], {}
        for e in members(doc, rid):
            role = B.parse_tag(e)[1]
            if role == B.FRAME_U:
                old = TR.record(e) or {}
                carry = dict((k, old[k]) for k in TR.CARRY if k in old)
            if role in STAYS:
                if role == "room":
                    rooms.append(e.Id)
                else:
                    walls[role[len("base_wall_"):]] = e
                ids.append(e.Id)
            elif role == "door" and lay.state.get("in_room"):
                ids.append(e.Id)                    # the room's own door, or the one hung in its wall: it stays
            elif isinstance(e, (FamilyInstance, ReferencePlane)):
                if role == "door":
                    door_sym = e.Symbol
                gone.append(e.Id)
        for i in gone:
            try:
                doc.Delete(i)
            except Exception:
                pass
        doc.Regenerate()
        marks = B.add_frame_markers(doc, fr, rid)
        ids += [m.Id for m in marks]
        bt = walls["back"].Width / IN if "back" in walls else 0.0
        if not lay.state.get("in_room"):
            _place_door(doc, fr, lay, walls, bt, keep, notes, door_symbol or door_sym)
        doc.Regenerate()
        _place_items(doc, fr, lay, opts, fams, keep, notes)
        st = _settings(settings, lay, t_in, rid)
        st["design"] = info.design or rid
        rec = {"role": B.FRAME_U, "id": rid, "settings": st}
        rec.update(carry)
        TR.set_record(marks[0], rec)
        tx.Commit()
    except Exception:
        if tx.GetStatus() == TransactionStatus.Started:
            tx.RollBack()
        raise
    return {"rid": rid, "ids": ids, "restrooms": [marks[0].Id], "notes": notes, "rooms": rooms}
