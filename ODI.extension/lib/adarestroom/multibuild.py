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


def build(doc, lay, origin, u_vec, v_vec, level, opts, fams, settings=None):
    """Own transaction. opts: builder.BuildOptions (base_walls, base_wall_type, door_symbol, rooms, wall_finish).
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
                walls[name] = keep(B.make_wall(doc, fr, fr.pt(*a), fr.pt(*b), opts.base_wall_type.Id, h),
                                   "base_wall_" + name)
            sym = opts.door_symbol
            if sym is not None:
                try:
                    if not sym.IsActive:
                        sym.Activate()
                        doc.Regenerate()
                    d = lay.door
                    pt = fr.pt(*L.wall_point(d["wall"], d["along"], -(t + bt / 2.0), W, D))
                    inst = doc.Create.NewFamilyInstance(pt, sym, walls[d["wall"]], level, StructuralType.NonStructural)
                    _face_door(doc, inst, fr, d)
                    B.fit_door_instance(inst, d["leaf"], notes)
                    keep(inst, "door")
                except Exception as ex:
                    notes.append(u"Entry door not placed: {0}".format(ex))
        doc.Regenerate()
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
        rooms = []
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
        st = dict(settings or {})
        st.update({"multi": True, "W": W, "D": D, "t": t_in, "rid": rid, "design": rid, "sex": lay.sex,
                   "counts": [lay.counts.wc, lay.counts.urinals, lay.counts.lav, lay.counts.ambulatory],
                   "state": lay.state})
        TR.set_record(marks[0], {"role": B.FRAME_U, "id": rid, "settings": st})
        tx.Commit()
    except Exception:
        if tx.GetStatus() == TransactionStatus.Started:
            tx.RollBack()
        raise
    return {"rid": rid, "ids": ids, "restrooms": [marks[0].Id], "notes": notes, "rooms": rooms}
