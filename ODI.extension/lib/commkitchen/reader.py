# -*- coding: utf-8 -*-
"""Read a kitchen Room back from the model into a sprites.Scene (Kitchen Check). (Revit / IronPython.)

The room's outline gives the frame: its longest boundary edge sets the axes, and the frame is turned so the
wall the hood stands on is the back wall (v = 0) - or, with no hood, so the door is on the front wall.
Every family instance in the room (pull stations up to 25 ft outside it, the buried interceptor and roof units
up to 50 ft) is recognized by its 'ODI Item Key'
parameter (written by the build; type it on your own families), else by name (ODI families first, then keywords
like 'fryer', 'hand sink', '3 comp'), measured from its real geometry
in the room frame, and snapped to the wall it stands against. Unrecognized items are listed.
"""

import math

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    ElementId,
    FamilyInstance,
    FilteredElementCollector,
    GeometryInstance,
    Options,
    SpatialElementBoundaryOptions,
    Solid,
    Wall,
    XYZ,
)
from Autodesk.Revit.DB.Architecture import Room

from commkitchen import builder as B
from commkitchen import catalog as C
from commkitchen import sprites as S
from odishared import clearance as CL
from odishared import follow as FW
from odishared import params as P

IN = 1.0 / 12.0
MEP_PARTS = (u"ODI - CK P-Trap",)               # piping devices the MEP build places: not kitchen items
CATS = (BuiltInCategory.OST_SpecialityEquipment, BuiltInCategory.OST_PlumbingFixtures,
        BuiltInCategory.OST_MechanicalEquipment, BuiltInCategory.OST_FireAlarmDevices,
        BuiltInCategory.OST_DuctTerminal, BuiltInCategory.OST_GenericModel, BuiltInCategory.OST_ElectricalFixtures,
        BuiltInCategory.OST_Furniture, BuiltInCategory.OST_Casework, BuiltInCategory.OST_PipeAccessory,
        BuiltInCategory.OST_FireProtection if hasattr(BuiltInCategory, "OST_FireProtection") else
        BuiltInCategory.OST_GenericModel)
for _n in ("OST_FoodServiceEquipment", "OST_LightingFixtures", "OST_LightingDevices"):
    if hasattr(BuiltInCategory, _n):
        CATS = CATS + (getattr(BuiltInCategory, _n),)


def selected_room(doc, uidoc):
    """The Room selected, or the room an element of the selection stands in."""
    for i in uidoc.Selection.GetElementIds():
        e = doc.GetElement(i)
        if isinstance(e, Room):
            return e
    for i in uidoc.Selection.GetElementIds():
        e = doc.GetElement(i)
        bb = e.get_BoundingBox(None) if e is not None else None
        if bb is None:
            continue
        c = XYZ((bb.Min.X + bb.Max.X) / 2.0, (bb.Min.Y + bb.Max.Y) / 2.0, bb.Min.Z)
        try:
            r = doc.GetRoomAtPoint(XYZ(c.X, c.Y, c.Z + 1.0))
        except Exception:
            r = None
        if r is not None:
            return r
    return None


def boundary_points(room):
    opt = SpatialElementBoundaryOptions()
    loops = room.GetBoundarySegments(opt)
    pts, best = [], None
    for loop in loops or []:
        for seg in loop:
            c = seg.GetCurve()
            a, b = c.GetEndPoint(0), c.GetEndPoint(1)
            pts += [a, b]
            ln = a.DistanceTo(b)
            if best is None or ln > best[0]:
                best = (ln, a, b)
        break                                   # outer loop only
    return pts, best


def _geom_points(elem):
    opt = Options()
    out = []

    def walk(geo):
        for g in geo:
            if isinstance(g, GeometryInstance):
                walk(g.GetInstanceGeometry())
            elif isinstance(g, Solid) and g.Volume > 1e-9:
                for e in g.Edges:
                    c = e.AsCurve()
                    out.append(c.GetEndPoint(0))
                    out.append(c.GetEndPoint(1))
    try:
        walk(elem.get_Geometry(opt))
    except Exception:
        pass
    if not out:
        bb = elem.get_BoundingBox(None)
        if bb is not None:
            out = [bb.Min, bb.Max, XYZ(bb.Min.X, bb.Max.Y, bb.Min.Z), XYZ(bb.Max.X, bb.Min.Y, bb.Max.Z)]
    return out


class Found(object):
    def __init__(self, elem, key, name, rect, z0, z1):
        self.elem, self.key, self.name, self.rect, self.z0, self.z1 = elem, key, name, rect, z0, z1
        self.elem_id = B.eid_val(elem.Id)


def _frame(room, level):
    pts, best = boundary_points(room)
    if not pts:
        raise Exception(u"The room has no boundary (is it placed and enclosed?)")
    a, b = best[1], best[2]
    U = XYZ(b.X - a.X, b.Y - a.Y, 0.0).Normalize()
    V = XYZ(-U.Y, U.X, 0.0)
    fr = B.Frame(XYZ(0, 0, 0), U, V, level)
    uv = [fr.to_uv(p) for p in pts]
    u0, v0 = min(x[0] for x in uv), min(x[1] for x in uv)
    u1, v1 = max(x[0] for x in uv), max(x[1] for x in uv)
    return B.Frame(fr.pt(u0, v0), U, V, level), u1 - u0, v1 - v0


def _turn(fr, W, D, quarter):
    """The same rectangle with the back wall on another side (quarter turns counter-clockwise)."""
    for _ in range(quarter % 4):
        # new back wall = old right wall: origin at the old (W, 0) corner, U' = V, V' = -U
        o = fr.pt(W, 0.0)
        fr = B.Frame(XYZ(o.X, o.Y, 0.0), fr.V, XYZ(-fr.U.X, -fr.U.Y, 0.0), fr.level)
        W, D = D, W
    return fr, W, D


def _instances(doc, room, fr, W, D):
    lvl_z = fr.level.Elevation
    found, unknown = [], []
    near_by = fr.around(W, D, 600.0)
    for bic in CATS:
        for e in FilteredElementCollector(doc).OfCategory(bic).OfClass(FamilyInstance).WherePasses(near_by):
            try:
                if e.SuperComponent is not None:
                    continue
            except Exception:
                pass
            if CL.is_zone(e):
                continue                            # clearance zones are drawn from the items, not items
            bb = e.get_BoundingBox(None)
            if bb is None:
                continue
            c = XYZ((bb.Min.X + bb.Max.X) / 2.0, (bb.Min.Y + bb.Max.Y) / 2.0, bb.Min.Z)
            inside = room.IsPointInRoom(XYZ(c.X, c.Y, lvl_z + 1.0))
            try:
                sym = e.Symbol
                name = u"{0} : {1}".format(sym.FamilyName, B.elem_name(sym))
            except Exception:
                name = B.elem_name(e)
            pk = (P.get_text(e, P.ITEM_KEY) or u"").strip()
            if (pk and pk not in C.EQUIP) or name.startswith(MEP_PARTS):
                continue                            # an ODI part that is not an item (trap, zone...)
            key = pk if pk in C.EQUIP else C.recognize(name)
            if not inside:
                cu, cv = fr.to_uv(c)
                eqk = C.EQUIP.get(key) if key else None
                far = eqk is not None and eqk.mount in (C.BURIED, C.ROOF)   # interceptor, roof units
                r_ = 600.0 if far else 300.0
                near = -r_ <= cu <= W + r_ and -r_ <= cv <= D + r_
                if not ((key == "pull_station" or far) and near):
                    continue
            pts = _geom_points(e)
            uv = [fr.to_uv(p) for p in pts]
            rect = (min(x[0] for x in uv), min(x[1] for x in uv), max(x[0] for x in uv), max(x[1] for x in uv))
            z0 = (min(p.Z for p in pts) - lvl_z) / IN
            z1 = (max(p.Z for p in pts) - lvl_z) / IN
            f = Found(e, key, name, rect, z0, z1)
            f.inside = inside
            f.tool = (P.get_text(e, P.ITEM_SOURCE) or u"") == B.SOURCE or \
                (P.get_text(e, "Comments") or u"").startswith(u"ODI Kitchen: ")
            try:
                f.family = e.Symbol.FamilyName
            except Exception:
                f.family = None
            try:
                f.grouped = e.GroupId != ElementId.InvalidElementId
            except Exception:
                f.grouped = False
            f.parent_id = (P.get_text(e, P.ITEM_PARENT) or u"").strip()
            f.offset = FW.parse_offset(P.get_text(e, P.ITEM_OFFSET))
            try:
                by = e.GetTransform().BasisY          # ODI families face local -Y into the room
                f.facing = (-by.DotProduct(fr.U), -by.DotProduct(fr.V))
            except Exception:
                f.facing = None
            (found if key else unknown).append(f)
    doors = []
    for e in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Doors).OfClass(FamilyInstance).WherePasses(near_by):
        if door_side(doc, e, room) is not None:
            doors.append(e)
    return found, unknown, doors


def door_side(doc, e, room):
    """'in' when the door swings into `room`, 'out' when it swings out of it, None if it is not on the room.
    Probes a foot either side of the door along its facing (the leaf swings to the side opposite the facing)."""
    try:
        p = e.Location.Point
        n = e.FacingOrientation
    except Exception:
        return None
    rid = room.Id
    try:
        reach = e.Host.Width / 2.0 + 1.0
    except Exception:
        reach = 1.5
    hits = []
    for s in (1.0, -1.0):
        q = XYZ(p.X + n.X * s * reach, p.Y + n.Y * s * reach, p.Z + 1.0)
        hit = False
        try:
            hit = room.IsPointInRoom(q)
        except Exception:
            hit = False
        if not hit:
            try:
                r = doc.GetRoomAtPoint(q)
                hit = r is not None and r.Id == rid
            except Exception:
                pass
        hits.append(hit)
    if not any(hits):
        return None
    return "out" if hits[0] else "in"


def _snap(f, W, D):
    """(wall, along, y0, w, d) of a measured rect: the wall it stands nearest to."""
    u0, v0, u1, v1 = f.rect
    gaps = {"left": u0, "right": W - u1, "back": v0, "front": D - v1}
    g0 = min(gaps.values())
    near = [k for k in S.WALLS if gaps[k] <= g0 + 3.0]
    wall = min(near, key=lambda k: gaps[k])
    if len(near) > 1:
        fc = getattr(f, "facing", None) if (f.name or "").startswith("ODI - CK") else None
        dots = {}
        if fc is not None:
            for k in near:
                nk = S.wall_normal(k)
                dots[k] = nk[0] * fc[0] + nk[1] * fc[1]
        if dots and max(dots.values()) > 0.7:
            # in a corner: the wall the ODI family faces away from
            wall = max(near, key=lambda k: dots[k])
        else:
            # the wall it is longest along
            wall = max(near, key=lambda k: (u1 - u0) if k in ("back", "front") else (v1 - v0))
    if wall in ("back", "front"):
        return wall, (u0 + u1) / 2.0, max(gaps[wall], 0.0), u1 - u0, v1 - v0
    return wall, (v0 + v1) / 2.0, max(gaps[wall], 0.0), v1 - v0, u1 - u0


def _door(doc, e, fr, W, D, room):
    try:
        p = e.Location.Point
    except Exception:
        return None
    u, v = fr.to_uv(p)
    gaps = {"left": abs(u), "right": abs(W - u), "back": abs(v), "front": abs(D - v)}
    wall = min(gaps, key=lambda k: gaps[k])
    along = u if wall in ("back", "front") else v
    leaf = B.symbol_width_in(e.Symbol) or C.DOOR_LEAF
    swing = door_side(doc, e, room) or "out"
    return S.Door(wall, along, leaf, swing, "lo")


def sides(doc, room, fr, W, D):
    """({wall: wall | open}, wall thickness): what bounds each side of the room - a side with less than half its
    length of wall is open."""
    run = dict((w, 0.0) for w in S.WALLS)
    thick = []
    loops = room.GetBoundarySegments(SpatialElementBoundaryOptions())
    for loop in loops or []:
        for seg in loop:
            e = doc.GetElement(seg.ElementId)
            if not isinstance(e, Wall):
                continue
            c = seg.GetCurve()
            (u0, v0), (u1, v1) = fr.to_uv(c.GetEndPoint(0)), fr.to_uv(c.GetEndPoint(1))
            um, vm = (u0 + u1) / 2.0, (v0 + v1) / 2.0
            if abs(u1 - u0) >= abs(v1 - v0):
                wall, ln = ("back" if vm < D / 2.0 else "front"), abs(u1 - u0)
            else:
                wall, ln = ("left" if um < W / 2.0 else "right"), abs(v1 - v0)
            run[wall] += ln
            try:
                thick.append((ln, e.Width / IN))
            except Exception:
                pass
        break
    out = {}
    for w in S.WALLS:
        if run[w] < 0.5 * S.wall_len(w, W, D):
            out[w] = "open"
    t = max(thick)[1] if thick else 6.0
    return out, t


def ports(elem, fr, eq):
    """The element's own connectors as mep.inst_ports() gives them: [(system, dia, (u, v, z), direction, n)]."""
    from commkitchen import famspecs as FS
    out = []
    try:
        cs = list(elem.MEPModel.ConnectorManager.Connectors)
    except Exception:
        return out
    for n, c in enumerate(cs):
        try:
            dom = str(c.Domain)
            z = c.CoordinateSystem.BasisZ
            o = c.Origin
            if dom == "DomainPiping":
                system, dia = str(c.PipeSystemType), c.Radius * 2.0 / IN
                if eq.gas and system not in ("Sanitary", "DomesticColdWater", "DomesticHotWater", "Vent", "Storm"):
                    system = FS.GAS
            elif dom == "DomainHvac":
                system = str(c.DuctSystemType)
                try:
                    dia = c.Radius * 2.0 / IN
                except Exception:
                    dia = max(c.Width, c.Height) / IN
            elif dom == "DomainElectrical":
                system, dia = FS.POWER, None
            else:
                continue
            u, v = fr.to_uv(o)
            out.append((system, dia, (u, v, (o.Z - fr.level.Elevation) / IN),
                        (z.DotProduct(fr.U), z.DotProduct(fr.V), z.Z), n))
        except Exception:
            continue
    return out


def with_sides(cfg, sd, found_counter=()):
    """A copy of cfg for this room: the sides as they are in the model."""
    from commkitchen import layout as L
    c = L.Config.from_dict(cfg.to_dict())
    c.sides = dict((w, "counter" if w in found_counter else k) for w, k in sd.items() if w != "back")
    for w in found_counter:
        c.sides[w] = "counter"
    return c


class ReadResult(object):
    def __init__(self):
        self.scene = None
        self.frame = None
        self.found = []
        self.unknown = []
        self.room_id = None
        self.room_name = u""
        self.notes = []
        self.strays = []
        self.door_id = None
        self.walls = []


def room_name(room):
    try:
        return u"{0} {1}".format(room.Number or u"",
                                 room.get_Parameter(BuiltInParameter.ROOM_NAME).AsString() or u"").strip()
    except Exception:
        return u"Room"


def read_room(doc, room, cfg):
    from commkitchen import layout as L
    rr = ReadResult()
    rr.room_id = B.eid_val(room.Id)
    rr.room_name = room_name(room)
    rr.walls = [B.eid_val(s.ElementId) for lp in (room.GetBoundarySegments(SpatialElementBoundaryOptions()) or [])
                for s in lp]
    level = doc.GetElement(room.LevelId)
    fr, W, D = _frame(room, level)
    found, unknown, doors = _instances(doc, room, fr, W, D)

    # turn the frame so the hood is on the back wall (else the door on the front wall)
    hood = next((f for f in found if f.key == "hood"), None)
    q = 0
    if hood is not None:
        wall = _snap(hood, W, D)[0]
        q = {"back": 0, "right": 1, "front": 2, "left": 3}[wall]
    elif doors:
        dd = _door(doc, doors[0], fr, W, D, room)
        if dd is not None:
            q = {"front": 0, "left": 1, "back": 2, "right": 3}[dd.wall]
    if q:
        fr, W, D = _turn(fr, W, D, q)
        found, unknown, doors = _instances(doc, room, fr, W, D)
    rr.frame = fr

    sd, rr.t_wall = sides(doc, room, fr, W, D)
    disp = set(_snap(f, W, D)[0] for f in found if f.inside and f.key == "food_display48")
    rr.sides = sd
    cfg = with_sides(cfg, sd, [w for w in disp if sd.get(w) == "open"])

    insts = []
    for f in found:
        eq = C.EQUIP[f.key]
        if not f.inside:
            # outside the room: on the corridor side of the nearest wall
            wall, along, _y, w, d = _snap(f, W, D)
            if eq.mount in (C.BURIED, C.ROOF):
                it = S.Inst(eq, wall, along, W, D, w=w, d=d, z0=f.z0, z1=f.z1, aisle=cfg.aisle,
                            source="exterior", elem_id=f.elem_id)
            else:
                it = S.Inst(eq, "front", (f.rect[0] + f.rect[2]) / 2.0, W, D, w=w, d=min(d, 6.0), z0=f.z0,
                            z1=f.z1, aisle=cfg.aisle, source="exterior", elem_id=f.elem_id)
            u0, v0, u1, v1 = f.rect
            it.body = (u0, v0, u1, v1)
            _own(it, f, fr)
            insts.append(it)
            continue
        if eq.mount in (C.CEILING, C.INFLOOR, C.UNDER, C.ROOF):
            u0, v0, u1, v1 = f.rect
            it = S.Inst(eq, "back", (u0 + u1) / 2.0, W, D, w=u1 - u0, d=v1 - v0, z0=f.z0, z1=f.z1, y0=v0,
                        aisle=cfg.aisle, source="model", elem_id=f.elem_id)
        else:
            wall, along, y0, w, d = _snap(f, W, D)
            if eq.mount in (C.FLOOR, C.WALL, C.HOOD, C.WALLHIGH, C.ATTACH) and y0 < 3.0:
                d, y0 = d + y0, 0.0            # small gap to the wall: still against it
            if f.family == eq.family and f.key != "hood" and eq.mount in (C.FLOOR, C.WALL) and \
                    abs(w - eq.w) < 3.0 and abs(d - eq.d) < 3.0:
                w, d = eq.w, eq.d              # an ODI family: its catalog size, as planned (not handles and stubs)
                if abs(f.z0) < 24.0:
                    f.z0, f.z1 = eq.z0, eq.h
            it = S.Inst(eq, wall, along, W, D, w=w, d=d, z0=f.z0, z1=f.z1, y0=y0, aisle=cfg.aisle,
                        source="model", elem_id=f.elem_id)
        it.label = f.name.split(u" : ")[0]
        if f.key == "hand_sink":
            g = []
            for pname in ("Splash Guard Left", "Splash Guard Right"):
                p = f.elem.LookupParameter(pname)
                if p is not None and p.AsInteger() == 1:
                    g.append(pname)
            it.guards = _guard_sides(f.elem, g, fr, wall)
        if f.key == "floor_sink":
            it.role = "floor sink"
        _own(it, f, fr)
        insts.append(it)
    door = None
    for e in doors:
        door = _door(doc, e, fr, W, D, room)
        if door is not None:
            rr.door_id = B.eid_val(e.Id)
            break
    if door is None:
        op = [w for w in ("front", "right", "left") if cfg.side(w) == "open"] + \
            [w for w in ("front", "right", "left") if cfg.side(w) == "counter"]
        door = L.make_door(cfg, W, D) if op else None
        if op and not door.opening:                 # no door: the way in is where it was planned, or an open side
            door = S.Door(op[0], S.wall_len(op[0], W, D) / 2.0)
            door.opening = True
    sc = S.Scene(cfg, W, D, door, insts)
    sc.t_wall = rr.t_wall
    for h in sc.of("hand_sink"):
        h.guard_need = L.splash_needs(h, sc.insts, cfg.splash_trigger)
    sc.built = None
    if getattr(cfg, "read_mep", True):
        try:
            from commkitchen import mepread as MR
            sc.built = MR.read(doc, room, fr, sc)
            rr.notes.extend(sc.built.notes)
        except Exception as ex:
            rr.notes.append(u"Piping and ducts not read: {0}".format(ex))
    rr.strays = strays(doc, found)
    sc.strays = [(s.f.key, s.f.name.split(u" : ")[0], s.parent_name, s.dist) for s in rr.strays]
    rr.scene = sc
    rr.found = found
    rr.unknown = unknown
    if door is None:
        rr.notes.append(u"No door found on the room's boundary: door approach not checked.")
    return rr


def _own(it, f, fr):
    """What the update needs to know of a read item: is it the tool's, its real connectors, its family."""
    it.tool = f.tool
    it.ports = ports(f.elem, fr, it.eq)
    if (f.family or u"").startswith(u"ODI - CK"):
        it.family = f.family
    if f.key == "hood":
        it.sizable = f.elem.LookupParameter("Hood Length") is not None
    it.grouped = f.grouped


def _guard_sides(elem, names, fr, wall):
    """'lo' / 'hi' sides (along the wall) of the splash guards ticked on an ODI hand sink."""
    if not names:
        return []
    try:
        xd = elem.GetTransform().BasisX
    except Exception:
        return []
    du, dv = S.wall_dir(wall)
    hi_is_right = xd.DotProduct(fr.vec(du, dv)) > 0.0
    out = []
    for n in names:
        right = n.endswith("Right")
        out.append("hi" if right == hi_is_right else "lo")
    return out


# ---------------------------------------------------------------------------
# Assemblies: companions that stayed behind when their parent moved
# ---------------------------------------------------------------------------
class Stray(object):
    def __init__(self, f, parent, target, dist):
        self.f, self.parent, self.target, self.dist = f, parent, target, dist
        try:
            self.parent_name = parent.Symbol.FamilyName
        except Exception:
            self.parent_name = u"parent"


def strays(doc, found, tol=6.0):
    """Companions (ODI Item Parent / Offset set by the build) more than tol inches from where they sat
    beside their parent, as it stands now."""
    out = []
    for f in found:
        if not getattr(f, "parent_id", None) or getattr(f, "offset", None) is None:
            continue
        try:
            par = FW.find(doc, f.parent_id)
            target, now = FW.from_offset(FW.pose(par), f.offset), FW.pose(f.elem)
        except Exception:
            continue                                # the parent is gone, or has no place of its own
        d = math.sqrt(sum((a - b) ** 2 for a, b in zip(target[:3], now[:3])))
        if d > tol:
            out.append(Stray(f, par, target, d))
    return out


def bring_back(doc, strays_):
    """Move (and turn) each stray companion back beside its parent. Own transaction. Returns how many."""
    from Autodesk.Revit.DB import Transaction
    t = Transaction(doc, "Bring kitchen companions back")
    t.Start()
    n = 0
    try:
        for s in strays_:
            FW.move_to(doc, s.f.elem, s.target)
            n += 1
        t.Commit()
    except Exception:
        t.RollBack()
        raise
    return n
