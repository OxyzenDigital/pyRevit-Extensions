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
    BoundingBoxIntersectsFilter,
    BuiltInCategory,
    BuiltInParameter,
    CurveElement,
    DirectShape,
    ElementId,
    FamilyInstance,
    FilteredElementCollector,
    GeometryInstance,
    Options,
    Outline,
    SpatialElementBoundaryLocation,
    SpatialElementBoundaryOptions,
    Solid,
    Wall,
    XYZ,
)
from Autodesk.Revit.DB.Architecture import Room

from commkitchen import builder as B
from commkitchen import catalog as C
from commkitchen import roomfit as RF
from commkitchen import sprites as S
from odishared import clearance as CL
from odishared import follow as FW
from odishared import params as P
from odishared import roomoutline as RO
from odishared import roomwalls as RW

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
    other = B.others(room)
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
            fk = (P.get_text(e.Symbol, P.FAMILY_ITEM) or u"").strip() if isinstance(e, FamilyInstance) else u""
            key = pk if pk in C.EQUIP else fk if fk in C.EQUIP else C.recognize(name)
            if not inside:
                cu, cv = fr.to_uv(c)
                eqk = C.EQUIP.get(key) if key else None
                far = eqk is not None and eqk.mount in (C.BURIED, C.ROOF)   # interceptor, roof units
                r_ = 600.0 if far else 300.0
                near = -r_ <= cu <= W + r_ and -r_ <= cv <= D + r_
                if not ((key == "pull_station" or far) and near):
                    continue
                if other(e):
                    continue                            # another kitchen's, however near it stands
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
            f.dfu = P.get_text(e.Symbol, P.DFU) if hasattr(e, "Symbol") else None     # the family's own DFU
            try:
                f.origin = fr.to_uv(e.Location.Point)     # a buried tank's insertion point (moved / turned by hand)
            except Exception:
                f.origin = None
            (found if key else unknown).append(f)
    return _mine(found, W, D), unknown, doors_of(doc, room)


FAR_OUT = 240.0                                     # inches: equipment outside further off belongs to something else


def _mine(found, W, D):
    """Without the interceptor and roof units of another kitchen nearby: of each kind outside, the nearest."""
    def off(f):
        u0, v0, u1, v1 = f.rect
        return max(-u1, u0 - W, -v1, v0 - D, 0.0)
    out, best = [], {}
    for f in found:
        if f.inside or C.EQUIP[f.key].mount not in (C.BURIED, C.ROOF):
            out.append(f)
        elif off(f) <= FAR_OUT and (f.key not in best or off(f) < off(best[f.key])):
            best[f.key] = f
    over = set(f.key for f in out if C.EQUIP[f.key].mount == C.ROOF)
    return out + [f for f in best.values() if f.key not in over]


def doors_of(doc, room):
    """The doors into the room."""
    bb = room.get_BoundingBox(None)
    near = BoundingBoxIntersectsFilter(Outline(XYZ(bb.Min.X - 2.0, bb.Min.Y - 2.0, bb.Min.Z - 1.0),
                                               XYZ(bb.Max.X + 2.0, bb.Max.Y + 2.0, bb.Max.Z + 1.0)))
    return [e for e in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Doors).OfClass(FamilyInstance)
            .WherePasses(near) if door_side(doc, e, room) is not None]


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


def _snap(f, W, D, ws=S.WALLS):
    """(wall, along, y0, w, d) of a measured rect: the wall of the room it stands nearest to."""
    u0, v0, u1, v1 = f.rect
    gaps, runs = {}, {}
    for k in ws:
        a, b = S.wall_xy(k, u0, v0, W, D), S.wall_xy(k, u1, v1, W, D)
        runs[k] = (min(a[0], b[0]), max(a[0], b[0]))
        lo, hi = S.span(k, W, D)
        off = max(lo - runs[k][1], runs[k][0] - hi, 0.0) if len(ws) > 4 else 0.0     # an L: beyond the end of that wall
        g = min(a[1], b[1])
        if len(ws) > 4:                                # an L: a wall's other side can be another wing
            over = max(a[1], b[1])
            if over < 1.0 and f.key == "grease_int":
                g = -over
            elif g < -24.0:
                g = 1e6 - g
            g = abs(g) + off
        gaps[k] = g
    g0 = min(gaps.values())
    near = [k for k in ws if gaps[k] <= g0 + 3.0]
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
            wall = max(near, key=lambda k: (u1 - u0) if S.horiz(k) else (v1 - v0))
    w, d = (u1 - u0, v1 - v0) if S.horiz(wall) else (v1 - v0, u1 - u0)
    return wall, (runs[wall][0] + runs[wall][1]) / 2.0, max(gaps[wall], 0.0), w, d


def door_at(doc, e, fr, W, D, room, ws=S.WALLS, cfg=None):
    try:
        p = e.Location.Point
    except Exception:
        return None
    u, v = fr.to_uv(p)

    def off(k):
        a, y = S.wall_xy(k, u, v, W, D)
        lo, hi = S.span(k, W, D)
        return abs(y) + max(lo - a, a - hi, 0.0)
    wall = min(ws, key=off)
    along = S.wall_xy(wall, u, v, W, D)[0]
    wide = B.symbol_width_in(e.Symbol) or C.DOOR_LEAF
    swing = door_side(doc, e, room) or "out"
    if cfg is not None and cfg.door_swing == "both":
        swing = "both"
    hinge = "lo"
    try:                                              # HandOrientation points to the hinge
        hinge = "hi" if e.HandOrientation.DotProduct(fr.vec(*S.wall_dir(wall))) > 0.0 else "lo"
    except Exception:
        pass
    return S.Door(wall, along, wide, swing, hinge, 2 if wide >= 60.0 else 1)


def sides(doc, room, fr, W, D, ws=S.WALLS, cfg=None):
    """({wall: wall | part | open}, wall thickness): what bounds each side of the room - a side with less than half its
    length of wall is open; one the kitchen was built with a partial wall on stays partial."""
    run = dict((w + "", 0.0) for w in ws)
    thick = []
    loops = room.GetBoundarySegments(SpatialElementBoundaryOptions())
    for loop in loops or []:
        for seg in loop:
            e = doc.GetElement(seg.ElementId)
            if not isinstance(e, Wall):
                continue
            c = seg.GetCurve()
            (u0, v0), (u1, v1) = fr.to_uv(c.GetEndPoint(0)), fr.to_uv(c.GetEndPoint(1))
            m = (u0 + u1) / 2.0, (v0 + v1) / 2.0
            flat, ln = abs(u1 - u0) >= abs(v1 - v0), max(abs(u1 - u0), abs(v1 - v0))

            def off(k):
                a, y = S.wall_xy(k, m[0], m[1], W, D)
                lo, hi = S.span(k, W, D)
                return abs(y) + max(lo - a, a - hi, 0.0)
            run[min([k for k in ws if S.horiz(k) == flat], key=off) + ""] += ln
            try:
                thick.append((ln, e.Width / IN))
            except Exception:
                pass
        break
    out = {}
    for w in ws:
        part = run[w + ""] / max(S.wall_len(w, W, D), 1.0)
        if part < 0.9 and part > 0.05 and cfg is not None and cfg.side(w) == "part":
            out[w + ""] = "part"
        elif part < 0.5:
            out[w + ""] = "open"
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


def ell_of(room, fr, W, D):
    """(shape, depth of the hood wing, width of the side wing) of an L-shaped room whose missing corner is away from the
    back wall; None: not L-shaped; False: L-shaped with the corner at the back."""
    uv = [fr.to_uv(p) for p in boundary_points(room)[0]]
    mu = [u for u, _v in uv if 12.0 < u < W - 12.0]
    mv = [v for _u, v in uv if 12.0 < v < D - 12.0]
    gone = [c for c in ((0.0, 0.0), (W, 0.0), (W, D), (0.0, D))
            if not any([abs(u - c[0]) < 3.0 and abs(v - c[1]) < 3.0 for u, v in uv])]
    if len(gone) != 1 or not mu or not mv or max(mu) - min(mu) > 2.0 or max(mv) - min(mv) > 2.0:
        return None
    if gone[0][1] == 0.0:
        return False
    u, v = sum(mu) / len(mu), sum(mv) / len(mv)
    if min(W - u if gone[0][0] else u, D - v) < RF.ELL_MIN:
        return None                                  # a jog, not an L
    return ("ell-left", v, u) if gone[0][0] else ("ell-right", v, W - u)


def with_ell(cfg, ell):
    """cfg for this room: an L with its wings as they are, or a rectangle."""
    from commkitchen import layout as L
    c = L.Config.from_dict(cfg.to_dict())
    if ell:
        if c.shape != ell[0]:
            c.sides = {}
        c.shape, c.wing_back, c.wing_side = ell
    elif L.is_ell(c):
        c.shape, c.sides = "rect", {}
        c.wing_back = c.wing_side = None
    return c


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


def read_room(doc, room, cfg, quarter=None):
    """The kitchen that stands in the room. quarter: the wall taken as the hood wall, when it is known."""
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
    q, base = 0, fr
    if quarter is not None:
        q = quarter
    elif hood is not None:
        wall = _snap(hood, W, D)[0]
        q = {"back": 0, "right": 1, "front": 2, "left": 3}[wall]
    else:                                            # no hood: turned the way it was planned
        def off(k):
            f2, w, d = _turn(fr, W, D, k)
            e = ell_of(room, f2, w, d)
            c = with_ell(cfg, e or None)
            x = door_at(doc, doors[0], f2, w, d, room, L.walls(c, w, d)) if doors else None
            want = cfg.door_wall if cfg.door_wall != "auto" or L.is_ell(cfg) else "front"
            return (e is False, c.shape != cfg.shape, x is not None and x.wall != want, abs(w - (cfg.W or w)), k)
        q = min(range(4), key=off)
    if q:
        fr, W, D = _turn(fr, W, D, q)
        found, unknown, doors = _instances(doc, room, fr, W, D)
    rr.frame = fr

    cfg = with_ell(cfg, ell_of(room, fr, W, D))
    ws = L.walls(cfg, W, D)
    sd, rr.t_wall = sides(doc, room, fr, W, D, ws, cfg)
    disp = set(_snap(f, W, D, ws)[0] + "" for f in found if f.inside and f.key == "food_display48")
    rr.sides = sd
    cfg = with_sides(cfg, sd, [w for w in disp if sd.get(w) == "open"])
    cfg.doors, cfg.blocks, cfg.standing = [], [], []
    try:                                             # the other doors, the columns and the jogs
        v = shell(doc, room, base, None, False)[0].view(q)
        cfg.blocks = [[n, list(r), z0, z1] for n, r, z0, z1 in v.blocks]
    except ValueError:
        pass                                         # its corners are not square: checked as the rectangle round it

    insts = []
    for f in found:
        eq = C.EQUIP[f.key]
        if not f.inside:
            # outside the room: on the corridor side of the nearest wall
            wall, along, _y, w, d = _snap(f, W, D, ws)
            if eq.mount in (C.BURIED, C.ROOF):
                it = S.Inst(eq, wall, along, W, D, w=w, d=d, z0=f.z0, z1=f.z1, aisle=cfg.aisle,
                            source="exterior", elem_id=f.elem_id)
            else:
                it = S.Inst(eq, wall, along, W, D, w=w, d=min(d, 6.0), z0=f.z0,
                            z1=f.z1, aisle=cfg.aisle, source="exterior", elem_id=f.elem_id)
            if eq.mount == C.BURIED and getattr(f, "origin", None) is not None and f.facing is not None:
                L.set_buried(it, f.origin, f.facing)  # its own place and turn: the pipes go to it as it stands
            u0, v0, u1, v1 = f.rect
            it.body = (S.snap(u0), S.snap(v0), S.snap(u1), S.snap(v1))
            _own(it, f, fr)
            insts.append(it)
            continue
        if eq.mount in (C.CEILING, C.INFLOOR, C.UNDER, C.ROOF):
            u0, v0, u1, v1 = f.rect
            if eq.mount == C.CEILING and eq.w > eq.d + 6.0 and v1 - v0 > u1 - u0 + 6.0:     # a 2x4 turned to the grid
                it = S.Inst(eq, "left", (v0 + v1) / 2.0, W, D, w=v1 - v0, d=u1 - u0, z0=f.z0, z1=f.z1, y0=u0,
                            aisle=cfg.aisle, source="model", elem_id=f.elem_id)
            else:
                it = S.Inst(eq, "back", (u0 + u1) / 2.0, W, D, w=u1 - u0, d=v1 - v0, z0=f.z0, z1=f.z1, y0=v0,
                            aisle=cfg.aisle, source="model", elem_id=f.elem_id)
        else:
            wall, along, y0, w, d = _snap(f, W, D, ws)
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
        if f.key in C.CLEAN_KEYS + ("hand_sink",):
            g = []
            for pname in ("Splash Guard Left", "Splash Guard Right"):
                p = f.elem.LookupParameter(pname)
                if p is not None and p.AsInteger() == 1:
                    g.append(pname)
            it.guards = _guard_sides(f.elem, g, fr, wall)
        if f.key == "floor_sink":
            it.role = "floor sink"
        _own(it, f, fr)
        if getattr(f, "dfu", None):
            from commkitchen import drainage as DR
            it.dfu_own = DR.dfu_of(f.dfu, None)
        insts.append(it)
    door = None
    for e in doors:
        door = door_at(doc, e, fr, W, D, room, ws, cfg)
        if door is not None:
            rr.door_id = B.eid_val(e.Id)
            cfg.doors = [[x.wall + "", x.along, x.leaf / x.leaves, x.leaves, x.swing, x.hinge] for x in
                         [door_at(doc, o, fr, W, D, room, ws, cfg) for o in doors if o.Id != e.Id] if x is not None]
            break
    if door is None:
        op = [w for w in ws if cfg.side(w) == "open"] + [w for w in ws if cfg.side(w) == "counter"]
        door = L.make_door(cfg, W, D)
        if not door.opening:                        # no door: the way in is where it was planned, or an open side
            gaps = [(b - a, w, (a + b) / 2.0) for w in ws if cfg.side(w) == "part" for a, b in L.wall_gaps(cfg, insts, w, W, D)]
            if cfg.side(door.wall) == "part":
                door.opening, door.swing = True, "out"
            elif op or gaps:
                w, a = (op[0], sum(S.span(op[0], W, D)) / 2.0) if op else max(gaps)[1:]
                door = S.Door(w, a, swing="out")
                door.opening = True
            else:
                door = None
    sc = S.Scene(cfg, W, D, door, insts)
    sc.t_wall = rr.t_wall
    from commkitchen import store as ST
    st = ST.load(room) or {}                         # how its pipes were routed when built, the items in that order
    sc.routes, sc.order = st.get("routes") or {}, st.get("order")
    for h in sc.of("hand_sink"):
        h.guard_need = L.splash_needs(h, sc.insts, cfg.splash_trigger)
    for h in sc.of(*C.CLEAN_KEYS):
        h.guard_need = L.wash_needs(h, sc.insts, cfg.splash_gap)
    sc.built = None
    if getattr(cfg, "read_mep", True):
        try:
            from commkitchen import mepread as MR
            sc.built = MR.read(doc, room, fr, sc)
            rr.notes.extend(sc.built.notes)
            # the open pipe ends as built: where the building's water, gas, sewer and vent meet the kitchen
            sc.ends_were = [(o.cls, tuple(o.pt)) for o in sc.built.opens if o.kind in ("pipe", "fitting")]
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


# ---------------------------------------------------------------------------
# The room itself, for a layout in it (roomfit.py)
# ---------------------------------------------------------------------------
LOW, HIGH = 2.0, 80.0                               # inches above the floor: what is between is in the way
FLAT = 4.5                                          # a device on the wall this deep is not
SHAPES_NOT = tuple([getattr(BuiltInCategory, n) for n in (
    "OST_Doors", "OST_Windows", "OST_CurtainWallPanels", "OST_CurtainWallMullions", "OST_PipeFitting", "OST_DuctFitting",
    "OST_ConduitFitting", "OST_CableTrayFitting", "OST_Railings", "OST_Entourage") if hasattr(BuiltInCategory, n)])


def _loops(room):
    """[[((x, y), element id)]...]: the room's outlines at the finish faces, the outer one first. ValueError says why
    nothing can be laid out in it."""
    if room.Area <= 0:
        raise ValueError(u"it is not enclosed")
    opt = SpatialElementBoundaryOptions()
    opt.SpatialElementBoundaryLocation = SpatialElementBoundaryLocation.Finish
    out = []
    for loop in room.GetBoundarySegments(opt) or []:
        row = []
        for seg in loop:
            c = seg.GetCurve()
            if c.GetType().Name != "Line" and not out:
                raise ValueError(u"it has a curved wall")
            p = c.GetEndPoint(0)
            row.append(((p.X, p.Y), seg.ElementId))
        if len(row) > 2:
            out.append(row)
    if not out:
        raise ValueError(u"it is not enclosed")
    return sorted(out, key=lambda l: -abs(RO.area([p for p, _i in l])))


def _is_wall(doc, i):
    """A wall, a column or a linked model on the room's boundary; not a separation line."""
    e = doc.GetElement(i) if i is not None and i != ElementId.InvalidElementId else None
    return e is not None and not isinstance(e, CurveElement)


def shell(doc, room, fr, walls, loose=True, used=()):
    """(roomfit.Room, its doors as elements): the corners, the sides, every door and what stands in it. fr: _frame()'s.
    walls: odishared.roomwalls.read()'s sides, or None. loose: also what is not a column; used: ids that are items of the
    kitchen. ValueError says why nothing can be laid out in it."""
    loops = _loops(room)
    got = RO.outline(loops[0])
    if got is None:
        raise ValueError(u"its corners are not all square")
    uv = lambda p: fr.to_uv(XYZ(p[0], p[1], 0.0))
    corners, ids = got
    pts = [uv(p) for p in corners]
    n, run = len(pts), {}
    for a, b in zip(loops[0], loops[0][1:] + loops[0][:1]):     # the length each element has of the outline
        k = B.eid_val(a[1])
        run[k] = run.get(k, 0.0) + math.hypot(b[0][0] - a[0][0], b[0][1] - a[0][1])
    sides_ = []
    for i in range(n):
        solid = sum([run.get(B.eid_val(x), 0.0) for x in ids[i] if _is_wall(doc, x)])
        gap = sum([run.get(B.eid_val(x), 0.0) for x in ids[i] if not _is_wall(doc, x)])
        s = walls[i] if walls else None
        if s is None:
            side = RF.Side(u"wall {0}".format(i + 1), solid >= gap, 0)
        else:
            far = 0 if s.fixed is not None else RF.MOVE_MAX if s.limit is None else int(s.limit * 12.0 + 1e-6)
            side = RF.Side(s.label, solid >= gap, far, s.fixed or (s.why if far < RF.MOVE_MAX else u""), s)
        sides_.append(side)
    doors, els = [], doors_of(doc, room)
    for e in els:
        try:
            p = uv((e.Location.Point.X, e.Location.Point.Y))
        except Exception:
            continue

        def off(i):
            a, b = pts[i], pts[(i + 1) % n]
            o = RO.outward(a, b)
            ln = abs(b[0] - a[0]) + abs(b[1] - a[1])
            x = (p[0] - a[0]) * -o[1] + (p[1] - a[1]) * o[0]
            return abs((p[0] - a[0]) * o[0] + (p[1] - a[1]) * o[1]) + max(-x, x - ln, 0.0)
        i = min(range(n), key=off)
        a, o = pts[i], RO.outward(pts[i], pts[(i + 1) % n])
        y = (p[0] - a[0]) * o[0] + (p[1] - a[1]) * o[1]
        at = (p[0] - o[0] * y, p[1] - o[1] * y)
        wide = B.symbol_width_in(e.Symbol) or C.DOOR_LEAF
        try:
            h = e.HandOrientation                            # points to the hinge
            hu, hv = h.DotProduct(fr.U), h.DotProduct(fr.V)
        except Exception:
            hu, hv = -o[1], o[0]
        leaves = 2 if wide >= 60.0 else 1
        doors.append(RF.Door(i, at, (at[0] + hu * wide / 2.0, at[1] + hv * wide / 2.0), wide / leaves, leaves,
                             door_side(doc, e, room) or "out", B.eid_val(e.Id)))
    blocks, inner = [], []
    for loop in loops[1:]:                                   # a column, a shaft or a wall inside the room
        q = [uv(p) for p, _i in loop]
        e = doc.GetElement(loop[0][1])
        inner.append((min([x[0] for x in q]), min([x[1] for x in q]), max([x[0] for x in q]), max([x[1] for x in q])))
        what = e.Category.Name.lower() if e is not None and e.Category is not None else u"a shaft"
        blocks.append((u"a wall" if isinstance(e, Wall) else what, inner[-1], 0.0, 240.0))
    blocks += _obstacles(doc, room, fr, pts, inner, loose, used)
    return RF.Room(room_name(room), pts, sides_, doors, blocks, 6.0, B.eid_val(room.Id)), els


COLUMNS = (BuiltInCategory.OST_Columns, BuiltInCategory.OST_StructuralColumns)


def _obstacles(doc, room, fr, pts, inner, loose, used):
    """[(name, rect, z0, z1)] of what stands in the room and is not an item of the kitchen."""
    bb = room.get_BoundingBox(None)
    z = fr.level.Elevation
    box = BoundingBoxIntersectsFilter(Outline(XYZ(bb.Min.X, bb.Min.Y, z + LOW * IN), XYZ(bb.Max.X, bb.Max.Y, z + HIGH * IN)))
    cols = set([B.eid_val(ElementId(c)) for c in COLUMNS])
    no = set([B.eid_val(ElementId(c)) for c in SHAPES_NOT])
    out = []
    for cls in (FamilyInstance, DirectShape):
        for e in FilteredElementCollector(doc).OfClass(cls).WhereElementIsNotElementType().WherePasses(box):
            c = e.Category
            if c is None or B.eid_val(c.Id) in no or B.eid_val(e.Id) in used:
                continue
            col = B.eid_val(c.Id) in cols
            if not col and not loose or getattr(e, "SuperComponent", None) is not None or CL.is_zone(e) or e.ViewSpecific:
                continue
            if e.DemolishedPhaseId != ElementId.InvalidElementId:
                continue
            if not col and ((P.get_text(e, P.ITEM_KEY) or u"") or e.Category.Name in (u"Structural Framing", u"Pipe Accessories",
                                                                                    u"Duct Accessories", u"Sprinklers")):
                continue
            q = _geom_points(e)
            if not q:
                continue
            p = [fr.to_uv(x) for x in q]
            r = [min([x[0] for x in p]), min([x[1] for x in p]), max([x[0] for x in p]), max([x[1] for x in p])]
            z0, z1 = (min([x.Z for x in q]) - z) / IN, (max([x.Z for x in q]) - z) / IN
            if z1 < LOW or z0 > HIGH or min(r[2] - r[0], r[3] - r[1]) < FLAT and not col:
                continue
            mid = [(r[0] + (r[2] - r[0]) * i / 4.0, r[1] + (r[3] - r[1]) * j / 4.0) for i in (0.2, 1, 2, 3, 3.8) for j in (0.2, 1, 2, 3, 3.8)]
            if not [m for m in mid if RF.inside(pts, m[0], m[1])]:
                continue                                     # in the wall, or the other side of it
            if [i for i in inner if i[0] - 1.0 <= r[0] and i[1] - 1.0 <= r[1] and r[2] <= i[2] + 1.0 and r[3] <= i[3] + 1.0]:
                continue                                     # it is one of the loops
            out.append((B.elem_name(e.Symbol) if cls is FamilyInstance else (B.elem_name(e) or c.Name), tuple(r), z0, z1))
    return out


def room_model(doc, room, cfg):
    """The room as roomfit.Room, for Create: its walls and how far each can go, every door, what is in the way, and the
    equipment that stands in it. ValueError says why nothing can be laid out in it."""
    from commkitchen import layout as L
    from commkitchen import store as ST
    level = doc.GetElement(room.LevelId)
    _loops(room)                                             # its reason first
    fr, W, D = _frame(room, level)
    found, _unknown, _doors = _instances(doc, room, fr, W, D)
    used = set([f.elem_id for f in found])
    shell(doc, room, fr, None, False)                        # square corners, before its walls are looked at
    rm, _els = shell(doc, room, fr, RW.read(doc, room), True, used)
    rm.frames = dict((q, _turn(fr, W, D, q)[0]) for q in range(4))
    rm.t_wall = sides(doc, room, fr, W, D)[1]
    here = [f for f in found if f.inside and (C.EQUIP[f.key].mount in (C.FLOOR, C.HOOD) or f.key == "hand_sink")]
    if here and RF.blocked(rm) is None:
        st = ST.load(room)
        if st and st.get("config"):
            rm.design = L.Config.from_dict(st["config"])
        lead = [f for f in here if f.key == "hood"] or [f for f in here if f.key in C.HOT_KEYS]
        turn = {"back": 0, "right": 1, "front": 2, "left": 3}
        qs = [turn[_snap(lead[0], W, D)[0] + ""]] if lead else RF.turns(rm)
        for q in qs:
            c = L.Config.from_dict((rm.design or cfg).to_dict())
            c.read_mep = False
            rm.scenes[q] = read_room(doc, room, c, q).scene
    return rm


def same_way(a, b):
    """Do two frames look the same way?"""
    return a.U.DotProduct(b.U) > 0.99 and a.V.DotProduct(b.V) > 0.99


def _own(it, f, fr):
    """What the update needs to know of a read item: is it the tool's, its real connectors, its family."""
    it.tool = f.tool
    it.ours = f.tool and not f.grouped and not f.elem.Pinned      # the window may stand it elsewhere in the room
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
