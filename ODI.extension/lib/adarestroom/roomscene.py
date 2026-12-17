# -*- coding: utf-8 -*-
"""Read a restroom straight from the model: the Revit Room, the elements standing in it, its door.
No group needed. (Revit / IronPython; the pure logic is roommodel.py.)

read_room(doc, room) -> RoomRead: frame, size, sprite scene, rule checks, what was / wasn't recognized, and
the element ids to watch for changes.
"""

from System.Collections.Generic import List
from Autodesk.Revit.DB import (
    BoundingBoxIntersectsFilter,
    ElementMulticategoryFilter,
    ExclusionFilter,
    FindReferenceTarget,
    LogicalAndFilter,
    ReferenceIntersector,
    View3D,
    BuiltInCategory,
    BuiltInParameter,
    ElementId,
    FamilyInstance,
    FilteredElementCollector,
    Outline,
    SpatialElementBoundaryLocation,
    SpatialElementBoundaryOptions,
    XYZ,
)
from Autodesk.Revit.DB.Architecture import Room

from adarestroom import builder as B
from adarestroom import catalog as C
from adarestroom import editmath as EM
from adarestroom import layout as L
from adarestroom import roommodel as RM
from adarestroom import rules as R
from adarestroom import track as TR
from odishared import clearance as CL
from odishared import params as P

FT = 12.0          # inches per foot
OUTSIDE = 24.0     # inches: an item of the restroom on the outside of its walls (the room sign)


def _cat(e):
    c = e.Category
    return c.Name if c is not None else u""


def _bic(e):
    c = e.Category
    try:
        return B.eid_val(c.Id) if c is not None else None
    except Exception:
        return None


DOOR_BIC = int(BuiltInCategory.OST_Doors)
ROOM_BIC = int(BuiltInCategory.OST_Rooms)


def room_of(doc, elem):
    """The Room an element is / stands in, or None."""
    if elem is None:
        return None
    if isinstance(elem, Room):
        return elem
    try:
        r = getattr(elem, "Room", None)      # FamilyInstance.Room is an indexed property (by phase) here
        if isinstance(r, Room):
            return r
    except Exception:
        pass
    pt = B.element_point(elem) if hasattr(B, "element_point") else None
    if pt is None:
        bb = elem.get_BoundingBox(None)
        if bb is None:
            return None
        pt = (bb.Min + bb.Max) * 0.5
    try:
        return doc.GetRoomAtPoint(XYZ(pt.X, pt.Y, pt.Z + 1.0))
    except Exception:
        return None


def selected_room(doc, uidoc):
    for eid in uidoc.Selection.GetElementIds():
        r = room_of(doc, doc.GetElement(eid))
        if r is not None and r.Area > 0:
            return r
    return None


def boundary_xy(room):
    """Outer boundary loop of the room (finish faces), plan inches, and the ids of the bounding walls."""
    opt = SpatialElementBoundaryOptions()
    opt.SpatialElementBoundaryLocation = SpatialElementBoundaryLocation.Finish
    loops = room.GetBoundarySegments(opt)
    best, walls = None, set()
    for loop in loops or []:
        pts = []
        for seg in loop:
            c = seg.GetCurve()
            for p in c.Tessellate():
                q = (p.X * FT, p.Y * FT)
                if not pts or abs(pts[-1][0] - q[0]) + abs(pts[-1][1] - q[1]) > 1e-6:
                    pts.append(q)
            try:
                if seg.ElementId != ElementId.InvalidElementId:
                    walls.add(B.eid_val(seg.ElementId))
            except Exception:
                pass
        if len(pts) > 2 and abs(pts[0][0] - pts[-1][0]) + abs(pts[0][1] - pts[-1][1]) < 1e-6:
            pts.pop()
        if len(pts) > 2 and (best is None or RM.polygon_area(pts) > RM.polygon_area(best)):
            best = pts
    return best, walls


def corridor_walls(doc, room):
    """The room's walls to try as its corridor wall, best first: the wall its door stands in, then its straight
    bounding walls, longest first."""
    bnd, walls = boundary_xy(room)
    if not bnd:
        return []
    out = []
    try:
        fr = RM.room_frame(bnd)
        bb = room.get_BoundingBox(None)
        _items, doors = candidates(doc, bb.Min, bb.Max, phase=TR.phase_of(room))
        _d, el = room_door(doors, fr, fr["W"], fr["D"])
        host = getattr(el, "Host", None) if el is not None else None
        if host is not None and B.eid_val(host.Id) in walls:
            out.append(host)
    except Exception:
        pass
    rest = []
    for wid in walls:
        w = doc.GetElement(_eid(wid))
        crv = getattr(getattr(w, "Location", None), "Curve", None)
        if crv is not None and crv.GetType().Name == "Line" and not [x for x in out if x.Id == w.Id]:
            rest.append((crv.Length, w))
    rest.sort(key=lambda t: -t[0])
    return out + [w for _l, w in rest]


def _points(e):
    try:
        pts = B._geom_points(e)
    except Exception:
        pts = []
    if not pts:
        bb = e.get_BoundingBox(None)
        if bb is None:
            return []
        pts = [bb.Min, bb.Max, XYZ(bb.Min.X, bb.Max.Y, bb.Min.Z), XYZ(bb.Max.X, bb.Min.Y, bb.Max.Z)]
    return pts


def _door_width(e):
    for src in (e, getattr(e, "Symbol", None)):
        if src is None:
            continue
        for bip in (BuiltInParameter.DOOR_WIDTH, BuiltInParameter.FAMILY_WIDTH_PARAM):
            try:
                p = src.get_Parameter(bip)
                if p is not None and p.HasValue and p.AsDouble() > 0:
                    return p.AsDouble() * FT
            except Exception:
                pass
    return 36.0


RAY_CATS = (BuiltInCategory.OST_Walls, BuiltInCategory.OST_Columns, BuiltInCategory.OST_StructuralColumns,
            BuiltInCategory.OST_Casework, BuiltInCategory.OST_Furniture, BuiltInCategory.OST_FurnitureSystems,
            BuiltInCategory.OST_PlumbingFixtures, BuiltInCategory.OST_SpecialityEquipment,
            BuiltInCategory.OST_GenericModel, BuiltInCategory.OST_MechanicalEquipment,
            BuiltInCategory.OST_ElectricalEquipment, BuiltInCategory.OST_Doors, BuiltInCategory.OST_Stairs,
            BuiltInCategory.OST_Railings)
RAY_HEIGHTS = (4.0, 30.0, 60.0)      # inches AFF: toe, knee and head height
RAY_STEP = 6.0                       # inches across the maneuvering width
RAY_RANGE = 240.0                    # inches: no hit within this = open floor


def _ray_view(doc):
    for v in FilteredElementCollector(doc).OfClass(View3D):
        if not v.IsTemplate:
            return v
    return None


def corridor_rays(doc, rr, door_elem, door):
    """Cast rays out of the door, across the corridor-side maneuvering width, at toe / knee / head height.

    Each ray starts on the outside face of the door wall and stops at the first wall or object. Returns
    dict(depth = shortest clear depth (inches), rays [(along, z, depth or None)], need, open) or None when
    there is no 3D view to cast in."""
    view = _ray_view(doc)
    if view is None:
        return None
    fr, W, D = rr.frame, rr.W, rr.D
    wall = door["wall"]
    nu, nv = L.wall_normal(wall)                         # into the room
    out_u, out_v = -nu, -nv
    ox, oy = RM.from_frame(fr, out_u, out_v)
    zx, zy = RM.from_frame(fr, 0.0, 0.0)
    outward = XYZ(ox - zx, oy - zy, 0.0).Normalize()

    # thickness of the door wall assembly: from the finish face to the outer face of the host wall
    host = getattr(door_elem, "Host", None)
    t_out = 6.0
    try:
        c = host.Location.Curve
        mid = c.Evaluate(0.5, True)
        hu, hv = RM.to_frame(fr, mid.X * FT, mid.Y * FT)
        off = {"back": -hv, "front": hv - D, "left": -hu, "right": hu - W}[wall]
        t_out = off + host.Width * FT / 2.0
    except Exception:
        pass

    swing_out = door["swing"] == "out"
    need = C.PULL_DEPTH if swing_out else C.PUSH_DEPTH
    latch = C.PULL_LATCH if swing_out else C.PUSH_LATCH
    # corridor side: pull side when the door swings out (latch-side extension), push side when it swings in
    ext = latch if swing_out else C.PUSH_LATCH
    a0 = door["a0"] - (ext if door["latch_dir"] < 0 else 0.0)
    a1 = door["a1"] + (ext if door["latch_dir"] > 0 else 0.0)

    excl = List[ElementId]()
    excl.Add(door_elem.Id)
    if host is not None:
        excl.Add(host.Id)
    for wid in rr.walls:
        excl.Add(_eid(wid))
    for z in CL.zones(doc):                 # a clearance is not an obstruction
        excl.Add(z.Id)
    cats = List[BuiltInCategory]()
    for c_ in RAY_CATS:
        cats.Add(c_)
    flt = LogicalAndFilter(ElementMulticategoryFilter(cats), ExclusionFilter(excl))
    ri = ReferenceIntersector(flt, FindReferenceTarget.Element, view)
    ri.FindReferencesInRevitLinks = True

    rays, depths = [], []
    n = max(1, int(round((a1 - a0) / RAY_STEP)))
    for k in range(n + 1):
        a = a0 + (a1 - a0) * k / float(n)
        u, v = L.wall_point(wall, a, -0.5, W, D)
        for z in RAY_HEIGHTS:
            o = frame_point(rr, u, v, z)
            hit = None
            try:
                ctx = ri.FindNearest(o, outward)
                if ctx is not None:
                    hit = ctx.Proximity * FT + 0.5 - t_out
            except Exception:
                hit = None
            if hit is not None and hit > RAY_RANGE:
                hit = None
            rays.append((a, z, hit, t_out))
            if hit is not None:
                depths.append(hit)
    depth = min(depths) if depths else None
    return {"depth": depth, "rays": rays, "need": need, "open": depth is None, "t_out": t_out}


def _eid(i):
    try:
        import System
        return ElementId(System.Int64(i))
    except Exception:
        return ElementId(int(i))


class RoomRead(object):
    def __init__(self):
        self.ok = False
        self.message = u""
        self.room_id = None
        self.name = u""
        self.frame = None        # roommodel frame dict (+ "z0" feet: level elevation)
        self.W = self.D = 0.0
        self.boundary = []       # frame (u, v) points
        self.scene = None
        self.cfg = None
        self.checks = []
        self.found = []
        self.unknown = []
        self.door_id = None
        self.walls = set()
        self.watch = set()       # element id ints: the room, its walls, door and items
        self.rid = None          # restroom ID of the items the tool placed here
        self.settings = None     # ... and what it noted about the restroom
        self.changes = []        # what you did to it since: [(key, what, element id)]
        self.corridor = None     # ray-cast corridor depth outside the door: dict(depth, rays, need, open)


def candidates(doc, lo, hi, pad=1.0, phase=None):
    """Family instances around a room (box lo..hi, feet) that stand in the phase: ([(element, sprite key, family, type, how it was
    recognized, restroom ID)], [doors])."""
    outline = Outline(XYZ(lo.X - pad, lo.Y - pad, lo.Z - pad), XYZ(hi.X + pad, hi.Y + pad, hi.Z + pad))
    items, doors = [], []
    for e in FilteredElementCollector(doc).OfClass(FamilyInstance).WherePasses(BoundingBoxIntersectsFilter(outline)):
        if not TR.stands(e, phase):
            continue
        if _bic(e) == DOOR_BIC:
            doors.append(e)
            continue
        if e.SuperComponent is not None or e.ViewSpecific:          # part of another family; 2D
            continue
        rid, role = B.parse_tag(e)
        sym = getattr(e, "Symbol", None)
        fam = sym.FamilyName if sym is not None else u""
        typ = B.elem_name(sym) if sym is not None else u""
        std = P.get_text(sym, P.FAMILY_ITEM) if sym is not None and not role else None      # Prepare Family
        key = RM.recognize(_cat(e), fam, typ, role or std or None)
        if key != RM.IGNORE:
            items.append((e, key, fam, typ, "tag" if role else "name", rid))
    return items, doors


def nearby_piping(doc, room):
    """Host-model piping near the room, including space above and below the room."""
    bb = room.get_BoundingBox(None)
    if bb is None:
        raise ValueError(u"The room has no bounding box; existing piping cannot be checked.")
    outline = Outline(XYZ(bb.Min.X - 1.0, bb.Min.Y - 1.0, bb.Min.Z - 4.0),
                      XYZ(bb.Max.X + 1.0, bb.Max.Y + 1.0, bb.Max.Z + 4.0))
    cats = List[BuiltInCategory]()
    for cat in (BuiltInCategory.OST_PipeCurves, BuiltInCategory.OST_FlexPipeCurves,
                BuiltInCategory.OST_PipeFitting, BuiltInCategory.OST_PipeAccessory):
        cats.Add(cat)
    phase = TR.phase_of(room)
    elements = (FilteredElementCollector(doc).WherePasses(ElementMulticategoryFilter(cats))
                .WherePasses(BoundingBoxIntersectsFilter(outline)).WhereElementIsNotElementType())
    return sorted(B.eid_val(e.Id) for e in elements if TR.stands(e, phase))


def measure(items, fr, W, D, base=None):
    """The candidates standing in the room as Found, measured in frame fr. base: the RoomFrame they were placed
    in (for what was changed since)."""
    found = []
    for e, key, fam, typ, src, rid in items:
        pts = _points(e)
        if not pts:
            continue
        uv = [RM.to_frame(fr, p.X * FT, p.Y * FT) for p in pts]
        zs = [(p.Z - fr["z0"]) * FT for p in pts]
        box = (min(u for u, v in uv), min(v for u, v in uv), max(u for u, v in uv), max(v for u, v in uv),
               min(zs), max(zs))
        out = not RM.in_room(box, W, D)
        if out and (rid is None or not RM.in_room(box, W, D, OUTSIDE)):
            continue
        f = RM.Found(B.eid_val(e.Id), key, box, fam, typ, _cat(e), src)
        f.outside = out
        f.rid = rid
        if rid is not None:
            f.rec = TR.record(e)
            if base is not None:
                f.at = B.frame_coords(base, B.element_point(e))
                f.turn = B.direction(e, base)
        found.append(f)
    return found


def room_door(doors, fr, W, D):
    """(rules door dict, door element) of the door standing in the room's walls, or (None, None)."""
    best = None
    for e in doors:
        loc = getattr(e.Location, "Point", None)
        if loc is None:
            continue
        u, v = RM.to_frame(fr, loc.X * FT, loc.Y * FT)
        wall = RM.nearest_wall(u, v, W, D)
        off = {"back": abs(v), "front": abs(D - v), "left": abs(u), "right": abs(W - u)}[wall]
        along_ok = (-6.0 <= u <= W + 6.0) if wall in ("back", "front") else (-6.0 <= v <= D + 6.0)
        if off > 18.0 or not along_ok:
            continue
        if best is None or off < best[0]:
            best = (off, e)
    if best is None:
        return None, None
    e = best[1]
    loc, fo, ho = e.Location.Point, e.FacingOrientation, e.HandOrientation
    return RM.door_in_frame(fr, W, D, (loc.X * FT, loc.Y * FT), (fo.X, fo.Y), (ho.X, ho.Y), _door_width(e)), e


def sort_found(found, rid):
    """(tool, mine, extra): the items the tool placed here {key: Found}; yours that stand in for one it does
    not have here {key: Found}; everything else - not recognized, or a second one of something."""
    tool, mine, extra = {}, {}, []
    rest = []
    for f in found:
        if rid is not None and f.rid == rid and f.source == "tag" and not (f.rec or {}).get("own"):
            o = tool.get(f.key)
            if o is None:
                tool[f.key] = f
                continue
            # two with the same tag: you copied it. The one nearest to where it was placed is the original.
            at = (f.rec or {}).get("at")
            if at is not None and None not in (f.at, o.at) and EM.dist(at, f.at) < EM.dist(at, o.at):
                tool[f.key], f = f, o
            extra.append(f)
        elif not f.outside:
            rest.append(f)
    for f in rest:
        if f.key not in (None, "grab") and f.key not in tool and f.key not in mine:
            mine[f.key] = f
        else:
            extra.append(f)
    return tool, mine, extra


def changes(found, settings, rid):
    """What you did to a placed restroom: [(key or None, what, element id or None)]. Empty for a room the tool
    did not place."""
    if rid is None:
        return []
    tool, mine, extra = sort_found(found, rid)
    out = []
    for key, f in sorted(tool.items()):
        what = EM.change(f.rec, f.at, f.turn, f.family, f.type_name)
        if what:
            out.append((key, what, f.elem_id))
    for key in EM.deleted((settings or {}).get("pos"), set(tool) | set(mine)):
        out.append((key, u"removed", None))
    for key, f in sorted(mine.items()):
        out.append((key, u"yours: {0}".format(f.name), f.elem_id))
    for f in extra:
        out.append((None, u"added: {0}".format(f.name), f.elem_id))
    return out


def read_room(doc, room, cfg_kw=None):
    rr = RoomRead()
    rr.room_id = B.eid_val(room.Id)
    rr.watch.add(rr.room_id)
    try:
        rr.name = u"{0} {1}".format(room.Number or u"", B.elem_name(room) or u"").strip()
    except Exception:
        rr.name = u"Room"
    if room.Area <= 0:
        rr.message = u"The room is not placed or not enclosed."
        return rr
    bnd, walls = boundary_xy(room)
    if not bnd:
        rr.message = u"The room has no boundary."
        return rr
    rr.watch |= walls
    rr.walls = set(walls)
    z0 = room.Level.Elevation if room.Level is not None else 0.0

    bb = room.get_BoundingBox(None)
    items, doors = candidates(doc, bb.Min, bb.Max, phase=TR.phase_of(room))
    wc, rid = None, None
    for e, key, _f, _t, _s, erid in items:
        rid = rid or erid
        if key == "wc" and wc is None:
            wc = e
    fr = RM.room_frame(bnd, [(p.X * FT, p.Y * FT) for p in _points(wc)] if wc is not None else None)
    fr["z0"] = z0
    rr.frame = fr
    W, D = fr["W"], fr["D"]
    rr.W, rr.D = W, D
    rr.boundary = [RM.to_frame(fr, x, y) for x, y in bnd]

    rr.rid = rid
    marker, base = B.find_marker(doc, rid, B.element_point(wc) if wc is not None else None, room.Level)
    rr.found = found = measure(items, fr, W, D, base)
    rr.watch |= set(f.elem_id for f in found)
    rr.settings = (TR.record(marker) or {}).get("settings") if marker is not None else None
    rr.changes = changes(found, rr.settings, rid)

    door, door_elem = room_door(doors, fr, W, D)
    if door_elem is not None:
        rr.door_id = B.eid_val(door_elem.Id)
        rr.watch.add(rr.door_id)

    kw = dict(cfg_kw or {})
    if door is not None and kw.get("corridor_w") is None:
        try:
            rr.corridor = corridor_rays(doc, rr, door_elem, door)
        except Exception:
            rr.corridor = None
        if rr.corridor is not None:
            kw["corridor_w"] = rr.corridor["depth"] if rr.corridor["depth"] is not None else RAY_RANGE
    sc, cfg, unknown = RM.build_scene(W, D, door, found, kw)
    if fr["rect"] < 0.97:
        sc.outline = rr.boundary          # the turning circle must fit the real outline, not the rectangle
    rr.scene, rr.cfg, rr.unknown = sc, cfg, unknown
    # what is missing is said only of a restroom the tool placed; in any other room Check asks for nothing
    rr.checks = (RM.fixture_presence_checks(sc) if rid else []) + R.check(sc)
    co = rr.corridor
    if co is not None:
        hits = len([r for r in co["rays"] if r[2] is not None])
        if co["depth"] is None:
            txt = u"Corridor outside the door measured by {0} rays: open floor for {1:g}'+".format(
                len(co["rays"]), RAY_RANGE / 12.0)
        else:
            txt = u'Corridor outside the door measured by {0} rays ({1} hit): {2:g}" clear, {3:g}" needed'.format(
                len(co["rays"]), hits, round(co["depth"], 1), co["need"])
        rr.checks.append(R.Check(co["depth"] is None or co["depth"] >= co["need"] - 0.01, "ADA 404.2.4", txt,
                                 zone="corridor"))
    rr.ok = True
    if fr["rect"] < 0.97:
        rr.message = u"The room is not rectangular ({0:.0%} of its bounding rectangle): checks use the rectangle (the turning circle uses the real outline).".format(
            fr["rect"])
    return rr


def read_space(doc, room, wall):
    """An existing room to lay a restroom out in, seen from its corridor wall (see roommodel.corridor_view):
    dict(room, wall, name, level, along, deep, wall_t, a / R / Y (XYZ: the corner at the viewer's left on the
    wall's room face, along the wall to the right, into the room), door (dict(hinge, leaf, swing) or None),
    door_id, obstacles ((name, (x0, y0, x1, y1, z0, z1), id)...)); sizes in inches between the wall faces.
    Raises ValueError with a message for the user when the room cannot be used."""
    if room is None or room.Area <= 0:
        raise ValueError(u"The room is not enclosed. Close its walls, then pick it again.")
    bnd, _walls = boundary_xy(room)
    if not bnd:
        raise ValueError(u"The room has no boundary.")
    crv = getattr(wall.Location, "Curve", None)
    if crv is None or crv.GetType().Name != "Line":
        raise ValueError(u"Pick a straight corridor wall.")
    fr = RM.room_frame(bnd)
    fr["z0"] = room.Level.Elevation if room.Level is not None else 0.0
    W, D = fr["W"], fr["D"]
    if fr["rect"] < 0.97:
        raise ValueError(u"The room is not a rectangle ({0:.0%} of one). Press Esc when asked "
                         u"for the room and draw a line instead.".format(fr["rect"]))
    p, d = crv.Evaluate(0.5, True), crv.Direction
    side = RM.side_of(fr, W, D, (p.X * FT, p.Y * FT), (d.X, d.Y), wall.Width * FT)
    if side is None:
        raise ValueError(u"That wall is not a wall of the room you picked.")
    bb = room.get_BoundingBox(None)
    items, doors = candidates(doc, bb.Min, bb.Max, phase=TR.phase_of(room))
    found = [f for f in measure(items, fr, W, D) if not f.outside]
    if [f for f in found if f.rid is not None]:
        raise ValueError(u"There is a restroom in this room already: open it with Edit layout.")
    door, door_elem = room_door(doors, fr, W, D)
    if door is not None and door["wall"] != side:
        raise ValueError(u"The room's door is in another wall. Pick that wall as the corridor wall, or move the door "
                         u"first.")
    a, r, y, along, deep, to_view = RM.corridor_view(fr, W, D, side)
    z = fr["z0"]
    sp = dict(room=room.Id, wall=wall.Id, level=room.Level, along=along, deep=deep, wall_t=wall.Width * FT,
              a=XYZ(a[0] / FT, a[1] / FT, z), R=XYZ(r[0], r[1], 0.0), Y=XYZ(y[0], y[1], 0.0), door=None,
              door_id=door_elem.Id if door_elem is not None else None,
              name=u"{0} {1}".format(room.Number or u"", B.elem_name(room) or u"").strip(), found=found)
    if door is not None:
        hx = to_view(*L.wall_point(side, door["hinge_a"], 0.0, W, D))[0]
        lx = to_view(*L.wall_point(side, door["latch_a"], 0.0, W, D))[0]
        sp["door"] = dict(hinge=hx, left=hx < lx, leaf=door["leaf"], swing=door["swing"])
    obs = []
    sp["wc"] = None                  # a WC that stands there: the layout is held to it (layout.room_layouts)
    for f in found:
        (x0, y0), (x1, y1) = to_view(f.box[0], f.box[1]), to_view(f.box[2], f.box[3])
        box = (min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1), f.box[4], f.box[5])
        if f.key == "wc" and sp["wc"] is None:
            sp["wc"] = (f.name, box, f.elem_id)
            continue
        obs.append((f.name, box, f.elem_id))
    sp["obstacles"] = tuple(obs)
    return sp


def frame_point(rr, u, v, z=0.0):
    """Model XYZ (feet) of a frame point (inches)."""
    x, y = RM.from_frame(rr.frame, u, v)
    return XYZ(x / FT, y / FT, rr.frame["z0"] + z / FT)
