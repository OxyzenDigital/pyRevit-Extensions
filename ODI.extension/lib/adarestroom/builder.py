# -*- coding: utf-8 -*-
"""Place an ADA restroom Layout in the Revit model.

Frame: the user picks the corner where the wet wall meets the grab-bar wall on
the FACE OF THE BASE WALLS. Thin finish walls are built inward from there, so
finish + base walls form the finished room. All Layout values are finished
clear dimensions (inches); this module converts to feet.

Each room is a set of ordinary elements - finish walls, floor finish, ceiling,
fixtures, accessories, reference planes, lights, exhaust fan and optional rough-in
pipes - that carry the same ODI Restroom ID (track.py); no group holds them, so you
move, swap and delete them freely. Base walls (optional) are built once for a whole
row. The clearances are shared 'ODI - Clearance Zone' instances
(odishared.clearance), each linked to the fixture or door it belongs to.
"""

import math
import re
import uuid

from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    Ceiling,
    CeilingType,
    Color,
    CompoundStructure,
    CompoundStructureLayer,
    CurveLoop,
    ElementId,
    ElementTransformUtils,
    FamilyInstance,
    FamilyPlacementType,
    FillGrid,
    FillPattern,
    FillPatternElement,
    FillPatternHostOrientation,
    FillPatternTarget,
    FilteredElementCollector,
    Floor,
    FloorType,
    GeometryInstance,
    Line,
    Mesh,
    Material,
    MaterialFunctionAssignment,
    Options,
    PlanarFace,
    Plane,
    ReferencePlane,
    Solid,
    StorageType,
    Transaction,
    TransactionStatus,
    UV,
    ViewDetailLevel,
    ViewPlan,
    ViewType,
    Wall,
    WallKind,
    WallType,
    WallUtils,
    XYZ,
)
from Autodesk.Revit.DB.Structure import StructuralType

from adarestroom import catalog as C
from adarestroom import editmath as EM
from adarestroom import layout as L
from adarestroom import track as TR
from adarestroom.track import FRAME_U, FRAME_V, SOURCE, parse_tag, tag    # used as B.*
from odishared import clearance as CL

IN = 1.0 / 12.0
DEFAULT_PARTITION_IN = 4.875     # 3-5/8" stud + 2 layers 5/8" GWB
DEFAULT_CHASE_IN = 8.0           # wet-wall cavity when base walls are not built


def eid_val(eid):
    return eid.Value if hasattr(eid, "Value") else eid.IntegerValue


def elem_name(e):
    try:
        p = e.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
        if p and p.HasValue:
            return p.AsString() or ""
    except Exception:
        pass
    try:
        return e.Name or ""
    except Exception:
        return ""


# ---------------------------------------------------------------------------
# Frame
# ---------------------------------------------------------------------------
class RoomFrame(object):
    """Maps layout (u, v, z inches, finished interior) to model XYZ (feet).

    origin: base-wall face corner; U along the wet wall; V into the room.
    t_in: finish wall thickness (finished face is t_in inside the base faces).
    """

    def __init__(self, origin, u_vec, v_vec, level, t_in):
        self.origin = origin
        self.U = XYZ(u_vec.X, u_vec.Y, 0.0).Normalize()
        self.V = XYZ(v_vec.X, v_vec.Y, 0.0).Normalize()
        self.level = level
        self.t = t_in
        self.right_handed = self.U.CrossProduct(self.V).Z > 0.0

    def pt(self, u, v, z=0.0):
        a = (u + self.t) * IN
        b = (v + self.t) * IN
        return XYZ(self.origin.X + self.U.X * a + self.V.X * b,
                   self.origin.Y + self.U.Y * a + self.V.Y * b,
                   self.level.Elevation + z * IN)

    def vec(self, du, dv):
        return XYZ(self.U.X * du + self.V.X * dv, self.U.Y * du + self.V.Y * dv, 0.0)

    def shifted(self, du_in):
        o = XYZ(self.origin.X + self.U.X * du_in * IN, self.origin.Y + self.U.Y * du_in * IN, self.origin.Z)
        return RoomFrame(o, self.U, self.V, self.level, self.t)


# ---------------------------------------------------------------------------
# Materials / types
# ---------------------------------------------------------------------------
def grid_pattern(doc, name, du_in, dv_in):
    for fpe in FilteredElementCollector(doc).OfClass(FillPatternElement):
        if fpe.Name == name:
            return fpe.Id
    fp = FillPattern(name, FillPatternTarget.Model, FillPatternHostOrientation.ToHost)
    g1 = FillGrid()
    g1.Angle = 0.0
    g1.Offset = dv_in * IN
    g1.Origin = UV(0.0, 0.0)
    g2 = FillGrid()
    g2.Angle = math.pi / 2.0
    g2.Offset = du_in * IN
    g2.Origin = UV(0.0, 0.0)
    grids = List[FillGrid]()
    grids.Add(g1)
    grids.Add(g2)
    fp.SetFillGrids(grids)
    return FillPatternElement.Create(doc, fp).Id


def material(doc, name, rgb, pattern_id=None):
    for m in FilteredElementCollector(doc).OfClass(Material):
        if m.Name == name:
            return m.Id
    mid = Material.Create(doc, name)
    m = doc.GetElement(mid)
    m.Color = Color(rgb[0], rgb[1], rgb[2])
    if pattern_id is not None:
        try:
            m.SurfaceForegroundPatternId = pattern_id
        except Exception:
            pass
    return mid


def _single_layer(thk_in, mat_id, is_wall=True):
    layers = List[CompoundStructureLayer]()
    layers.Add(CompoundStructureLayer(thk_in * IN, MaterialFunctionAssignment.Finish1, mat_id))
    cs = CompoundStructure.CreateSimpleCompoundStructure(layers)
    if not is_wall:
        from Autodesk.Revit.DB import EndCapCondition, OpeningWrappingCondition
        cs.EndCap = EndCapCondition.NoEndCap
        cs.OpeningWrapping = getattr(OpeningWrappingCondition, "None")
    return cs


def _clear_type_mark(et):
    try:
        p = et.get_Parameter(BuiltInParameter.ALL_MODEL_TYPE_MARK)
        if p is not None and not p.IsReadOnly:
            p.Set("")
    except Exception:
        pass


def finish_wall_type(doc, opt):
    name = u"ODI - RR Finish - {0}".format(opt.Label.split("(")[0].strip())
    base = None
    for wt in FilteredElementCollector(doc).OfClass(WallType):
        if elem_name(wt) == name:
            return wt
        if wt.Kind == WallKind.Basic and base is None:
            base = wt
    if base is None:
        raise Exception("No Basic wall type in the project to duplicate.")
    pat = grid_pattern(doc, 'ODI - 4"x12" Tile', 12.0, 4.0) if "tile" in opt.Key else None
    wt = base.Duplicate(name)
    _clear_type_mark(wt)
    wt.SetCompoundStructure(_single_layer(opt.thickness, material(doc, opt.material, opt.rgb, pat)))
    return wt


def floor_finish_type(doc, opt):
    name = u"ODI - RR Floor - {0}".format(opt.Label.split("(")[0].strip())
    base = None
    for ft in FilteredElementCollector(doc).OfClass(FloorType):
        if elem_name(ft) == name:
            return ft
        try:
            if base is None and ft.GetCompoundStructure() is not None and not ft.IsFoundationSlab:
                base = ft
        except Exception:
            pass
    if base is None:
        raise Exception("No compound Floor type in the project to duplicate.")
    pat = None
    if opt.grid:
        pat = grid_pattern(doc, u'ODI - {0:g}"x{1:g}" Floor Tile'.format(opt.grid[0], opt.grid[1]), opt.grid[0], opt.grid[1])
    ft = base.Duplicate(name)
    _clear_type_mark(ft)
    ft.SetCompoundStructure(_single_layer(opt.thickness, material(doc, opt.material, opt.rgb, pat), is_wall=False))
    return ft


def ceiling_type(doc, opt):
    name = u"ODI - RR Ceiling - {0}".format(opt.Label)
    base = None
    for ct in FilteredElementCollector(doc).OfClass(CeilingType):
        if elem_name(ct) == name:
            return ct
        try:
            if base is None and ct.GetCompoundStructure() is not None:
                base = ct
        except Exception:
            pass
    if base is None:
        return None
    pat = grid_pattern(doc, 'ODI - 2x2 Ceiling Grid', 24.0, 24.0) if opt.grid else None
    ct = base.Duplicate(name)
    _clear_type_mark(ct)
    try:
        cs = _single_layer(opt.thickness, material(doc, opt.material, opt.rgb, pat), is_wall=False)
        ct.SetCompoundStructure(cs)
    except Exception:
        pass
    return ct


# ---------------------------------------------------------------------------
# Element helpers
# ---------------------------------------------------------------------------
def add_frame_markers(doc, fr, rid):
    """Two short reference planes from the base-wall corner along U and V: copied, moved, turned or mirrored
    with the room, they tell its frame later. The U marker also holds the settings (store_settings)."""
    view = plan_view_for_refplanes(doc)
    out = []
    o = XYZ(fr.origin.X, fr.origin.Y, fr.level.Elevation)
    for key, d, label in ((FRAME_U, fr.U, "frame U"), (FRAME_V, fr.V, "frame V")):
        rp = doc.Create.NewReferencePlane(o, o.Add(d), XYZ.BasisZ, view)
        try:
            rp.Name = u"RR {0} - {1}".format(rid, label)
        except Exception:
            pass
        tag(rp, rid, key)
        out.append(rp)
    return out


def frame_from_markers(doc, member_ids):
    """(origin, U, V) from the frame reference planes among a room's elements, or None."""
    got = {}
    for mid in member_ids:
        e = doc.GetElement(mid)
        if isinstance(e, ReferencePlane):
            k = parse_tag(e)[1]
            if k in (FRAME_U, FRAME_V):
                got[k] = e
    if len(got) < 2:
        return None
    return marker_frame(got[FRAME_U], got[FRAME_V])


def marker_frame(pu, pv):
    o = pu.BubbleEnd
    U = pu.FreeEnd.Subtract(o)
    V = pv.FreeEnd.Subtract(pv.BubbleEnd)
    return XYZ(o.X, o.Y, 0.0), XYZ(U.X, U.Y, 0.0).Normalize(), XYZ(V.X, V.Y, 0.0).Normalize()


def markers(doc):
    """{restroom ID: [(U marker, V marker or None)]}: one pair per room. Copied rooms share their ID until they
    are updated; a pair shares its corner."""
    us, vs = [], []
    for e in FilteredElementCollector(doc).OfClass(ReferencePlane):
        rid, role = parse_tag(e)
        if role == FRAME_U:
            us.append((rid, e))
        elif role == FRAME_V:
            vs.append((rid, e))
    out = {}
    for rid, pu in us:
        near = [(p.BubbleEnd.DistanceTo(pu.BubbleEnd), p) for r_, p in vs if r_ == rid]
        near = [x for x in near if x[0] < 0.1]
        out.setdefault(rid, []).append((pu, min(near, key=lambda x: x[0])[1] if near else None))
    return out


def find_marker(doc, rid, pt, level):
    """(U marker, RoomFrame it was placed in) of the restroom `rid` nearest to pt, or (None, None)."""
    if rid is None or level is None:
        return None, None
    pairs = [(pu, pv) for pu, pv in markers(doc).get(rid, ()) if pv is not None]
    if not pairs:
        return None, None
    if pt is not None:
        pairs.sort(key=lambda m: math.hypot(m[0].BubbleEnd.X - pt.X, m[0].BubbleEnd.Y - pt.Y))
    pu, pv = pairs[0]
    o, U, V = marker_frame(pu, pv)
    t = ((TR.record(pu) or {}).get("settings") or {}).get("t") or 0.0
    return pu, RoomFrame(o, U, V, level, t)


def frame_from_finish_walls(doc, member_ids):
    """Fallback for restrooms built before frame markers: the back (wet) and left (WC side) finish
    walls. Returns (origin, U, V, t_in, W_in, D_in) or None."""
    walls = {}
    for mid in member_ids:
        e = doc.GetElement(mid)
        if isinstance(e, Wall):
            rid, role = parse_tag(e)
            if role in ("finish_wall_back", "finish_wall_left"):
                walls[role] = e
    if len(walls) < 2:
        return None
    bw, lw = walls["finish_wall_back"], walls["finish_wall_left"]
    t = bw.Width / IN
    bc, lc = bw.Location.Curve, lw.Location.Curve
    b0, b1 = bc.GetEndPoint(0), bc.GetEndPoint(1)
    l0, l1 = lc.GetEndPoint(0), lc.GetEndPoint(1)
    # left wall runs v = 0..D at u = -t/2; back wall runs u = -t..W+t at v = -t/2
    lmid = XYZ((l0.X + l1.X) / 2.0, (l0.Y + l1.Y) / 2.0, 0.0)
    if XYZ(b1.X - lmid.X, b1.Y - lmid.Y, 0).GetLength() < XYZ(b0.X - lmid.X, b0.Y - lmid.Y, 0).GetLength():
        b0, b1 = b1, b0
    U = XYZ(b1.X - b0.X, b1.Y - b0.Y, 0.0)
    W = U.GetLength() / IN - 2.0 * t
    U = U.Normalize()
    bmid = XYZ((b0.X + b1.X) / 2.0, (b0.Y + b1.Y) / 2.0, 0.0)
    if XYZ(l1.X - bmid.X, l1.Y - bmid.Y, 0).GetLength() < XYZ(l0.X - bmid.X, l0.Y - bmid.Y, 0).GetLength():
        l0, l1 = l1, l0
    V = XYZ(l1.X - l0.X, l1.Y - l0.Y, 0.0)
    D = V.GetLength() / IN
    V = V.Normalize()
    # back wall start is at u = -t, v = -t/2  ->  base corner = start - (t/2) V  (u = -t, v = -t)
    o = XYZ(b0.X - V.X * t / 2.0 * IN, b0.Y - V.Y * t / 2.0 * IN, 0.0)
    return o, U, V, t, W, D


def frame_coords(fr, p):
    """Model point -> layout (u, v, z) inches in frame fr."""
    d = XYZ(p.X - fr.origin.X, p.Y - fr.origin.Y, 0.0)
    return (round(d.DotProduct(fr.U) / IN - fr.t, 2), round(d.DotProduct(fr.V) / IN - fr.t, 2),
            round((p.Z - fr.level.Elevation) / IN, 2))


def element_point(e):
    loc = getattr(e, "Location", None)
    pt = getattr(loc, "Point", None)
    if pt is not None:
        return pt
    crv = getattr(loc, "Curve", None)
    if crv is not None:
        return crv.Evaluate(0.5, True)
    bb = e.get_BoundingBox(None)
    if bb is not None:
        return (bb.Min + bb.Max) * 0.5
    return None


def member_positions(doc, member_ids, fr, keys):
    """{role: (u, v, z)} for the elements tagged with one of `keys` (layout item keys)."""
    out = {}
    for mid in member_ids:
        e = doc.GetElement(mid)
        if e is None:
            continue
        _rid, role = parse_tag(e)
        if role in keys and role not in out:
            p = element_point(e)
            if p is not None:
                out[role] = frame_coords(fr, p)
    return out


def rect_loop(fr, u0, v0, u1, v1, z=0.0):
    pts = [fr.pt(u0, v0, z), fr.pt(u1, v0, z), fr.pt(u1, v1, z), fr.pt(u0, v1, z)]
    loop = CurveLoop()
    for i in range(4):
        loop.Append(Line.CreateBound(pts[i], pts[(i + 1) % 4]))
    return loop


def make_wall(doc, fr, a, b, type_id, height_in, base_off_in=0.0):
    w = Wall.Create(doc, Line.CreateBound(a, b), type_id, fr.level.Id, height_in * IN, base_off_in * IN, False, False)
    for end in (0, 1):
        try:
            WallUtils.DisallowWallJoinAtEnd(w, end)
        except Exception:
            pass
    return w


def set_param(elem, name, value):
    p = elem.LookupParameter(name)
    if p is None or p.IsReadOnly:
        return False
    try:
        if isinstance(value, bool):
            p.Set(1 if value else 0)
        elif isinstance(value, (int, float)):
            p.Set(float(value))
        else:
            p.Set(value)
        return True
    except Exception:
        return False


def rotate_to(doc, inst, pt, n_world):
    """Rotate inst about pt so the family's local -Y points along n_world."""
    ang = math.atan2(n_world.X, -n_world.Y)
    if abs(ang) > 1e-9:
        axis = Line.CreateBound(pt, XYZ(pt.X, pt.Y, pt.Z + 1.0))
        ElementTransformUtils.RotateElement(doc, inst.Id, axis, ang)


def place_point_family(doc, symbol, pt, level, elev_in=0.0):
    if not symbol.IsActive:
        symbol.Activate()
        doc.Regenerate()
    inst = doc.Create.NewFamilyInstance(XYZ(pt.X, pt.Y, level.Elevation), symbol, level, StructuralType.NonStructural)
    if abs(elev_in) > 1e-9:
        for bip in (BuiltInParameter.INSTANCE_ELEVATION_PARAM, BuiltInParameter.INSTANCE_FREE_HOST_OFFSET_PARAM):
            p = inst.get_Parameter(bip)
            if p and not p.IsReadOnly:
                p.Set(elev_in * IN)
                break
    return inst


def host_face_ref(host, want_normal):
    opt = Options()
    opt.ComputeReferences = True
    best, best_dot = None, 0.5
    try:
        stack = list(host.get_Geometry(opt))
    except Exception:
        return None, None
    while stack:
        g = stack.pop()
        if isinstance(g, GeometryInstance):
            stack.extend(list(g.GetInstanceGeometry()))
            continue
        if not isinstance(g, Solid):
            continue
        for f in g.Faces:
            if isinstance(f, PlanarFace) and f.Reference is not None:
                d = f.FaceNormal.DotProduct(want_normal)
                if d > best_dot:
                    best, best_dot = f, d
    if best is None:
        return None, None
    return best.Reference, best


def place_ceiling_family(doc, symbol, pt, level, h_in, ceiling, ref_dir):
    """Face-based on the ceiling underside when possible, else level-based at h_in."""
    if not symbol.IsActive:
        symbol.Activate()
        doc.Regenerate()
    ptype = symbol.Family.FamilyPlacementType
    if ptype == FamilyPlacementType.WorkPlaneBased and ceiling is not None:
        ref, face = host_face_ref(ceiling, XYZ(0, 0, -1))
        if ref is not None:
            try:
                proj = face.Project(pt)
                p = proj.XYZPoint if proj is not None else pt
                return doc.Create.NewFamilyInstance(ref, p, ref_dir, symbol)
            except Exception:
                pass
    if ptype == FamilyPlacementType.OneLevelBasedHosted and ceiling is not None:
        try:
            return doc.Create.NewFamilyInstance(XYZ(pt.X, pt.Y, level.Elevation + h_in * IN), symbol, ceiling,
                                                level, StructuralType.NonStructural)
        except Exception:
            pass
    return place_point_family(doc, symbol, pt, level, h_in)


# ---------------------------------------------------------------------------
# User families ("use your own"): place by their placement type, then fit them to
# the planned slot from their real geometry - centred on the item, back on the wall
# face, bottom at the planned mounting height.
# ---------------------------------------------------------------------------
FIXTURE_KEYS = ("wc", "lav", "urinal", "floor_drain")


def _geom_points(elem):
    opt = Options()
    opt.DetailLevel = ViewDetailLevel.Fine
    pts = []

    def walk(geo):
        if geo is None:
            return
        for g in geo:
            if isinstance(g, GeometryInstance):
                walk(g.GetInstanceGeometry())
            elif isinstance(g, Solid):
                for e in g.Edges:
                    pts.extend(list(e.Tessellate()))
            elif isinstance(g, Mesh):
                pts.extend(list(g.Vertices))
    walk(elem.get_Geometry(opt))
    return pts


def _fit(doc, inst, origin, t, n, lvl_z, z_bottom_in, move_normal=False, center_normal=False):
    """Move inst so its geometry is centred on origin along t (and n when center_normal), its back sits
    on origin along n (move_normal), and its bottom is z_bottom_in AFF (None = keep).
    Returns (size along t, size along n, height, back from the wall face after the move) in inches,
    or None without geometry."""
    pts = _geom_points(inst)
    if not pts:
        return None
    a = [p.Subtract(origin).DotProduct(t) for p in pts]
    b = [p.Subtract(origin).DotProduct(n) for p in pts]
    z = [p.Z for p in pts]
    mv = t.Multiply(-(min(a) + max(a)) / 2.0)
    if center_normal:
        mv = mv.Add(n.Multiply(-(min(b) + max(b)) / 2.0))
    elif move_normal:
        mv = mv.Add(n.Multiply(-min(b)))
    if z_bottom_in is not None:
        mv = mv.Add(XYZ(0.0, 0.0, (lvl_z + z_bottom_in * IN) - min(z)))
    if mv.GetLength() > 1e-6:
        ElementTransformUtils.MoveElement(doc, inst.Id, mv)
    back = min(b) + mv.DotProduct(n)
    return ((max(a) - min(a)) / IN, (max(b) - min(b)) / IN, (max(z) - min(z)) / IN, back / IN)


def _finish_wall_for(fin_walls, wall, pt):
    best, best_d = None, None
    for w in fin_walls.get(wall, []):
        try:
            d = w.Location.Curve.Distance(XYZ(pt.X, pt.Y, w.Location.Curve.GetEndPoint(0).Z))
        except Exception:
            continue
        if best_d is None or d < best_d:
            best, best_d = w, d
    return best


def place_substitute(doc, sym, fr, it, pt, n, fin_walls, notes, rec=None):
    """Place a user family for layout item `it` at pt (wall face point) facing n. rec: how it fits, for one prepared
    as the standard (standards.py).
    Returns (instance or None, [extra elements to keep, e.g. a host reference plane])."""
    if not sym.IsActive:
        sym.Activate()
        doc.Regenerate()
    lvl = fr.level
    extra = []
    ptype = sym.Family.FamilyPlacementType
    fixture = it.key in FIXTURE_KEYS
    z_bottom = (rec or {}).get("bottom") if fixture else it.z0
    on_level = ptype == FamilyPlacementType.OneLevelBased or (rec is not None and rec["mount"] == "level")
    if it.wall is None:                                        # floor item (floor drain)
        inst = place_point_family(doc, sym, pt, lvl)
        doc.Regenerate()
        _fit(doc, inst, pt, fr.U, fr.V, lvl.Elevation, None, center_normal=True)
        return inst, extra

    t = XYZ(-n.Y, n.X, 0.0)                                    # along the wall
    host = None if it.plane == "exterior" else _finish_wall_for(fin_walls, it.wall, pt)
    z_place = lvl.Elevation + (z_bottom or 0.0) * IN
    hosted = False
    if on_level:
        inst = place_point_family(doc, sym, pt, lvl)
        a = math.radians((rec or {}).get("turn") or 0.0)
        rotate_to(doc, inst, pt, XYZ(n.X * math.cos(a) - n.Y * math.sin(a), n.X * math.sin(a) + n.Y * math.cos(a), 0.0))
    elif ptype == FamilyPlacementType.OneLevelBasedHosted:
        if host is None:
            notes.append(u"{0}: {1} is wall-hosted and needs a finish wall here (choose a wall finish) - "
                         u"skipped.".format(it.key, sym.FamilyName))
            return None, extra
        inst = doc.Create.NewFamilyInstance(XYZ(pt.X, pt.Y, z_place), sym, host, lvl, StructuralType.NonStructural)
        doc.Regenerate()
        if inst.FacingOrientation.DotProduct(n) < 0.0 and inst.CanFlipFacing:
            inst.flipFacing()
        hosted = True
    elif ptype == FamilyPlacementType.WorkPlaneBased:
        ref = None
        if host is not None:
            ref, _face = host_face_ref(host, n)
        if ref is None:
            view = plan_view_for_refplanes(doc)
            rp = doc.Create.NewReferencePlane(pt.Subtract(t), pt.Add(t), XYZ.BasisZ, view)
            if rp.Normal.DotProduct(n) < 0.0:
                rp.Flip()
            try:
                rp.Name = u"RR host - {0}".format(it.key)
            except Exception:
                pass
            extra.append(rp)
            ref = rp.GetReference()
        inst = doc.Create.NewFamilyInstance(ref, XYZ(pt.X, pt.Y, z_place), t, sym)
        hosted = True
    else:
        notes.append(u"{0}: {1} has an unsupported placement type ({2}) - skipped.".format(
            it.key, sym.FamilyName, ptype))
        return None, extra

    for k, val in it.params.items():
        if k == "Length":
            set_param(inst, "Length", val * IN)
    doc.Regenerate()
    size = _fit(doc, inst, pt, t, n, lvl.Elevation, z_bottom, move_normal=not hosted)
    if size is None:
        notes.append(u"{0}: {1} has no 3D geometry to fit; placed at its insertion point.".format(
            it.key, sym.FamilyName))
        return inst, extra
    w, proj, h, back = size
    if back < -0.5:
        notes.append(u'{0}: your {1} sits {2:.1f}" into the wall - fine for a recessed / semi-recessed unit, '
                     u"otherwise check the family's host face.".format(it.key, sym.FamilyName, -back))
        proj = max(proj + back, 0.0)              # only the part in front of the wall protrudes
    if w > it.width + 1.0:
        notes.append(u'{0}: your {1} is {2:.1f}" wide (planned {3:g}") - check the neighbours on that wall.'.format(
            it.key, sym.FamilyName, w, it.width))
    if fixture and proj > it.proj + 1.0:
        notes.append(u'{0}: your {1} projects {2:.1f}" (planned {3:g}") - re-check the clear floor spaces.'.format(
            it.key, sym.FamilyName, proj, it.proj))
    top = (it.z0 if z_bottom is not None else 0.0) + h
    if (not fixture and proj > C.PROTRUSION_MAX + 0.25 and top > 27.0 and (z_bottom or 0.0) < 80.0
            and it.plane == "wall"):
        notes.append(u'{0}: your {1} projects {2:.1f}" - ADA 307.2 allows 4" max between 27" and 80" AFF.'.format(
            it.key, sym.FamilyName, proj))
    return inst, extra


def plan_view_for_refplanes(doc):
    av = doc.ActiveView
    if av is not None and av.ViewType in (ViewType.FloorPlan, ViewType.CeilingPlan, ViewType.EngineeringPlan,
                                          ViewType.ThreeD, ViewType.Section, ViewType.Elevation):
        return av
    for v in FilteredElementCollector(doc).OfClass(ViewPlan):
        if not v.IsTemplate:
            return v
    return av


# ---------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------
class BuildOptions(object):
    def __init__(self, **kw):
        self.wall_finish = kw.get("wall_finish", C.WALL_FINISHES[0])
        self.floor_finish = kw.get("floor_finish", C.FLOOR_FINISHES[0])
        self.ceiling = kw.get("ceiling", C.CEILINGS[0])
        self.ceiling_h = float(kw.get("ceiling_h", 96.0))
        self.base_walls = bool(kw.get("base_walls", False))
        self.base_wall_type = kw.get("base_wall_type", None)      # WallType
        self.wall_t = kw.get("wall_t", None)                      # inches: the walls that are there already
        self.door_symbol = kw.get("door_symbol", None)            # FamilySymbol
        self.light_symbol = kw.get("light_symbol", None)          # FamilySymbol or None -> ODI troffer
        self.clearances = bool(kw.get("clearances", True))
        self.ref_planes = bool(kw.get("ref_planes", True))
        self.pipes = bool(kw.get("pipes", True))
        self.count = int(kw.get("count", 1))
        self.partition_in = float(kw.get("partition_in", DEFAULT_PARTITION_IN))
        self.mirror_alternate = bool(kw.get("mirror_alternate", False))
        self.room_name = kw.get("room_name", u"RESTROOM")
        self.rooms = bool(kw.get("rooms", False))
        self.standards = {}                       # {ODI family: record} of the substitutes that are your standards
        self.substitutes = dict(kw.get("substitutes", None) or {})   # ODI family name -> user FamilySymbol
        self.dwv = bool(kw.get("dwv", False))     # drains / vents built as a network (dwv.py), not as stubs
        self.keep = set(kw.get("keep", ()))       # item keys whose model element is kept (edit), not built
        self.finish_walls = None                  # {wall: [Wall]} finish walls that stay (edit, same_finish)

    def base_t(self, default):
        """Thickness (inches) of the walls around the room: those placed, those there already, else default."""
        if self.base_walls and self.base_wall_type:
            return self.base_wall_type.Width / IN
        return self.wall_t or default


# ---------------------------------------------------------------------------
# Door size
# ---------------------------------------------------------------------------
DOOR_TOL = 0.25         # inches


def _width_param(e):
    """The element's own door width parameter (type or instance), or None."""
    for bip in (BuiltInParameter.DOOR_WIDTH, BuiltInParameter.FAMILY_WIDTH_PARAM):
        try:
            p = e.get_Parameter(bip)
        except Exception:
            p = None
        if p is not None and p.StorageType == StorageType.Double:
            return p
    return None


def door_width_in(e):
    """Leaf width in inches of a door instance (instance width first) or type; None when it has none."""
    for src in (e, getattr(e, "Symbol", None)):
        if src is None:
            continue
        p = _width_param(src)
        if p is not None and p.HasValue and p.AsDouble() > 0:
            return p.AsDouble() / IN
    return None


def _height_in(sym):
    for bip in (BuiltInParameter.DOOR_HEIGHT, BuiltInParameter.FAMILY_HEIGHT_PARAM):
        p = sym.get_Parameter(bip)
        if p is not None and p.HasValue and p.AsDouble() > 0:
            return p.AsDouble() / IN
    return None


def door_type_for(doc, sym, leaf_in, notes):
    """A type of sym's family whose leaf is leaf_in inches (inside a transaction): sym itself when it fits,
    else a sibling type of that width, else a duplicate of sym set to that width. Falls back to sym, with a
    note, when the family's width cannot be set by type (instance width is set after placing)."""
    if sym is None:
        return None
    w = door_width_in(sym)
    if w is None or abs(w - leaf_in) <= DOOR_TOL:
        return sym
    fam = sym.Family
    h0 = _height_in(sym)
    sibs = [doc.GetElement(sid) for sid in fam.GetFamilySymbolIds()]
    sibs = [s2 for s2 in sibs if door_width_in(s2) is not None and abs(door_width_in(s2) - leaf_in) <= DOOR_TOL]
    sibs.sort(key=lambda s2: abs((_height_in(s2) or 0.0) - (h0 or 0.0)))     # same height first
    if sibs:
        notes.append(u"Door: used type '{0}' ({1:g}\" leaf, as planned) instead of '{2}' ({3:g}\").".format(
            elem_name(sibs[0]), leaf_in, elem_name(sym), w))
        return sibs[0]
    p = _width_param(sym)
    if p is None or p.IsReadOnly:
        notes.append(u"Door: type '{0}' is {1:g}\" wide and its width cannot be changed; the layout planned "
                     u"{2:g}\" - pick a {2:g}\" door type.".format(elem_name(sym), w, leaf_in))
        return sym
    h = _height_in(sym)
    name = (u'{0:g}" x {1:g}"'.format(leaf_in, h) if h else u'{0:g}" leaf'.format(leaf_in))
    names = set(elem_name(doc.GetElement(i)) for i in fam.GetFamilySymbolIds())
    base, k = name, 2
    while name in names:
        name = u"{0} ({1})".format(base, k)
        k += 1
    try:
        s2 = sym.Duplicate(name)
        _width_param(s2).Set(leaf_in * IN)
        notes.append(u"Door: made type '{0}' of {1} ({2:g}\" leaf, as planned; '{3}' is {4:g}\").".format(
            name, fam.Name, leaf_in, elem_name(sym), w))
        return s2
    except Exception as ex:
        notes.append(u"Door: '{0}' is {1:g}\" wide, the layout planned {2:g}\"; a {2:g}\" type could not be "
                     u"made ({3}).".format(elem_name(sym), w, leaf_in, ex))
        return sym


def fit_door_instance(inst, leaf_in, notes):
    """Families with an instance width: set it. Note when the placed door still differs from the plan."""
    p = _width_param(inst)
    if p is not None and not p.IsReadOnly and abs(p.AsDouble() / IN - leaf_in) > DOOR_TOL:
        try:
            p.Set(leaf_in * IN)
        except Exception:
            pass
    w = door_width_in(inst)
    if w is not None and abs(w - leaf_in) > DOOR_TOL:
        notes.append(u"Door {0}: {1:g}\" leaf where the layout planned {2:g}\" - clearances assume {2:g}\".".format(
            eid_val(inst.Id), w, leaf_in))


def direction(e, fr):
    """Which way an element faces, degrees in the room's frame (None: it has no direction)."""
    v = getattr(e, "FacingOrientation", None) if isinstance(e, FamilyInstance) else None
    if v is None or math.hypot(v.X, v.Y) < 0.1:
        return None
    return round(math.degrees(math.atan2(v.X * fr.V.X + v.Y * fr.V.Y, v.X * fr.U.X + v.Y * fr.U.Y)), 2)


def make_record(e, fr, rid, role):
    p = element_point(e)
    rec = {"id": rid, "role": role, "at": list(frame_coords(fr, p)) if p is not None else None}
    if isinstance(e, FamilyInstance):
        rec.update(turn=direction(e, fr), fam=e.Symbol.FamilyName, typ=elem_name(e.Symbol))
    return rec


def write_records(doc, ids, fr):
    """Note on every placed element where it stands and what it is (see track.py)."""
    doc.Regenerate()
    for i in ids:
        e = doc.GetElement(i)
        rid, role = parse_tag(e)
        if not role or isinstance(e, ReferencePlane) and role in (FRAME_U, FRAME_V):
            continue
        try:
            TR.set_record(e, make_record(e, fr, rid, role))
        except Exception:
            pass                        # an element that takes no data: compared with nothing, not lost


def is_clearance_role(role):
    """Role of the 2D clearance detail items placed before the shared clearance zones (replaced on update)."""
    return bool(role) and (role == "turning" or role.startswith("clear_"))


def zone_list(lay, fr, owners, door_id):
    """The layout's clearances as shared zones. owners: {role: element id} of this room's elements."""
    clr = [(c.label, c.owner, c.rect, c.circle) for c in lay.clearances]
    clr.append((u"Door maneuvering clearance (ADA 404.2.4)", "door", lay.door["man"], None))
    bad = dict((c.zone, c.text) for c in lay.failures if c.zone)
    names = dict((it.key, it.label) for it in lay.items)
    names.update(wc=u"Water closet", lav=u"Lavatory", urinal=u"Urinal", door=u"Door", room=u"Room")
    ids = dict(owners, door=door_id or owners.get(FRAME_U), room=owners.get(FRAME_U))     # no door: the room's frame
    rot = math.atan2(fr.U.Y, fr.U.X)
    out = []
    for label, owner, r, circle in clr:
        m = re.match(r"(.*?)\s*\(([^()]*)\)$", label)
        name, code = m.groups() if m else (label, u"")
        if circle is not None:
            u, v, w, d = circle[0], circle[1], 2.0 * circle[2], 2.0 * circle[2]
        else:
            u, v, w, d = (r.u0 + r.u1) / 2.0, (r.v0 + r.v1) / 2.0, r.u1 - r.u0, r.v1 - r.v0
        c = fr.pt(u, v)
        out.append(CL.Zone(name, "ada", (c.X, c.Y), w, d, angle=rot, round=circle is not None,
                           owner=names.get(owner, owner), owner_key=owner, owner_id=ids.get(owner), code=code,
                           source=SOURCE, status=bad.get("turning" if circle is not None else owner, u"Clear")))
    return out


class Placed(object):
    """One room as built: its ID, frame and element ids (markers included)."""

    def __init__(self, rid, fr, ids):
        self.rid, self.fr, self.ids = rid, fr, list(ids)
        self.gid = self.ids[0] if self.ids else None          # the U marker: what edit.Info is found by


def place_clearances(doc, kit, lay, placed, level, t_in, notes):
    """Clearance zones of every placed room (its own frame, so mirrored rooms come out right)."""
    doc.Regenerate()
    doors = [(d, d.Location.Point) for d in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Doors)
             .OfClass(FamilyInstance) if getattr(d.Location, "Point", None) is not None]
    zs, made = [], []
    rid_of = {}
    for pr in placed:
        fr = pr.fr
        owners = {}
        for mid in pr.ids:
            role = parse_tag(doc.GetElement(mid))[1]
            if role:
                owners[role] = eid_val(mid)
        u, v, _n = L.door_outside(lay, t_in)
        at = fr.pt(u, v)
        near = sorted((math.hypot(p.X - at.X, p.Y - at.Y), eid_val(d.Id)) for d, p in doors
                      if abs(p.Z - at.Z) < 4.0)
        z = zone_list(lay, fr, owners, near[0][1] if near and near[0][0] < 1.5 else None)
        for x in z:
            rid_of[id(x)] = pr.rid
        zs += z
    n = CL.place_all(doc, kit, level, zs, notes, made)
    if len(made) == len(zs):
        for inst, z in zip(made, zs):
            CL.P.set_value(inst, CL.P.RESTROOM_ID, rid_of[id(z)])
            TR.stamp_unit(inst, rid_of[id(z)])
    return n


def _first_symbol(doc, fams, name):
    f = fams.get(name)
    if f is None:
        return None
    for sid in f.GetFamilySymbolIds():
        return doc.GetElement(sid)
    return None


def finish_segments(lay, t):
    """[(wall, (u, v) start, (u, v) end)] centre lines of the finish walls, open at the door."""
    W, D = lay.W, lay.D
    d = lay.door
    gap = (d["a0"] - 2.0, d["a1"] + 2.0)
    segs = {
        "back": [((-t, -t / 2.0), (W + t, -t / 2.0))],
        "front": [((-t, D + t / 2.0), (W + t, D + t / 2.0))],
        "left": [((-t / 2.0, 0.0), (-t / 2.0, D))],
        "right": [((W + t / 2.0, 0.0), (W + t / 2.0, D))],
    }
    dw = d["wall"]
    (a_u, a_v), (b_u, b_v) = segs[dw][0]
    if dw in ("front", "back"):
        segs[dw] = [((a_u, a_v), (gap[0], a_v)), ((gap[1], a_v), (b_u, b_v))]
    else:
        segs[dw] = [((a_u, a_v), (a_u, gap[0])), ((a_u, gap[1]), (b_u, b_v))]
    return [(w, p0, p1) for w in ("back", "left", "front", "right") for p0, p1 in segs[w]
            if math.hypot(p1[0] - p0[0], p1[1] - p0[1]) >= 1.0]


def same_finish(doc, lay, fr, opts, ids):
    """{wall: [finish walls]} when the room's finish walls already are what `lay` asks for - they then stay, with
    your dimensions and everything mounted on them - else None."""
    wf = opts.wall_finish
    if wf.thickness <= 0:
        return None
    walls = [doc.GetElement(i) for i in ids]
    walls = [w for w in walls if isinstance(w, Wall) and (parse_tag(w)[1] or "").startswith("finish_wall_")]
    want = finish_segments(lay, fr.t)
    if len(walls) != len(want):
        return None
    wt = finish_wall_type(doc, wf)
    h = (opts.ceiling_h + 6.0 if wf.height == "ceiling" else float(wf.height)) * IN
    out = {}
    for wall, p0, p1 in want:
        a, b = fr.pt(*p0), fr.pt(*p1)
        hit = None
        for w in walls:
            crv = w.Location.Curve
            q0, q1 = crv.GetEndPoint(0), crv.GetEndPoint(1)
            p = w.get_Parameter(BuiltInParameter.WALL_USER_HEIGHT_PARAM)
            far = min(max(math.hypot(a.X - x.X, a.Y - x.Y), math.hypot(b.X - y.X, b.Y - y.Y))
                      for x, y in ((q0, q1), (q1, q0)))
            if far < 0.1 * IN and w.WallType.Id == wt.Id and (p is None or abs(p.AsDouble() - h) < 0.1 * IN):
                hit = w
        if hit is None:
            return None
        out.setdefault(wall, []).append(hit)
    return out


def item_spot(fr, it, W, D, opts):
    """(point, direction it faces) of a wall or floor item: on the finish face, or outside the wall."""
    if it.wall is None:
        return fr.pt(it.u, it.v), fr.vec(0.0, 1.0)
    n = fr.vec(*L.wall_normal(it.wall))
    if it.plane != "exterior":
        return fr.pt(*L.wall_point(it.wall, it.along, 0.0, W, D)), n
    back = fr.t + opts.base_t(DEFAULT_PARTITION_IN)
    return fr.pt(*L.wall_point(it.wall, it.along, -back, W, D)), n.Negate()


def build_room(doc, lay, fr, opts, fams, calc, rid, notes):
    """Create one room's elements (inside an open transaction). Returns list of ElementIds."""
    W, D = lay.W, lay.D
    t = fr.t
    h = opts.ceiling_h
    ids = []

    def keep(e, role):
        if e is not None:
            tag(e, rid, role)
            ids.append(e.Id)
        return e

    for rp in add_frame_markers(doc, fr, rid):
        ids.append(rp.Id)

    # Finish walls
    fin_walls = dict(opts.finish_walls or {})           # edit: still right where they are
    wf = opts.wall_finish
    if fin_walls:
        ids.extend(w.Id for ws in fin_walls.values() for w in ws)
    elif wf.thickness > 0:
        wt = finish_wall_type(doc, wf)
        wh = h + 6.0 if wf.height == "ceiling" else float(wf.height)
        for wall, p0, p1 in finish_segments(lay, t):
            fw = keep(make_wall(doc, fr, fr.pt(*p0), fr.pt(*p1), wt.Id, wh), "finish_wall_" + wall)
            fin_walls.setdefault(wall, []).append(fw)

    # Floor finish
    ff = opts.floor_finish
    if ff.thickness > 0:
        try:
            ft = floor_finish_type(doc, ff)
            loops = List[CurveLoop]()
            loops.Add(rect_loop(fr, 0.0, 0.0, W, D))
            fl = Floor.Create(doc, loops, ft.Id, fr.level.Id)
            p = fl.get_Parameter(BuiltInParameter.FLOOR_HEIGHTABOVELEVEL_PARAM)
            if p and not p.IsReadOnly:
                p.Set(0.0)
            keep(fl, "floor_finish")
        except Exception as ex:
            notes.append(u"Floor finish skipped: {0}".format(ex))

    # Ceiling
    ceiling = None
    if opts.ceiling.Key != "none":
        try:
            ct = ceiling_type(doc, opts.ceiling)
            if ct is not None:
                loops = List[CurveLoop]()
                loops.Add(rect_loop(fr, 0.0, 0.0, W, D))
                ceiling = Ceiling.Create(doc, loops, ct.Id, fr.level.Id)
                p = ceiling.get_Parameter(BuiltInParameter.CEILING_HEIGHTABOVELEVEL_PARAM)
                if p and not p.IsReadOnly:
                    p.Set(h * IN)
                keep(ceiling, "ceiling")
            else:
                notes.append(u"Ceiling skipped: no compound ceiling type to duplicate.")
        except Exception as ex:
            notes.append(u"Ceiling skipped: {0}".format(ex))
    doc.Regenerate()

    # Fixtures and accessories
    placed = {}
    for it in lay.items:
        if it.plane == "ceiling" or it.key in opts.keep:
            continue
        sub = opts.substitutes.get(it.family) if it.family else None
        sym = sub or (_first_symbol(doc, fams, it.family) if it.family else None)
        if sym is None:
            if it.family:
                notes.append(u"Missing family: {0}".format(it.family))
            continue
        pt, n = item_spot(fr, it, W, D, opts)
        if sub is not None:
            try:
                inst, extra = place_substitute(doc, sub, fr, it, pt, n, fin_walls, notes,
                                               opts.standards.get(it.family))
            except Exception as ex:
                inst, extra = None, []
                notes.append(u"{0}: your family {1} not placed ({2})".format(it.key, sub.FamilyName, ex))
            for e in extra:
                tag(e, rid, "host")
                ids.append(e.Id)
            if inst is not None:
                keep(inst, it.key)
                placed[it.key] = inst
            continue
        inst = place_point_family(doc, sym, pt, fr.level)
        rotate_to(doc, inst, pt, n)
        for k, val in it.params.items():
            if k == "Length":
                set_param(inst, "Length", val * IN)
        if it.plane in ("wall", "exterior") and it.z1 > it.z0:
            set_param(inst, "Mounting Height", it.z0 * IN)      # parametric ODI wall boxes only
        if it.key in ("wc",):
            # family local +X = rot(n, +90deg); the open side is +u
            lx = XYZ(-n.Y, n.X, 0.0)
            open_dir = fr.vec(1.0, 0.0)
            set_param(inst, "Flush Handle Left", lx.DotProduct(open_dir) < 0.0)
        keep(inst, it.key)
        placed[it.key] = inst

    # Ceiling items: lights, exhaust fan, supply grille
    light_sym = opts.light_symbol or _first_symbol(doc, fams, "ODI - LED Troffer 2x2")
    for it in lay.items:
        if it.plane != "ceiling" or it.key in opts.keep:
            continue
        pt = fr.pt(it.u, it.v)
        sub = opts.substitutes.get(it.family) if it.family else None
        sym = sub or (_first_symbol(doc, fams, it.family) if it.family else light_sym)
        if sym is None:
            if it.family:
                notes.append(u"Missing family: {0}".format(it.family))
            continue
        try:
            inst = place_ceiling_family(doc, sym, pt, fr.level, h, ceiling, fr.U)
            if sub is not None or (it.family is None and opts.light_symbol is not None):
                doc.Regenerate()
                _fit(doc, inst, pt, fr.U, fr.V, fr.level.Elevation, None, center_normal=True)
            if "Airflow" in it.params:
                set_param(inst, "Airflow", it.params["Airflow"])
            keep(inst, it.key)
        except Exception as ex:
            notes.append(u"{0} not placed: {1}".format(it.key, ex))

    # Reference planes
    if opts.ref_planes:
        view = plan_view_for_refplanes(doc)
        for (name, axis, val) in lay.ref_planes:
            try:
                if axis == "u":
                    a, b = fr.pt(val, -12.0), fr.pt(val, D + 12.0)
                else:
                    a, b = fr.pt(-12.0, val), fr.pt(W + 12.0, val)
                rp = doc.Create.NewReferencePlane(a, b, XYZ.BasisZ, view)
                try:
                    rp.Name = u"RR {0} - {1}".format(rid, name)
                except Exception:
                    pass
                tag(rp, rid, "ref")
                ids.append(rp.Id)
            except Exception as ex:
                notes.append(u"Reference plane '{0}' skipped: {1}".format(name, ex))

    # Rough-in pipes
    if opts.pipes:
        try:
            ids.extend(build_rough_in(doc, lay, fr, opts, calc, placed, rid, notes))
        except Exception as ex:
            notes.append(u"Rough-in pipes skipped: {0}".format(ex))
    write_records(doc, ids, fr)
    return ids


# ---------------------------------------------------------------------------
# Plumbing rough-in
# ---------------------------------------------------------------------------
def _pipe_setup(doc):
    from Autodesk.Revit.DB.Plumbing import PipeType, PipingSystemType
    from Autodesk.Revit.DB import MEPSystemClassification as MSC
    def _score(pt):
        n = elem_name(pt).upper()
        return 3 * (n == "STANDARD") + sum(k in n for k in ("COPPER", "PEX", "DOMESTIC", "WATER", "STANDARD")) - \
            sum(k in n for k in ("DWV", "SANIT", "CHILLED", "DEFAULT"))
    types = list(FilteredElementCollector(doc).OfClass(PipeType))
    ptype = max(types, key=_score) if types else None
    systems = {}
    for st in FilteredElementCollector(doc).OfClass(PipingSystemType):
        try:
            cls = st.SystemClassification
        except Exception:
            continue
        for key, val in (("san", MSC.Sanitary), ("vent", MSC.Vent), ("cw", MSC.DomesticColdWater),
                         ("hw", MSC.DomesticHotWater)):
            if cls == val and key not in systems:
                systems[key] = st.Id
    return ptype, systems


def _pipe(doc, systems, ptype, level, key, a, b, dia_in, rid, role):
    from Autodesk.Revit.DB.Plumbing import Pipe
    if key not in systems or a.DistanceTo(b) < 0.05:
        return None
    p = Pipe.Create(doc, systems[key], ptype.Id, level.Id, a, b)
    dp = p.get_Parameter(BuiltInParameter.RBS_PIPE_DIAMETER_PARAM)
    if dp and not dp.IsReadOnly and dia_in:
        dp.Set(dia_in * IN)
    tag(p, rid, role)
    return p


def _supply_connector(inst, sk, out):
    """The cold / hot water connector of a fixture that faces the wall (out: unit vector out of the wall), or None."""
    try:
        cons = list(inst.MEPModel.ConnectorManager.Connectors)
    except Exception:
        return None
    want = {"cw": "DomesticColdWater", "hw": "DomesticHotWater"}[sk]
    for c in cons:
        try:
            if str(c.PipeSystemType) == want and c.CoordinateSystem.BasisZ.DotProduct(out) < -0.9:
                return c
        except Exception:
            pass
    return None


def build_rough_in(doc, lay, fr, opts, calc, placed, rid, notes):
    ptype, systems = _pipe_setup(doc)
    if ptype is None or not systems:
        notes.append(u"Rough-in pipes skipped: no Pipe Type / Piping System Types in the project "
                     u"(load a plumbing template or Systems).")
        return []
    missing = [k for k in ("san", "vent", "cw", "hw") if k not in systems]
    if missing:
        notes.append(u"Piping systems missing: {0}".format(", ".join(missing)))
    t = fr.t
    cav = opts.base_t(DEFAULT_CHASE_IN)
    above = opts.ceiling_h + 12.0
    rows = dict((r["tag"], r) for r in calc["rows"])
    out = []
    W, D = lay.W, lay.D
    lvl = fr.level

    def mk(key, a, b, dia, role):
        if opts.dwv and key in ("san", "vent"):
            return            # the DWV network (dwv.py) drains and vents the fixtures
        if key in ("cw", "hw") and role != "trap_primer":
            return            # the domestic water network (supply.py) feeds the fixtures
        p = _pipe(doc, systems, ptype, lvl, key, a, b, dia, rid, role)
        if p is not None:
            out.append(p.Id)
        return p

    cw_lav = None                       # where the lavatory's cold water riser is (the trap primer starts there)
    per_wall_vents = {}
    for key, tagname, out_z, sup_z in (("wc", "WC", None, None), ("lav", "LAV", 17.0, 21.0), ("urinal", "UR", 17.0, 44.0)):
        it = lay.item(key)
        if it is None or tagname not in rows:
            continue
        r = rows[tagname]
        w = it.wall
        cu, cv = L.wall_point(w, it.along, -(cav / 2.0), W, D)
        fu, fv = L.wall_point(w, it.along, 0.0, W, D)
        if key == "wc" and not lay.cfg.wc.wall_hung:
            su, sv = L.wall_point(w, it.along, lay.cfg.wc.rough_in, W, D)
            mk("san", fr.pt(su, sv, 0.0), fr.pt(su, sv, -18.0), r["drain"], "san_wc")
            mk("san", fr.pt(su, sv, -18.0), fr.pt(cu, cv, -18.0), r["drain"], "san_wc")
            sup_z = 8.0
            vent_from = -18.0
            out_z = 0.0
        else:
            if key == "wc":
                out_z, sup_z = 9.0, 40.0
            mk("san", fr.pt(fu, fv, out_z), fr.pt(cu, cv, out_z), r["drain"], "san_" + key)
            mk("san", fr.pt(cu, cv, out_z), fr.pt(cu, cv, -18.0), r["drain"], "san_" + key)
            vent_from = out_z
        mk("vent", fr.pt(cu, cv, vent_from), fr.pt(cu, cv, above), r["vent"], "vent_" + key)
        per_wall_vents.setdefault(w, []).append((it.along, r["vent"]))
        # supplies: CW right of CL, HW left (facing the fixture)
        for sk, off, dia in (("cw", 4.0, r["cw"]), ("hw", -4.0, r["hw"])):
            if not dia:
                continue
            nv3 = fr.vec(*L.wall_normal(w))
            con = _supply_connector(placed.get(key), sk, nv3)
            if con is not None:                 # straight out of the wall onto the fixture
                o = con.Origin
                deep = o.Subtract(fr.pt(fu, fv)).DotProduct(nv3) + cav / 2.0 * IN
                r0 = o.Subtract(nv3.Multiply(deep))
                mk(sk, XYZ(r0.X, r0.Y, lvl.Elevation + (above + (6.0 if sk == "cw" else 9.0)) * IN), r0, dia, sk + "_" + key)
                p = mk(sk, r0, o, dia, sk + "_" + key)
                if p is not None:
                    doc.Regenerate()
                    end = min(p.ConnectorManager.Connectors, key=lambda x: x.Origin.DistanceTo(o))
                    try:
                        end.ConnectTo(con)
                    except Exception as ex:
                        notes.append(u"{0}: {1} pipe not connected to the fixture ({2})".format(key, sk.upper(), ex))
                if (sk, key) == ("cw", "lav"):
                    cw_lav = r0
                continue
            a = it.along + (off if sk == "cw" or key == "lav" else 0.0)
            pu, pv = L.wall_point(w, a, -(cav / 2.0), W, D)
            qu, qv = L.wall_point(w, a, 0.0, W, D)
            mk(sk, fr.pt(pu, pv, above + (6.0 if sk == "cw" else 9.0)), fr.pt(pu, pv, sup_z), dia, sk + "_" + key)
            mk(sk, fr.pt(pu, pv, sup_z), fr.pt(qu, qv, sup_z), dia, sk + "_" + key)

    # Floor drain: 2" trap + waste below the floor to the wet wall, and a 1/2" trap primer line
    # from the lavatory cold-water riser (IPC 1002.4). Vent: individual vent within the trap-arm
    # distance (IPC 906.1) - shown as a stub at the wall.
    fd = lay.item("floor_drain")
    if fd is not None and "FD" in rows:
        r = rows["FD"]
        wet = "back"
        du, dv = fd.u, fd.v
        cu, cv = L.wall_point(wet, du, -(cav / 2.0), W, D)
        mk("san", fr.pt(du, dv, -0.25), fr.pt(du, dv, -12.0), r["drain"], "san_fd")
        mk("san", fr.pt(du, dv, -12.0), fr.pt(cu, cv, -12.0), r["drain"], "san_fd")
        mk("vent", fr.pt(cu, cv, -12.0), fr.pt(cu, cv, above), r["vent"], "vent_fd")
        lv = lay.item("lav")
        if lv is not None and "cw" in systems:
            pu, pv = L.wall_point(lv.wall, lv.along + 4.0, -(cav / 2.0), W, D)
            top = cw_lav or fr.pt(pu, pv, 21.0)
            low = XYZ(top.X, top.Y, fr.pt(pu, pv, -6.0).Z)
            mk("cw", top, low, 0.5, "trap_primer")
            mk("cw", low, fr.pt(du + 2.5, dv, -6.0), 0.5, "trap_primer")
            mk("cw", fr.pt(du + 2.5, dv, -6.0), fr.pt(du + 2.5, dv, -2.75), 0.5, "trap_primer")

    # vent headers above the ceiling, one per wet wall
    for w, lst in per_wall_vents.items():
        if len(lst) < 2:
            continue
        lst.sort()
        a0, a1 = lst[0][0], lst[-1][0]
        pu, pv = L.wall_point(w, a0, -(cav / 2.0), W, D)
        qu, qv = L.wall_point(w, a1, -(cav / 2.0), W, D)
        mk("vent", fr.pt(pu, pv, above), fr.pt(qu, qv, above), calc["vent_branch"], "vent_header")
    return out


# ---------------------------------------------------------------------------
# Base walls + doors for the whole row
# ---------------------------------------------------------------------------
def build_base_walls(doc, lay, fr0, opts, count, pitch_in, rids, notes):
    """One set of walls for the row (tagged with the first room's ID) and each room's own door."""
    if not opts.base_walls or opts.base_wall_type is None:
        return []
    wt = opts.base_wall_type
    bt = wt.Width / IN
    t = fr0.t
    W, D = lay.W, lay.D
    h = opts.ceiling_h + 12.0
    ids = []
    total_u = pitch_in * count - bt                 # base face to base face along the row
    # Positions in the base frame (finish thickness removed): use u' = u + t
    def bpt(ub, vb):
        return fr0.pt(ub - t, vb - t)
    box_d = D + 2 * t
    walls = [
        ((-bt, -bt / 2.0), (total_u + bt, -bt / 2.0)),
        ((-bt, box_d + bt / 2.0), (total_u + bt, box_d + bt / 2.0)),
        ((-bt / 2.0, 0.0), (-bt / 2.0, box_d)),
        ((total_u + bt / 2.0, 0.0), (total_u + bt / 2.0, box_d)),
    ]
    for i in range(1, count):
        x = i * pitch_in - bt / 2.0
        walls.append(((x, 0.0), (x, box_d)))
    made = []
    for (a, b) in walls:
        w = Wall.Create(doc, Line.CreateBound(bpt(*a), bpt(*b)), wt.Id, fr0.level.Id, h * IN, 0.0, False, False)
        tag(w, rids[0], "base_wall")
        made.append(w)
        ids.append(w.Id)
    doc.Regenerate()

    sym = opts.door_symbol
    if sym is None:
        notes.append(u"Door not placed: no door family selected.")
        return ids
    sym = door_type_for(doc, sym, lay.door["leaf"], notes)
    if not sym.IsActive:
        sym.Activate()
        doc.Regenerate()
    d = lay.door
    for i in range(count):
        mirrored = opts.mirror_alternate and (i % 2 == 1)
        off = i * pitch_in
        u, v, (nu, nv) = L.door_outside(lay, t + bt / 2.0)
        if mirrored:
            u, nu = W - u, -nu
        u += off
        into = fr0.vec(nu, nv)
        probe = fr0.pt(u, v)
        host = min(made, key=lambda w: w.Location.Curve.Distance(XYZ(probe.X, probe.Y, w.Location.Curve.GetEndPoint(0).Z)))
        pt = fr0.pt(u, v)
        try:
            inst = doc.Create.NewFamilyInstance(XYZ(pt.X, pt.Y, fr0.level.Elevation), sym, host, fr0.level,
                                                StructuralType.NonStructural)
            doc.Regenerate()
            swing_dir = into if d["swing"] == "in" else XYZ(-into.X, -into.Y, 0.0)
            # Revit doors swing toward FacingOrientation
            if inst.FacingOrientation.DotProduct(swing_dir) < 0.0:
                inst.flipFacing()
            doc.Regenerate()
            # hinge toward d["hinge_a"]
            hinge_u, hinge_v = L.wall_point(d["wall"], d["hinge_a"], 0.0, W, D)
            if mirrored:
                hinge_u = W - hinge_u
            hinge_pt = fr0.pt(hinge_u + off, hinge_v)
            to_hinge = XYZ(hinge_pt.X - pt.X, hinge_pt.Y - pt.Y, 0.0)
            if inst.HandOrientation.DotProduct(to_hinge) < 0.0:
                inst.flipHand()
            fit_door_instance(inst, d["leaf"], notes)
            tag(inst, rids[i], "door")
            ids.append(inst.Id)
        except Exception as ex:
            notes.append(u"Door {0} not placed: {1}".format(i + 1, ex))
    return ids


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
def build_rooms(doc, lay, fr, opts, count, pitch_in, rids, notes):
    """One Room per restroom, bounded by the finish / base walls."""
    from Autodesk.Revit.DB import UV
    out = []
    for i in range(count):
        c = fr.pt(lay.W / 2.0 + pitch_in * i, lay.D / 2.0)
        try:
            room = doc.Create.NewRoom(fr.level, UV(c.X, c.Y))
        except Exception as ex:
            notes.append(u"Room {0} not placed: {1}".format(i + 1, ex))
            continue
        doc.Regenerate()
        if room.Area <= 1e-6:
            doc.Delete(room.Id)
            notes.append(u"Room {0} not placed: no enclosing walls (turn on finish or base walls).".format(i + 1))
            continue
        try:
            room.get_Parameter(BuiltInParameter.ROOM_NAME).Set(opts.room_name)
            p = room.get_Parameter(BuiltInParameter.ROOM_UPPER_OFFSET)
            if p is not None and not p.IsReadOnly:
                p.Set(opts.ceiling_h * IN)
        except Exception:
            pass
        tag(room, rids[i], "room")
        out.append(room.Id)
    return out


def new_rid():
    return uuid.uuid4().hex[:6].upper()


def room_label(lay, rid):
    return u"ADA Restroom {0} ({1} x {2}, {3})".format(rid, C.fmt_ft_in(lay.W), C.fmt_ft_in(lay.D), lay.cfg.room_type)


def item_keys(lay):
    return set(it.key for it in lay.items)


def door_spec(lay):
    d = lay.door
    return {"pos": lay.door_pos, "swing": d["swing"], "leaf": d["leaf"], "off": lay.cfg.hinge_off}


def store_settings(doc, placed, lay, settings, design, carry=None):
    """Save the dialog settings, the size, what was built and where on the room's U marker. design: the ID the
    rooms that were built alike share (edit: 'update all of them')."""
    d = dict(settings or {})
    d["version"] = EM.SETTINGS_VERSION
    d["W"], d["D"], d["t"] = lay.W, lay.D, placed.fr.t
    d["rid"], d["design"] = placed.rid, design
    d["pos"] = member_positions(doc, placed.ids, placed.fr, item_keys(lay))
    d["door"] = door_spec(lay)
    for i in placed.ids:
        e = doc.GetElement(i)
        if isinstance(e, ReferencePlane) and parse_tag(e)[1] == FRAME_U:
            rec = {"role": FRAME_U, "id": placed.rid, "settings": d}
            rec.update(carry or {})
            TR.set_record(e, rec)
            return


def copy_to(doc, ids, src, dst):
    """Copy elements that sit in frame src = (o, U, V) so they sit the same way in frame dst. Handles rotation
    and mirroring (dst with the other handedness). Returns the new ids."""
    o0, U0, V0 = src
    o1, U1, V1 = dst
    new = ElementTransformUtils.CopyElements(doc, List[ElementId](ids), XYZ(o1.X - o0.X, o1.Y - o0.Y, 0.0))
    ang = math.atan2(V0.X * V1.Y - V0.Y * V1.X, V0.X * V1.X + V0.Y * V1.Y)
    if abs(ang) > 1e-6:
        axis = Line.CreateBound(XYZ(o1.X, o1.Y, 0.0), XYZ(o1.X, o1.Y, 1.0))
        ElementTransformUtils.RotateElements(doc, new, axis, ang)
    c, s_ = math.cos(ang), math.sin(ang)
    U_rot = XYZ(U0.X * c - U0.Y * s_, U0.X * s_ + U0.Y * c, 0.0)
    if U_rot.DotProduct(U1) < 0.0:
        ElementTransformUtils.MirrorElements(doc, new, Plane.CreateByNormalAndOrigin(U1, XYZ(o1.X, o1.Y, 0.0)), False)
    return list(new)


def row_frame(fr, lay, i, pitch_in, mirrored):
    """Frame of room i of the row; mirrored: its WC corner is at the far end."""
    f = fr.shifted(i * pitch_in)
    if not mirrored:
        return f
    o = f.shifted(lay.W + 2.0 * fr.t).origin
    return RoomFrame(o, f.U.Negate(), f.V, f.level, f.t)


def build(doc, lay, origin, u_vec, v_vec, level, opts, fams, calc, settings=None, after=None):
    """Build `opts.count` rooms in a row. Returns a result dict. Opens its own transaction. after(placed, notes)
    runs in it at the end and returns the ids of the Rooms (an existing room: its door and Room)."""
    notes = []
    t_in = opts.wall_finish.thickness
    fr = RoomFrame(origin, u_vec, v_vec, level, t_in)
    base_t = opts.base_t(opts.partition_in)
    pitch = lay.W + 2.0 * t_in + base_t

    rids = [new_rid() for _i in range(opts.count)]
    placed = []
    kit = CL.get_kit(doc, notes) if opts.clearances else None
    tx = Transaction(doc, "ODI ADA Restroom")
    tx.Start()
    try:
        TR.ensure(doc, notes)
        for i, rid in enumerate(rids):
            f = row_frame(fr, lay, i, pitch, opts.mirror_alternate and i % 2 == 1)
            mine = []
            pr = Placed(rid, f, build_room(doc, lay, f, opts, fams, calc, rid, mine))
            notes += [n for n in mine if n not in notes]
            store_settings(doc, pr, lay, settings, rids[0])
            placed.append(pr)

        base_ids = build_base_walls(doc, lay, fr, opts, opts.count, pitch, rids, notes)
        room_ids = []
        if opts.rooms:
            doc.Regenerate()
            room_ids = build_rooms(doc, lay, fr, opts, opts.count, pitch, rids, notes)
        if after is not None:
            room_ids = after(placed, notes)
        if kit is not None:
            place_clearances(doc, kit, lay, placed, level, t_in, notes)
        tx.Commit()
    except Exception:
        if tx.GetStatus() == TransactionStatus.Started:
            tx.RollBack()
        raise
    return {"rid": rids[0], "rids": rids, "restrooms": [p.gid for p in placed], "base_ids": base_ids,
            "rooms": room_ids, "notes": notes, "name": room_label(lay, rids[0]), "pitch_in": pitch}
