# -*- coding: utf-8 -*-
"""Place a planned kitchen (sprites.Scene) in the Revit model. (Revit / IronPython.)

Frame: origin = inside corner of the back (hood) wall and the left wall, U along the back wall, V into the
room. Everything is placed relative to it, so the kitchen can go anywhere, at any angle.

    walls (optional)       walls of the chosen type on the sides that are walls, their inside faces on the room
                           rectangle; room separation lines on open and counter sides
    door (optional)        the chosen door family at the planned spot (an open side has an opening instead)
    room (optional)        a Room named KITCHEN (Kitchen Check reads it back)
    equipment / devices    the ODI families (or yours with the same names), turned to face into the room;
                           hood length, hand-sink splash guards and the hood's cfm set as parameters
    finishes               2x4 washable ceiling, 6x6 red quarry tile floor
    MEP (opt.)             the planned pipes, ducts, gas, traps (mepbuild.py) and power circuits (elecbuild.py)
    clearances (opt.)      shared 'ODI - Clearance Zone' instances (odishared.clearance): work aisles, keep-clear
                           zones, door approach, hood outline, each linked to its item
    unit                   ODI Unit ID / ODI Unit on all of it (odishared.units: the Select Unit button); the Room keeps
                           the ID, so an update keeps it too
    group (opt.)           equipment + devices in one model group (walls, door and room stay outside)

update() does the same on a kitchen already in the model (replan.py): your equipment stays, what follows from it is
made again.
"""

import math
import uuid

import clr
clr.AddReference("System")
from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BoundingBoxIntersectsFilter,
    BuiltInParameter,
    CurveArray,
    ElementId,
    ElementTransformUtils,
    FamilyPlacementType,
    FamilySymbol,
    FilteredElementCollector,
    Line,
    Outline,
    Plane,
    ReferencePlane,
    SketchPlane,
    Transaction,
    TransactionGroup,
    UV,
    ViewPlan,
    Wall,
    WallKind,
    WallType,
    XYZ,
)
from Autodesk.Revit.DB.Structure import StructuralType

from commkitchen import catalog as C
from commkitchen import layout as L
from commkitchen import rules as R
from commkitchen import sprites as S
from odishared import clearance as CL
from odishared import follow as FW
from odishared import params as OP
from odishared import units as OU

IN = 1.0 / 12.0
GROUP_PREFIX = "ODI Kitchen"


UNIT = u"CK-"                                        # ODI Unit ID of a kitchen: CK-1A2B3C
SOURCE = u"Commercial Kitchen"
SUGGEST_SOURCE = u"Commercial Kitchen - suggestion"


def eid(v):
    """ElementId from an integer (Revit 2024+ Int64 ids, older Int32)."""
    try:
        import System
        return ElementId(System.Int64(int(v)))
    except Exception:
        return ElementId(int(v))


def eid_val(eid):
    try:
        return eid.Value
    except AttributeError:
        return eid.IntegerValue


def elem_name(e):
    try:
        return e.Name
    except Exception:
        p = e.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM) if e is not None else None
        return p.AsString() if p is not None else u""


class Frame(object):
    """Layout (u, v, z inches) -> model XYZ (feet)."""

    def __init__(self, origin, u_vec, v_vec, level):
        self.origin = origin
        self.U = XYZ(u_vec.X, u_vec.Y, 0.0).Normalize()
        self.V = XYZ(v_vec.X, v_vec.Y, 0.0).Normalize()
        self.level = level

    def pt(self, u, v, z=0.0):
        a, b = u * IN, v * IN
        return XYZ(self.origin.X + self.U.X * a + self.V.X * b, self.origin.Y + self.U.Y * a + self.V.Y * b,
                   self.level.Elevation + z * IN)

    def vec(self, du, dv):
        return XYZ(self.U.X * du + self.V.X * dv, self.U.Y * du + self.V.Y * dv, 0.0)

    def to_uv(self, p):
        d = XYZ(p.X - self.origin.X, p.Y - self.origin.Y, 0.0)
        return (d.DotProduct(self.U) / IN, d.DotProduct(self.V) / IN)

    def around(self, W, D, pad):
        """Quick filter: elements within pad inches of a W x D room in plan, at any height."""
        ps = [self.pt(u, v) for u in (-pad, W + pad) for v in (-pad, D + pad)]
        xs, ys, z = [p.X for p in ps], [p.Y for p in ps], self.level.Elevation
        return BoundingBoxIntersectsFilter(Outline(XYZ(min(xs), min(ys), z - 1000.0), XYZ(max(xs), max(ys), z + 1000.0)))


class Options(object):
    def __init__(self, **kw):
        self.walls = True
        self.wall_type_id = None
        self.wall_height = None         # inches; None: ceiling + 24"
        self.door_symbol_id = None
        self.room = True
        self.clearances = True
        self.duct = True                # MEP: pipes, ducts, gas, traps (the planned networks)
        self.ceiling = True
        self.group = False              # ungrouped: items can be moved on their own
        self.circuits = True            # power circuits
        self.panel_id = None            # the panel they go to (None: no panel)
        self.t_wall = None              # wall thickness when the walls are already there
        self.in_room = None             # the Room laid out in (walls already there)
        self.hosts = None               # {wall: [(from, to, Wall)]}: a door goes in one of them, the room has none
        for k, v in kw.items():
            setattr(self, k, v)


# ---------------------------------------------------------------------------
# Lookups
# ---------------------------------------------------------------------------
def wall_types(doc):
    out = []
    for wt in FilteredElementCollector(doc).OfClass(WallType):
        try:
            if wt.Kind == WallKind.Basic:
                out.append(wt)
        except Exception:
            pass
    out.sort(key=lambda t: elem_name(t))
    return out


def default_wall(types):
    """An interior partition near 6 in.: the drains, vents and supplies run inside it."""
    def rank(t):
        n = elem_name(t).lower()
        return (0 if "interior" in n or "partition" in n else 1 if "generic" in n else 2, abs(t.Width / IN - 6.0), n)
    return min(types, key=rank) if types else None


def door_symbols(doc):
    """Wall-hosted door types (curtain-wall door panels cannot go in a basic wall), by family and type."""
    out = []
    for s in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Doors).OfClass(FamilySymbol):
        try:
            if s.Family.FamilyPlacementType != FamilyPlacementType.OneLevelBasedHosted:
                continue
        except Exception:
            pass
        out.append(s)
    out.sort(key=lambda s: (s.FamilyName, elem_name(s)))
    return out


def symbol_width_in(sym):
    for bip in (BuiltInParameter.DOOR_WIDTH, BuiltInParameter.FAMILY_WIDTH_PARAM):
        p = sym.get_Parameter(bip)
        if p is not None and p.HasValue:
            return p.AsDouble() / IN
    p = sym.LookupParameter("Width")
    return p.AsDouble() / IN if p is not None and p.HasValue else None


def first_symbol(doc, fam):
    """The type to place: the one Prepare Family chose, else the first."""
    if fam is None:
        return None
    from commkitchen import prepare as PF
    return PF.symbol_of(doc, fam)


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


def set_offset(inst, z_in):
    for bip in (BuiltInParameter.INSTANCE_ELEVATION_PARAM, BuiltInParameter.INSTANCE_FREE_HOST_OFFSET_PARAM,
                BuiltInParameter.FAMILY_BASE_LEVEL_OFFSET_PARAM):
        p = inst.get_Parameter(bip)
        if p is not None and not p.IsReadOnly:
            p.Set(z_in * IN)
            return True
    return False


def rotate_to(doc, inst, pt, n_world):
    """Rotate inst about pt so the family's local -Y points along n_world. Returns the angle."""
    ang = math.atan2(n_world.X, -n_world.Y)
    if abs(ang) > 1e-9:
        axis = Line.CreateBound(pt, XYZ(pt.X, pt.Y, pt.Z + 1.0))
        ElementTransformUtils.RotateElement(doc, inst.Id, axis, ang)
    return ang


# ---------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------
def _walls(doc, sc, fr, opts, notes):
    """Walls on the sides that are walls; room separation lines on the open and counter sides.
    Returns ({side: wall}, thickness, [what was made])."""
    wt = doc.GetElement(opts.wall_type_id) if opts.wall_type_id is not None else None
    if wt is None:
        wt = default_wall(wall_types(doc))
    if wt is None:
        notes.append(u"No basic wall type - walls skipped.")
        return {}, 0.0, []
    t = wt.Width / IN
    h = opts.wall_height or R.roof_h(sc.cfg)          # to the roof deck: ducts and pipes run above the ceiling
    W, D = sc.W, sc.D
    there = _straight_walls(doc, fr.level)
    made, new, kept = {}, [], []
    for name, lo, hi, a, b in L.wall_lines(sc.cfg, sc.insts, W, D, t):
        p, q = fr.pt(*S.wall_point(name, lo, 0.0, W, D)), fr.pt(*S.wall_point(name, hi, 0.0, W, D))
        old = _wall_on(there, p, q, fr.vec(*S.wall_normal(name)))
        if old is not None:                           # one stands there: it is used
            made.setdefault(name + "", []).append((lo, hi, old))
            kept.append(old)
            continue
        w = Wall.Create(doc, Line.CreateBound(fr.pt(a[0], a[1]), fr.pt(b[0], b[1])), wt.Id, fr.level.Id, h * IN, 0.0, False,
                        False)
        made.setdefault(name + "", []).append((lo, hi, w))
        new.append((name, w))
    if kept:
        notes.append(u"{0} wall(s) already there are used, not drawn again.".format(len(kept)))
    # the wall's exterior face: Revit puts it on the left of the line; flip when it faces the room
    doc.Regenerate()
    for name, w in new:
        try:
            if w.Orientation.DotProduct(fr.vec(*S.wall_normal(name))) > 0.0:
                w.Flip()
        except Exception:
            pass
    edges = _open_edges(doc, sc, fr, t / 2.0, notes)
    return made, (kept[0].Width / IN if kept and not new else t), [w for _n, w in new] + edges


def _straight_walls(doc, level):
    out = []
    for w in FilteredElementCollector(doc).OfClass(Wall).WhereElementIsNotElementType():
        c = getattr(w.Location, "Curve", None)
        try:
            if isinstance(c, Line) and w.LevelId == level.Id:
                out.append((w, c.GetEndPoint(0), c.GetEndPoint(1), w.Width / 2.0))
        except Exception:
            continue
    return out


def _wall_on(there, p, q, inward):
    """A wall that is there with its face along p-q (feet), the room on its `inward` side."""
    d = (q - p).Normalize()
    for w, a, b, half in there:
        e = (b - a).Normalize()
        if abs(e.X * d.Y - e.Y * d.X) > 0.005:
            continue
        off = (a.X - p.X) * inward.X + (a.Y - p.Y) * inward.Y
        if abs(off + half) > 1.0 * IN:
            continue
        s = sorted([(x.X - p.X) * d.X + (x.Y - p.Y) * d.Y for x in (a, b)])
        if s[0] <= 0.75 and s[1] >= p.DistanceTo(q) - 0.75:
            return w
    return None


PLANE = u"ODI Kitchen {0} - {1}"


def _open_edges(doc, sc, fr, o, notes):
    """Where there is no wall: a reference plane on that side's line and room separation lines on it. A side with no wall
    at all has its line locked to the plane: move the plane and the room follows; Check reads it and Update redraws
    the kitchen to it. Returns the lines and planes."""
    W, D = sc.W, sc.D
    ws = L.walls(sc.cfg, W, D)
    segs, locks, edges = [], [], []
    for w in ws:
        if sc.cfg.side(w) == "wall":
            continue
        lo, hi = S.span(w, W, D)
        edges.append((w, S.wall_point(w, lo, 0.0, W, D), S.wall_point(w, hi, 0.0, W, D)))
        ends = [sc.cfg.side(x) == "wall" for x in L.corner_walls(ws, w)]
        for a, b in L.wall_gaps(sc.cfg, sc.insts, w, W, D):
            whole = a - lo < 0.5 and hi - b < 0.5
            a = a - (o if a - lo < 0.5 and ends[0] else 0.0)      # into the wall beside it, so the room closes
            b = b + (o if hi - b < 0.5 and ends[1] else 0.0)
            segs.append((S.wall_point(w, a, 0.0, W, D), S.wall_point(w, b, 0.0, W, D)))
            locks.append(len(edges) - 1 if whole else None)
    if not edges:
        return []
    made = (_separators(doc, fr, segs, notes) if segs else None) or []
    view = plan_view(doc, fr.level)
    if view is None:
        return made
    names = set([e.Name for e in FilteredElementCollector(doc).OfClass(ReferencePlane)])
    label = lambda w: {"end": u"hood wing end", "end2": u"side wing end"}.get(w + "", u"{0} side".format(w))
    n = 1
    while any([PLANE.format(n, label(x[0])) in names for x in edges]):
        n += 1
    z = fr.level.Elevation
    planes = []
    for w, a, b in edges:
        L_ = math.hypot(b[0] - a[0], b[1] - a[1])
        du, dv = (b[0] - a[0]) / L_ * 18.0, (b[1] - a[1]) / L_ * 18.0
        p, q = fr.pt(a[0] - du, a[1] - dv), fr.pt(b[0] + du, b[1] + dv)
        try:
            rp = doc.Create.NewReferencePlane(XYZ(p.X, p.Y, z), XYZ(q.X, q.Y, z), XYZ.BasisZ, view)
            rp.Name = PLANE.format(n, label(w))
            planes.append(rp)
        except Exception as ex:
            planes.append(None)
            notes.append(u"Reference plane at the {0} not made: {1}".format(label(w), ex))
    doc.Regenerate()
    loose = []
    for k, ln in zip(locks, made):
        if k is None:
            continue
        try:
            doc.Create.NewAlignment(view, planes[k].GetReference(), ln.GeometryCurve.Reference).IsLocked = True
        except Exception:
            loose.append(label(edges[k][0]))
    if loose:
        notes.append(u"Not locked to its reference plane (move the room separation line with it): {0}.".format(
            u", ".join(loose)))
    return made + [p for p in planes if p is not None]


def plan_view(doc, level):
    for v in [doc.ActiveView] + list(FilteredElementCollector(doc).OfClass(ViewPlan)):
        try:
            if isinstance(v, ViewPlan) and not v.IsTemplate and v.GenLevel is not None and v.GenLevel.Id == level.Id:
                return v
        except Exception:
            continue
    return None


def _separators(doc, fr, lines, notes):
    view = plan_view(doc, fr.level)
    if view is None:
        notes.append(u"No floor plan of {0}: draw room separation lines on the open sides yourself.".format(
            elem_name(fr.level)))
        return
    z = fr.level.Elevation
    arr = CurveArray()
    for a, b in lines:
        p, q = fr.pt(a[0], a[1]), fr.pt(b[0], b[1])
        arr.Append(Line.CreateBound(XYZ(p.X, p.Y, z), XYZ(q.X, q.Y, z)))
    try:
        sp = SketchPlane.Create(doc, Plane.CreateByNormalAndOrigin(XYZ.BasisZ, XYZ(0.0, 0.0, z)))
        return list(doc.Create.NewRoomBoundaryLines(sp, arr, view))
    except Exception as ex:
        notes.append(u"Room separation lines on the open sides not drawn: {0}".format(ex))


def _door(doc, sc, fr, opts, walls, t, notes):
    d = sc.door
    if opts.door_symbol_id is None or d is None or d.opening:
        return None
    host = [w for a, b, w in walls.get(d.wall + "", []) if a - 0.5 <= d.lo and d.hi <= b + 0.5]
    if not host:                                      # part of that wall is left out: the way in is there
        return None
    sym = doc.GetElement(opts.door_symbol_id)
    if sym is None:
        return None
    if not sym.IsActive:
        sym.Activate()
        doc.Regenerate()
    u, v = S.wall_point(d.wall, d.along, -t / 2.0, sc.W, sc.D)
    inst = doc.Create.NewFamilyInstance(fr.pt(u, v), sym, host[0], fr.level, StructuralType.NonStructural)
    doc.Regenerate()
    try:
        want_out = d.swing != "in"
        inward = fr.vec(*S.wall_normal(d.wall))
        faces_in = inst.FacingOrientation.DotProduct(inward) > 0.0
        # FacingOrientation points to the side the door swings away from (the 'exterior'): swing out of the
        # kitchen means facing into the kitchen.
        if want_out != faces_in:
            inst.flipFacing()
        doc.Regenerate()
        hand_hi = d.hinge == "hi"
        hand = inst.HandOrientation
        along = fr.vec(*S.wall_dir(d.wall))
        if (hand.DotProduct(along) > 0.0) != hand_hi:
            inst.flipHand()
    except Exception:
        pass
    w = symbol_width_in(sym)
    if w and abs(w - d.leaf) > 1.0:
        notes.append(u"Door type is {0} wide; the layout planned {1}.".format(C.fmt_ft_in(w), C.fmt_ft_in(d.leaf)))
    return inst


def _middle(sc):
    """A point of the kitchen floor: the middle, or the middle of the L's hood wing."""
    n = L.notch(sc.cfg, sc.W, sc.D)
    return (sc.W / 2.0, sc.D / 2.0 if n is None else n[1] / 2.0)


def _room(doc, sc, fr, notes):
    try:
        c = fr.pt(*_middle(sc))
        room = doc.Create.NewRoom(fr.level, UV(c.X, c.Y))
        room.get_Parameter(BuiltInParameter.ROOM_NAME).Set("KITCHEN")
        return room
    except Exception as ex:
        notes.append(u"Room not placed: {0}".format(ex))
        return None


def place_at(doc, sym, fr, base):
    """A family instance with its origin at base (u, v, z, nu, nv): local -Y turned to (nu, nv)."""
    if not sym.IsActive:
        sym.Activate()
        doc.Regenerate()
    u, v, z, nu, nv = base
    p = fr.pt(u, v)
    inst = doc.Create.NewFamilyInstance(XYZ(p.X, p.Y, fr.level.Elevation), sym, fr.level,
                                        StructuralType.NonStructural)
    if abs(z) > 1e-6:
        set_offset(inst, z)
    from commkitchen import prepare as PF
    a = math.radians(PF.turn_of(sym.FamilyName))      # a prepared family whose front is not its -Y
    n = fr.vec(nu, nv)
    n = XYZ(n.X * math.cos(a) + n.Y * math.sin(a), -n.X * math.sin(a) + n.Y * math.cos(a), 0.0)
    ang = rotate_to(doc, inst, XYZ(p.X, p.Y, fr.level.Elevation), n)
    return inst, ang


def place_item(doc, sym, it, sc, fr, t_wall):
    """Place one sprite instance. Returns the FamilyInstance."""
    base = S.base_of(it, sc.W, sc.D, sc.cfg.ceiling_h, R.roof_h(sc.cfg), t_wall)
    inst, ang = place_at(doc, sym, fr, base)
    _sizes(inst, it)
    _guards(inst, it, fr, ang)
    return inst


def _sizes(inst, it):
    if it.key == "hood":
        set_param(inst, "Hood Length", it.w * IN)
        set_param(inst, "Hood Depth", it.d * IN)
    elif it.key == "ss_panel":
        set_param(inst, "Panel Width", it.w * IN)


def _guards(inst, it, fr, ang):
    if it.key in C.CLEAN_KEYS + ("hand_sink",):
        # 'hi' (along the wall) is the family's +X side when +X turned with the instance points along the wall
        du, dv = S.wall_dir(it.wall)
        dw = fr.vec(du, dv)
        xplus = XYZ(math.cos(ang), math.sin(ang), 0.0)
        hi_is_right = xplus.DotProduct(dw) > 0.0
        for side in ("lo", "hi"):
            name = "Splash Guard Right" if (side == "hi") == hi_is_right else "Splash Guard Left"
            set_param(inst, name, side in it.guards)


def needed_families(sc, mp=None):
    names = set(i.family for i in sc.insts if i.elem_id is None or getattr(i, "changed", False))
    if mp is not None:
        names |= set(d.family for d in mp.devices)
    return sorted(names)


def _place_all(doc, sc, fr, fams, t_wall, res):
    """Place what is new, move / resize what changed, take what is already there. Returns {index: element}."""
    notes = res["notes"]
    calc = R.hood_calc(sc.cfg, sc)
    by_index = {}
    for k_it, it in enumerate(sc.insts):
        inst = None
        if it.elem_id is not None:
            inst = doc.GetElement(eid(it.elem_id))
            if inst is None:
                continue
            try:
                if getattr(it, "changed", False) and it.family and inst.Symbol.FamilyName != it.family:
                    sym = first_symbol(doc, fams.get(it.family))      # the hood with another set of collars
                    if sym is not None and sym.Id != inst.Symbol.Id:
                        inst.ChangeTypeId(sym.Id)
                if getattr(it, "changed", False) or it.eq.mount == C.BURIED and getattr(it, "kept", False):
                    base = S.base_of(it, sc.W, sc.D, sc.cfg.ceiling_h, R.roof_h(sc.cfg), t_wall)
                    _move(doc, inst, fr, base)
                    _sizes(inst, it)
                    res["moved"] = res.get("moved", 0) + 1
                if getattr(it, "regard", False):
                    x = inst.GetTransform().BasisX
                    _guards(inst, it, fr, math.atan2(x.Y, x.X))
            except Exception as ex:
                notes.append(u"{0}: not moved ({1})".format(it.name, ex))
        else:
            sym = first_symbol(doc, fams.get(it.family))
            if sym is None:
                res["missing"].append(it.family)
                continue
            try:
                inst = place_item(doc, sym, it, sc, fr, t_wall)
            except Exception as ex:
                notes.append(u"{0}: {1}".format(it.name, ex))
                continue
            set_param(inst, "Comments", u"ODI Kitchen: {0}".format(it.name))
            res["placed"] += 1
        by_index[k_it] = inst
        if it.key == "hood" and calc:
            set_param(inst, "ODI Exhaust CFM", u"{0:,.0f}".format(calc["exhaust_cfm"]))
            set_param(inst, "ODI Makeup Air CFM", u"{0:,.0f}".format(calc["mua_cfm"]))
            set_param(inst, "ODI Duty", calc["duty"])
        if it.key == "ansul":
            z = R.supp_calc(sc)
            if z:
                set_param(inst, "Comments", u"ODI Kitchen: {0} - {1}, {2} flow points".format(
                    it.eq.Label, z["text"], z["flow"]))
    link_assemblies(doc, sc, by_index, notes)
    return by_index


def _move(doc, inst, fr, base):
    """Stand an instance at base (u, v, z, nu, nv), its local -Y to (nu, nv)."""
    u, v, z, nu, nv = base
    p = fr.pt(u, v, z)
    x = fr.vec(-nv, nu)                              # the family's +X
    from commkitchen import prepare as PF
    FW.move_to(doc, inst, (p.X / IN, p.Y / IN, p.Z / IN,
                           math.degrees(math.atan2(x.Y, x.X)) - PF.turn_of(inst.Symbol.FamilyName)))


def _mep(doc, mp, sc, fr, by_index, fams, res, tag):
    from commkitchen import mepbuild as MB
    notes = res["notes"]
    w = MB.ensure_wye(doc)                          # loads a family: outside the transaction
    if w:
        notes.append(w)
    t = Transaction(doc, "Kitchen MEP")
    t.Start()
    MB.quiet(t)

    def put(fam, base):
        inst, _a = place_at(doc, first_symbol(doc, fam), fr, base)
        set_param(inst, "Comments", u"ODI Kitchen: P-trap" + tag)
        return inst
    ids = []
    try:
        ids, stats = MB.build(doc, mp, sc, fr, by_index, fams, put, notes, tag)
        res["mep"] = stats
    except Exception as ex:
        notes.append(u"MEP not built: {0}".format(ex))
    notes.extend(mp.notes)
    t.Commit()
    if "_heal" in res.get("mep", {}):
        t = Transaction(doc, "Kitchen MEP: close short gaps")
        t.Start()
        MB.quiet(t)
        try:
            ids = list(ids) + MB.heal(doc, res["mep"])
            t.Commit()
        except Exception as ex:
            t.RollBack()
            notes.append(u"Short gaps in the piping not closed: {0}".format(ex))
    ids = [i for i in ids if doc.GetElement(i) is not None]
    if "mep" in res:
        MB.count_open(_with_fittings(doc, ids), res["mep"], fr, notes)
    return ids


def _circuits(doc, sc, by_index, opts, res):
    from commkitchen import elecbuild as EB
    from commkitchen import famgen as FG
    bad = sorted(set([u"{0} ({1})".format(x[0], x[3]) for x in FG.CONN_ERRORS]))
    del FG.CONN_ERRORS[:]
    if bad:
        res["notes"].append(u"Family connectors not made: {0}".format(u"; ".join(bad[:4])))
    from commkitchen import mepbuild as MB
    t = Transaction(doc, "Kitchen circuits")
    t.Start()
    MB.quiet(t)
    try:
        res["circuits"] = EB.build(doc, sc, by_index, opts.panel_id, res["notes"])
        t.Commit()
    except Exception as ex:
        t.RollBack()
        res["notes"].append(u"Circuits not made: {0}".format(ex))


def _group(doc, sc, ids, res):
    t = Transaction(doc, "Group kitchen")
    t.Start()
    try:
        grp = doc.Create.NewGroup(List[ElementId](ids))
        try:
            grp.GroupType.Name = u"{0} {1}x{2} - {3}".format(GROUP_PREFIX, int(round(sc.W)), int(round(sc.D)),
                                                             eid_val(grp.Id))
        except Exception:
            pass
        res["group"] = grp
    except Exception as ex:
        res["notes"].append(u"Not grouped: {0}".format(ex))
    t.Commit()


def _tag(room):
    return u" [room {0}]".format(eid_val(room.Id)) if room is not None else u""


def _drop_lost(sc, by_index, notes):
    """Items Revit deleted since they were placed (an error while the piping was drawn): said, and left out of what
    follows."""
    lost = sorted([k for k, e in by_index.items() if not e.IsValidObject])
    if lost:
        notes.append(u"Revit deleted while the piping was drawn - place again or undo: {0}.".format(
            u", ".join([sc.insts[k].name for k in lost])))
    for k in lost:
        del by_index[k]


def _unit(doc, room):
    """(ID of the kitchen in this Room, the one it had). The Room keeps it; a copied kitchen gets one of its own."""
    from Autodesk.Revit.DB.Architecture import Room
    old = OP.get_text(room, OP.UNIT_ID) if room is not None else None
    if old and old.startswith(UNIT):
        rooms = FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Rooms)
        if not [r for r in rooms if isinstance(r, Room) and r.Id != room.Id and OP.get_text(r, OP.UNIT_ID) == old]:
            return old, old
    else:
        old = None
    return UNIT + uuid.uuid4().hex[:6].upper(), old


def others(room):
    """fn(element): whether it is marked as a part of another kitchen than the one in this Room."""
    unit = (OP.get_text(room, OP.UNIT_ID) or u"") if room is not None else u""
    if not unit.startswith(UNIT):
        return lambda e: False

    def fn(e):
        its = OP.get_text(e, OP.UNIT_ID) or u""
        return its.startswith(UNIT) and its != unit
    return fn


def _params(doc, notes):
    try:
        OP.ensure_item_params(doc, doc.Application)
        OP.ensure_unit_params(doc, doc.Application)
    except Exception as ex:
        notes.append(u"ODI Item and Unit parameters not bound: {0}".format(ex))


def _mark(doc, unit, elems, notes, room=None):
    """Mark the elements as parts of the kitchen; what belongs to another unit (a cooler beside it) stays that unit's.
    room: a copied kitchen got an ID of its own, so everything of the copy gets it. Own transaction."""
    uid, old = unit
    elems = [e for e in elems if e is not None and e.IsValidObject]
    if room is not None and old not in (None, uid):
        for u in OU.containing([u for u in OU.read(doc) if u.uid == old], [room.Id]):
            elems += [doc.GetElement(i) for i in u.ids()]
    t = Transaction(doc, "Kitchen unit")
    t.Start()
    bad = 0
    for e in elems:
        try:
            if OU.of(e) in (None, uid, old):
                OU.mark(e, uid, OU.default_name(uid))
        except Exception:
            bad += 1
    t.Commit()
    if bad:
        notes.append(u"{0} element(s) could not be marked as part of the kitchen.".format(bad))


def _mark_zones(unit, zones):
    for z in zones:
        OP.stamp_unit(z, unit, OU.default_name(unit))


def _finishes_of(doc, fr, sc):
    """The floor, ceiling and open-side reference planes the tool made for this kitchen."""
    from Autodesk.Revit.DB import Ceiling, Floor
    out, m = [], fr.pt(*_middle(sc))
    for cls in (Floor, Ceiling):
        for e in FilteredElementCollector(doc).OfClass(cls):
            bb = e.get_BoundingBox(None)
            p = e.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
            if bb is not None and p is not None and (p.AsString() or u"").startswith(u"ODI Kitchen: ") and \
                    e.LevelId == fr.level.Id and bb.Min.X <= m.X <= bb.Max.X and bb.Min.Y <= m.Y <= bb.Max.Y:
                out.append(e)
    for e in FilteredElementCollector(doc).OfClass(ReferencePlane):
        if e.Name.startswith(PLANE.split(u"{")[0]) and abs(e.BubbleEnd.Z - fr.level.Elevation) < 1.0:
            u, v = fr.to_uv((e.BubbleEnd + e.FreeEnd) * 0.5)
            if -12.0 <= u <= sc.W + 12.0 and -12.0 <= v <= sc.D + 12.0:
                out.append(e)
    return out


def _save(doc, room, sc, opts, res):
    if room is None:
        return
    from commkitchen import choices as CH
    from commkitchen import store as ST
    t = Transaction(doc, "Kitchen settings")
    t.Start()
    try:
        from commkitchen import replan as RP
        mp = getattr(sc, "_mep", None)               # the routing choices and the order of the items: Update takes them
        ST.save(room, CH.as_built(sc.cfg, sc.insts), {"panel": opts.panel_id, "group": bool(opts.group), "mep": bool(opts.duct),
                               "circuits": bool(opts.circuits),
                               "routes": dict(mp.tweak) if mp is not None else (getattr(sc, "routes", None) or {}),
                               "order": RP.order_of(sc)})
        t.Commit()
    except Exception as ex:
        t.RollBack()
        res["notes"].append(u"Settings not stored with the room: {0}".format(ex))


def build(doc, sc, origin, u_vec, v_vec, level, opts, fams):
    """Place the scene. fams: {family name: Family}. Returns a result dict."""
    fr = Frame(origin, u_vec, v_vec, level)
    notes = []
    res = {"notes": notes, "placed": 0, "missing": [], "group": None, "room": None}
    kit = None
    if opts.clearances:
        kit = CL.get_kit(doc, notes)
    _params(doc, notes)
    t = None
    tg = TransactionGroup(doc, "ODI Commercial Kitchen")
    tg.Start()
    try:
        t = Transaction(doc, "Kitchen walls and door")
        t.Start()
        t_wall = opts.t_wall or 6.0
        walls, door, made = {}, None, []
        if opts.walls:
            walls, t_wall, made = _walls(doc, sc, fr, opts, notes)
            t_wall = t_wall or 6.0
            door = _door(doc, sc, fr, opts, walls, t_wall, notes)
        elif opts.hosts:
            door = _door(doc, sc, fr, opts, opts.hosts, t_wall, notes)
        t.Commit()
        room = opts.in_room
        if opts.walls and opts.room:
            t = Transaction(doc, "Kitchen room")
            t.Start()
            room = res["room"] = _room(doc, sc, fr, notes)
            t.Commit()

        mp = None
        if opts.duct:
            from commkitchen import mep as M
            mp = M.get(sc, t_wall)                   # sets the interceptor's depth before it is placed
        t = Transaction(doc, "Kitchen equipment")
        t.Start()
        by_index = _place_all(doc, sc, fr, fams, t_wall, res)
        ids = [e.Id for e in by_index.values()]
        made += [door, room] + list(by_index.values())
        t.Commit()

        t = Transaction(doc, "Kitchen finishes")
        t.Start()
        if opts.ceiling:
            from commkitchen import mepbuild as MB
            c = MB.build_ceiling(doc, sc, fr, notes)
            if c is not None:
                res["ceiling"] = c.Id
                made.append(c)
        if sc.cfg.tile_floor:
            from commkitchen import finishes as FN
            f = FN.tile_floor(doc, sc, fr, notes)
            if f is not None:
                res["floor"] = f.Id
                made.append(f)
        t.Commit()
        if mp is not None:
            pipes = _mep(doc, mp, sc, fr, by_index, fams, res, _tag(room))
            ids.extend(pipes)
            made += _with_fittings(doc, pipes)
        if opts.circuits:
            _circuits(doc, sc, by_index, opts, res)
        _drop_lost(sc, by_index, notes)
        ids = [i for i in ids if doc.GetElement(i) is not None]
        unit = _unit(doc, room)
        _mark(doc, unit, made, notes)
        if opts.group and ids:
            _group(doc, sc, ids, res)
        if kit is not None:
            t = Transaction(doc, "Kitchen clearances")
            t.Start()
            owners = dict((k, eid_val(v.Id)) for k, v in by_index.items())
            zones = []
            res["zones"] = CL.place_all(doc, kit, fr.level, zone_list(
                sc, fr, owners, eid_val(door.Id) if door is not None else None), notes, zones)
            _mark_zones(unit[0], zones)
            t.Commit()
        _save(doc, room, sc, opts, res)
        tg.Assimilate()
    except Exception:
        if t is not None and t.HasStarted() and not t.HasEnded():
            t.RollBack()                             # the group cannot be taken back while one is open
        if tg.HasStarted() and not tg.HasEnded():
            tg.RollBack()
        raise
    return res


def as_one(doc, name, fn):
    """fn() in one transaction group: one undo step for the walls that move and what is placed; a failure leaves nothing."""
    tg = TransactionGroup(doc, name)
    tg.Start()
    try:
        got = fn()
        tg.Assimilate()
        return got
    except Exception:
        if tg.HasStarted() and not tg.HasEnded():
            tg.RollBack()
        raise


# ---------------------------------------------------------------------------
# Update: the kitchen as it stands in the model, with what follows from it made again
# ---------------------------------------------------------------------------
def old_mep(doc, fr, sc, room, uid=None):
    """Ids of the pipes, ducts, traps and fittings the tool drew for this kitchen: by its unit ID, else by the room
    in their comments (older builds: the tool's comments near the room), and the fittings joined to them."""
    from Autodesk.Revit.DB import FamilyInstance, MEPCurve
    tag = _tag(room).strip()
    trap_ids, curves = [], []

    def ours(e):
        p = e.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        c = (p.AsString() or u"") if p is not None else u""
        if not c.startswith(u"ODI Kitchen: "):
            return False
        mine = OP.get_text(e, OP.UNIT_ID) or u""
        if uid and mine.startswith(UNIT):
            return mine == uid                        # a copied kitchen's pipes still name the first one's room
        if u"[room " in c:
            return tag and tag in c
        return near(e)

    def near(e):
        bb = e.get_BoundingBox(None)
        if bb is None:
            return False
        u, v = fr.to_uv(XYZ((bb.Min.X + bb.Max.X) / 2.0, (bb.Min.Y + bb.Max.Y) / 2.0, 0.0))
        return -420.0 <= u <= sc.W + 420.0 and -420.0 <= v <= sc.D + 420.0
    for e in FilteredElementCollector(doc).OfClass(MEPCurve):
        if ours(e):
            curves.append(e)
    for e in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_PipeAccessory).OfClass(FamilyInstance):
        try:
            if e.Symbol.FamilyName.startswith(u"ODI - CK P-Trap") and (ours(e) or near(e)) and                     (not uid or OU.of(e) in (None, uid)):
                trap_ids.append(e.Id)
        except Exception:
            pass
    fits = []
    for bic in (BuiltInCategory.OST_PipeFitting, BuiltInCategory.OST_DuctFitting):
        for e in FilteredElementCollector(doc).OfCategory(bic).OfClass(FamilyInstance):
            if ours(e):                               # also one that lost its pipes
                fits.append(e)
    return [e.Id for e in _with_fittings(doc, [x.Id for x in curves + fits])] + trap_ids


def _with_fittings(doc, ids):
    """These pipes, ducts and devices, and the pipe and duct fittings joined to them (caps and unions too)."""
    from Autodesk.Revit.DB import BuiltInCategory as BIC, FamilyInstance, MEPCurve
    fit = set(int(getattr(BIC, n)) for n in ("OST_PipeFitting", "OST_DuctFitting"))
    out = [doc.GetElement(i) for i in ids]
    todo, seen = list(out), set(eid_val(i) for i in ids)
    while todo:
        e = todo.pop()
        try:
            cm = e.ConnectorManager if isinstance(e, MEPCurve) else e.MEPModel.ConnectorManager
            cons = list(cm.Connectors)
        except Exception:
            continue
        for c in cons:
            try:
                refs = list(c.AllRefs)
            except Exception:
                continue
            for r in refs:
                o = r.Owner
                if o is None or not isinstance(o, FamilyInstance) or eid_val(o.Id) in seen:
                    continue
                if o.Category is not None and eid_val(o.Category.Id) in fit:
                    seen.add(eid_val(o.Id))
                    out.append(o)
                    todo.append(o)                    # a union or cap on a fitting
    return out


def _ungroup(doc, sc):
    """Take the kitchen's model group apart so its items can change. Returns True when there was one."""
    got = {}
    for it in sc.insts:
        e = doc.GetElement(eid(it.elem_id)) if it.elem_id is not None else None
        if e is None or e.GroupId == ElementId.InvalidElementId:
            continue
        g = doc.GetElement(e.GroupId)
        if g is not None and elem_name(g).startswith(GROUP_PREFIX):
            got[eid_val(g.Id)] = g
    for g in got.values():
        g.UngroupMembers()
    return bool(got)


def _delete(doc, ids, notes, what):
    n = 0
    for i in ids:
        try:
            if doc.GetElement(i) is not None:
                doc.Delete(i)
                n += 1
        except Exception as ex:
            notes.append(u"{0}: one not deleted ({1})".format(what, ex))
    return n


def update(doc, sc, fr, room, opts, fams, door_id=None):
    """Make the model match `sc`, a scene from replan.replan(): its equipment stays, the tool's devices that changed
    are replaced, the piping, ducts and circuits are drawn again. One undo step."""
    notes = []
    res = {"notes": notes, "placed": 0, "missing": [], "group": None, "room": room, "removed": 0}
    kit = CL.get_kit(doc, notes) if opts.clearances else None
    _params(doc, notes)
    t_wall = getattr(sc, "t_wall", None) or 6.0
    t = None
    tg = TransactionGroup(doc, "Update ODI Commercial Kitchen")
    tg.Start()
    try:
        from commkitchen import mepbuild as MB
        mp = None
        if opts.duct:
            from commkitchen import mep as M
            mp = M.get(sc, t_wall)
        unit = _unit(doc, room)
        if unit[1] not in (None, unit[0]):
            _mark(doc, unit, [room], notes, room)        # a copy: its own ID first, on all of it
        unit = (unit[0], unit[0])
        t = Transaction(doc, "Kitchen: take out what changes")
        t.Start()
        MB.quiet(t)
        was_group = _ungroup(doc, sc)
        if mp is not None:
            res["removed"] += _delete(doc, old_mep(doc, fr, sc, room, unit[0]), notes, u"Old piping")
        from commkitchen import elecbuild as EB
        had = EB.spares(doc)
        res["removed"] += _delete(doc, [eid(i) for i in getattr(sc, "removed", [])], notes, u"Old devices")
        doc.Regenerate()
        if opts.circuits:
            EB.drop_spares(doc, had)
        t.Commit()

        t = Transaction(doc, "Kitchen equipment")
        t.Start()
        by_index = _place_all(doc, sc, fr, fams, t_wall, res)
        ids = [e.Id for k, e in by_index.items() if getattr(sc.insts[k], "tool", False) or sc.insts[k].elem_id is None]
        t.Commit()

        t = Transaction(doc, "Kitchen finishes")
        t.Start()
        _refit(doc, sc, fr, notes)
        if sc.cfg.tile_floor and not _has_floor(doc, fr, sc):
            from commkitchen import finishes as FN
            FN.tile_floor(doc, sc, fr, notes)
        t.Commit()
        if mp is not None:
            pipes = _mep(doc, mp, sc, fr, by_index, fams, res, _tag(room))
            ids.extend(pipes)
            pipes = _with_fittings(doc, pipes)
        else:
            pipes = [doc.GetElement(i) for i in old_mep(doc, fr, sc, room, unit[0])]
        if opts.circuits:
            _circuits(doc, sc, by_index, opts, res)
        _drop_lost(sc, by_index, notes)
        ids = [i for i in ids if doc.GetElement(i) is not None]
        _mark(doc, unit, [room, doc.GetElement(eid(door_id)) if door_id is not None else None] + list(by_index.values()) +
              pipes + _finishes_of(doc, fr, sc), notes)
        if (was_group or opts.group) and ids:
            _group(doc, sc, ids, res)
        if kit is not None:
            t = Transaction(doc, "Kitchen clearances")
            t.Start()
            _remove_zones(doc, SOURCE, room)
            owners = dict((k, eid_val(v.Id)) for k, v in by_index.items())
            zones = []
            res["zones"] = CL.place_all(doc, kit, fr.level, zone_list(sc, fr, owners, door_id), notes, zones)
            _mark_zones(unit[0], zones)
            t.Commit()
        _save(doc, room, sc, opts, res)
        tg.Assimilate()
    except Exception:
        if t is not None and t.HasStarted() and not t.HasEnded():
            t.RollBack()                             # the group cannot be taken back while one is open
        if tg.HasStarted() and not tg.HasEnded():
            tg.RollBack()
        raise
    return res


def _refit(doc, sc, fr, notes):
    """Open L: its tile floor and ceiling made again when the reference planes were moved."""
    from Autodesk.Revit.DB import Ceiling, Floor
    from commkitchen import finishes as FN
    from commkitchen import layout as L
    from commkitchen import mepbuild as MB
    if not L.is_ell(sc.cfg):
        return
    want = sc.area_sf()
    m = fr.pt(*_middle(sc))
    for cls, again in ((Floor, None), (Ceiling, MB.build_ceiling)):
        for e in list(FilteredElementCollector(doc).OfClass(cls)):
            bb = e.get_BoundingBox(None)
            p = e.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
            if bb is None or p is None or not (p.AsString() or u"").startswith(u"ODI Kitchen: ") or \
                    e.LevelId != fr.level.Id or not (bb.Min.X <= m.X <= bb.Max.X and bb.Min.Y <= m.Y <= bb.Max.Y):
                continue
            a = e.get_Parameter(BuiltInParameter.HOST_AREA_COMPUTED)
            if a is not None and abs(a.AsDouble() - want) < 1.0:
                continue
            doc.Delete(e.Id)
            (again or FN.tile_floor)(doc, sc, fr, notes)
            break
    doc.Regenerate()                                 # _has_floor looks for the new one


def _has_floor(doc, fr, sc):
    """Is there a tile floor of the tool (or any finish floor of yours) under the middle of the room?"""
    from Autodesk.Revit.DB import Floor
    c = fr.pt(*_middle(sc))
    for f in FilteredElementCollector(doc).OfClass(Floor):
        bb = f.get_BoundingBox(None)
        if bb is None or not (bb.Min.X <= c.X <= bb.Max.X and bb.Min.Y <= c.Y <= bb.Max.Y and
                              abs(bb.Max.Z - fr.level.Elevation) < 0.1):
            continue
        n = elem_name(doc.GetElement(f.GetTypeId())).lower()
        if "tile" in n or "quarry" in n:
            return True
    return False


def draw_clearances(doc, sc, fr, room=None, door_id=None):
    """Kitchen Check: clearance zones for a scene read from the model, replacing the ones this tool placed in
    the room before (own transactions)."""
    notes = []
    kit = CL.get_kit(doc, notes)
    if kit is None:
        return 0, notes
    t = Transaction(doc, "Kitchen clearances")
    t.Start()
    try:
        _remove_zones(doc, SOURCE, room)
        owners = dict((k, it.elem_id) for k, it in enumerate(sc.insts) if it.elem_id is not None)
        zones = []
        n = CL.place_all(doc, kit, fr.level, zone_list(sc, fr, owners, door_id), notes, zones)
        unit = OP.get_text(room, OP.UNIT_ID) if room is not None else None
        if unit and unit.startswith(UNIT):
            _mark_zones(unit, zones)
        t.Commit()
    except Exception:
        t.RollBack()
        raise
    return n, notes


def draw_suggestions(doc, sc, fr, room=None):
    """Kitchen Check: an Information zone on each suggested spot of a missing item (sc.needs, set by the
    rules), replacing earlier suggestions in the room. Returns (count, notes)."""
    notes = []
    kit = CL.get_kit(doc, notes)
    if kit is None:
        return 0, notes
    zs = []
    rot = math.atan2(fr.U.Y, fr.U.X)
    for n in getattr(sc, "needs", []):
        it = n.spot
        if it is None:
            continue
        for spot in (getattr(n, "spots", None) or [it]):
            u0, v0, u1, v1 = spot.body
            c = fr.pt((u0 + u1) / 2.0, (v0 + v1) / 2.0)
            zs.append(CL.Zone(u"Suggested: {0}".format(n.label), "info", (c.X, c.Y), u1 - u0, v1 - v0,
                              height=max(spot.z1 - spot.z0, 1.0),
                              offset=spot.z0 if spot.eq.mount == C.WALLHIGH else 0.0, angle=rot,
                              owner=(n.parent.label or n.parent.eq.Label) if n.parent is not None else u"",
                              owner_key=n.key, code=n.ref, source=SUGGEST_SOURCE,
                              status=(u"Missing (code)" if n.required else u"Missing (design)") + u": " + n.why,
                              label_kind=u"Suggested spot"))
    t = Transaction(doc, "Kitchen suggested spots")
    t.Start()
    try:
        _remove_zones(doc, SUGGEST_SOURCE, room)
        k = CL.place_all(doc, kit, fr.level, zs, notes)
        t.Commit()
    except Exception:
        t.RollBack()
        raise
    return k, notes


# ---------------------------------------------------------------------------
# Clearance zones (odishared.clearance) and assemblies
# ---------------------------------------------------------------------------
def _remove_zones(doc, source, room):

    def inside(z):
        if room is None:
            return True
        p = CL.centre(z)
        try:
            return room.IsPointInRoom(XYZ(p.X, p.Y, p.Z + 1.0))
        except Exception:
            return False
    return CL.remove(doc, source=source, where=inside)


KIND = {S.WORK: "work", S.KEEP: "keep", S.INFO: "info"}


def zone_list(sc, fr, owners, door_id=None):
    """Clearance zones of a scene: each item's work aisle / keep-clear / information zones, the door's egress
    approach and in-swing, the hood footprint. owners: {index in sc.insts: element id}. Status: clear, or the
    bodies standing in it."""
    from commkitchen import layout as L
    rot = math.atan2(fr.U.Y, fr.U.X)
    out = []

    def clip(r):
        u0, v0, u1, v1 = [max(0.0, x) for x in r]
        return u0, v0, min(u1, sc.W), min(v1, sc.D)

    def zone(r, name, kind, code, owner, okey, oid, status):
        u0, v0, u1, v1 = clip(r)
        if u1 - u0 < 0.5 or v1 - v0 < 0.5:
            return
        c = fr.pt((u0 + u1) / 2.0, (v0 + v1) / 2.0)
        out.append(CL.Zone(name, kind, (c.X, c.Y), u1 - u0, v1 - v0, angle=rot, owner=owner, owner_key=okey,
                           owner_id=oid, code=code, source=SOURCE, status=status))

    def status(r, me):
        if r is None:
            return u""
        low = L.access_low(me) if me is not None and me.eq.mount == C.WALLHIGH else -1.0
        hit = [o for o in sc.solids() if o is not me and L.overlaps(r, o.body) and o.z1 > low]
        return u"Clear" if not hit else u"In it: " + u", ".join(sorted(set(o.label or o.eq.Label for o in hit)))
    for k, it in enumerate(sc.insts):
        oname = it.label or it.eq.Label
        for z in it.zdefs:
            if z.kind in (S.WORK, S.KEEP) or z.name in ("swing", "flame"):
                r = it.zones[z.name]
                zone(r, z.label, KIND.get(z.kind, "info"), z.ref, oname, it.key, owners.get(k),
                     status(r, it) if z.kind in (S.WORK, S.KEEP) else u"")
        if it.key == "hood":
            zone(it.body, u"Hood footprint", "info", u"IMC 507", oname, it.key, owners.get(k), u"")
    for d in sc.doors():
        for n, r in d.zones(sc.W, sc.D, C.AISLE_MIN):
            zone(r, u"Door egress approach" if n == "egress" else u"Door swing", "keep" if n == "egress" else "info",
                 u"IBC 1010.1.1" if n == "egress" else u"IBC 1010", u"Door", u"door", door_id if d is sc.door else None,
                 status(r, None) if n == "egress" else u"")
    return out


def link_assemblies(doc, sc, by_index, notes):
    """Write ODI Item Key / Source on every placed item, and on each companion its parent's id and where it
    sits from it (ODI Item Parent / Offset), so Kitchen Check can bring it back after the parent moves."""
    from commkitchen import assembly as A
    stamped = 0
    for k, inst in by_index.items():
        if OP.stamp(inst, sc.insts[k].key, SOURCE):
            stamped += 1
    if by_index and not stamped:
        notes.append(u"ODI Item Key not written (parameter not bound).")
        return
    doc.Regenerate()
    pos = dict((id(it), k) for k, it in enumerate(sc.insts))
    for k, inst in by_index.items():
        par = A.parent_of(sc, sc.insts[k])
        pk = pos.get(id(par)) if par is not None else None
        pinst = by_index.get(pk) if pk is not None else None
        if pinst is None:
            continue
        try:
            off = FW.offset(FW.pose(pinst), FW.pose(inst))
            OP.set_value(inst, OP.ITEM_PARENT, eid_val(pinst.Id))
            OP.set_value(inst, OP.ITEM_OFFSET, FW.fmt_offset(off))
        except Exception as ex:
            notes.append(u"{0}: parent link not written ({1})".format(sc.insts[k].name, ex))
