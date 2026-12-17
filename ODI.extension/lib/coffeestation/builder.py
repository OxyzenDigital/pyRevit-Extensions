# -*- coding: utf-8 -*-
"""Place a planned coffee station (layout.Station) in the Revit model. (Revit / IronPython.)

Frame: the base line is the face of the wall the station stands against, drawn with odishared.placing. Station x runs
from the customer's left to their right, y out from the finished wall face, z above the level.

    backing wall (optional)  a new full-height wall, or a 5 ft half wall when the station stands in the sales floor
    wall finish              a thin wall of FRP or ceramic tile on the wall's face, floor to ceiling (half wall: its
                             height); the station starts at its face
    casework                 base cabinets off the wall by the chase, one countertop and one backsplash set to length
    machines, accessories    the ODI families on the top; floor sink, water filter, receptacles, lights
    pipes (optional)         indirect waste lines to the floor sink and filtered cold water, as planned (layout.Net)
    circuits (optional)      one power circuit per machine, one for the lights, on the panel picked
    clearances (optional)    the customer aisle and the clear floor spaces (odishared.clearance)
    unit                     ODI Unit ID 'CS-...' on all of it (the Select Unit and Remove Unit buttons)
"""

import math
import uuid

import clr
clr.AddReference("System")
from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    Color,
    CompoundStructure,
    CompoundStructureLayer,
    ElementId,
    ElementTransformUtils,
    FilteredElementCollector,
    Line,
    Material,
    MaterialFunctionAssignment,
    Transaction,
    TransactionGroup,
    UnitTypeId,
    UnitUtils,
    Wall,
    WallKind,
    WallType,
    WallUtils,
    XYZ,
)
from Autodesk.Revit.DB.Structure import StructuralType

from coffeestation import catalog as C
from coffeestation import famspecs as F
from coffeestation import layout as L
from coffeestation import own as OWN
from coffeestation import record as REC
from coffeestation import rules as R
from commkitchen import famspecs as KFS
from odishared import clearance as CL
from odishared import famkit as FK
from odishared import mepkit as MK
from odishared import params as OP
from odishared import units as OU
from odishared import unitremove as UX

IN = 1.0 / 12.0
UNIT = u"CS-"
SOURCE = C.SOURCE
WASTE_TYPE = u"ODI - CS Indirect Waste"
WATER_TYPE = u"ODI - CS Filtered Water"
COMMENT = u"ODI Coffee Station: "
OWN_PREFIX = u"own:"                  # fams key of a family mapped to a catalog kind
CAB_PREFIX = u"cab:"                  # fams key of a prepared vendor cabinet: (Family, record)
RECORD = "6f0f3b1e-52c4-4d0b-9a57-0c5e7d1c2a41"       # the schema of a placed station's record (record.py)


def eid(v):
    try:
        import System
        return ElementId(System.Int64(int(v)))
    except Exception:
        return ElementId(int(v))


def eid_val(i):
    try:
        return i.Value
    except AttributeError:
        return i.IntegerValue


class Options(object):
    def __init__(self, **kw):
        self.wall_type_id = None        # the new wall's type (None: an interior partition)
        self.pipes = True
        self.circuits = True
        self.panel_id = None
        self.clearances = True
        for k, v in kw.items():
            setattr(self, k, v)


class _Opts(object):
    pass


def opts_of(opts):
    """Options as the window names them (record.OPTS)."""
    o = _Opts()
    o.pipes, o.circuits, o.clearances = opts.pipes, opts.circuits, opts.clearances
    o.panel = eid_val(opts.panel_id) if isinstance(opts.panel_id, ElementId) else (opts.panel_id or 0)
    return o


class Frame(object):
    """Station (x, y, z inches) -> model XYZ (feet). origin, U, V as odishared.placing gives them for the wall line:
    V out of the wall, U x V up, so U runs from the customer's right to their left."""

    def __init__(self, origin, U, V, level, length):
        self.U = XYZ(U.X, U.Y, 0.0).Normalize()
        self.V = XYZ(V.X, V.Y, 0.0).Normalize()
        self.o = XYZ(origin.X, origin.Y, 0.0) + self.U * (length * IN)      # the customer's left end
        self.level = level
        self.X = self.U.Negate()

    def moved(self, dy):
        f = Frame.__new__(Frame)
        f.U, f.V, f.X, f.level = self.U, self.V, self.X, self.level
        f.o = self.o + self.V * (dy * IN)
        return f

    def pt(self, x, y, z=0.0):
        p = self.o + self.X * (x * IN) + self.V * (y * IN)
        return XYZ(p.X, p.Y, self.level.Elevation + z * IN)

    def leg(self, g, dx=0.0):
        """The frame of the return of an L (g: its layout.Leg in this frame), moved dx along this one."""
        f = Frame.__new__(Frame)
        f.level = self.level
        f.X = self.V * float(g.q)
        f.V = self.X * float(-g.q)
        f.U = f.X.Negate()
        f.o = self.o + self.X * ((g.ox + dx) * IN) + self.V * (g.oy * IN)
        return f


def return_line(st, origin, U, V, level):
    """(point, direction) of the line the return of an L stands against, at the middle of the return."""
    rf = Frame(origin, U, V, level, st.L).leg(st.ret.leg)
    p = rf.pt(st.ret.L / 2.0, 0.0)
    return XYZ(p.X, p.Y, 0.0), rf.X


def frames(st, origin, U, V, level):
    """[(run, its Frame)]: the main run, and the return of an L."""
    cfg = st.cfg
    fr = Frame(origin, U, V, level, st.L)
    off = C.FINISH_T[cfg.finish] if cfg.backing == "wall" else 0.0
    if off:
        fr = fr.moved(off)
    runs = [(st, fr)]
    if st.ret is not None:                 # the return of an L: its finished face is off the wall that meets this one
        toward = 1.0 if (cfg.ell == "in") == (cfg.ell_at == "start") else -1.0
        roff = C.FINISH_T[cfg.finish] if st.ret.cfg.backing == "wall" else 0.0
        runs.append((st.ret, fr.leg(st.ret.leg, toward * roff)))
    return runs


SEE_LOW, SEE_HIGH = 2.0, 80.0          # inches above the floor: what stands in a customer's way
NOT_IN_THE_WAY = ("OST_Floors", "OST_Ceilings", "OST_Roofs", "OST_Rooms", "OST_Areas", "OST_Lines", "OST_Levels",
                  "OST_Grids", "OST_Cameras", "OST_Topography", "OST_MEPSpaces", "OST_RvtLinks", "OST_Mass",
                  "OST_LightingFixtures", "OST_VolumeOfInterest", "OST_SectionBox", "OST_CLines", "OST_ShaftOpening",
                  "OST_Site", "OST_Views", "OST_Viewers", "OST_Elev", "OST_IOSModelGroups", "OST_RoomSeparationLines")


def around(doc, s, st):
    """What stands in front of a placed station in the model and in the models linked into it: {run: [{"name",
    "kind", "poly", "id"}]} for record.room_checks. s: one of stations(); st: its design, planned. Walls by their
    footprint, doors by the space their leaf sweeps (on the side it opens to, read from its plan lines), everything
    else by its box, between 2 in and 80 in above the floor. What is in a link has the link's id, to select. Reads
    only."""
    from Autodesk.Revit.DB import RevitLinkInstance, Transform
    rec = s["rec"]
    level = doc.GetElement(eid(rec["level"]))
    if level is None:
        return None
    own = set(s["ids"])
    z0, z1 = level.Elevation + SEE_LOW * IN, level.Elevation + SEE_HIGH * IN
    sources = [(doc, Transform.Identity, None, _plan_view(doc, level.Elevation))]
    for li in FilteredElementCollector(doc).OfClass(RevitLinkInstance):
        try:
            ld, xf = li.GetLinkDocument(), li.GetTotalTransform()
        except Exception:
            continue
        if ld is None:                                     # unloaded
            continue
        sources.append((ld, xf, li, _plan_view(ld, xf.Inverse.OfPoint(XYZ(0, 0, level.Elevation)).Z)))
    out = {}
    for n, (g, f) in enumerate(frames(st, XYZ(*rec["origin"]), XYZ(*rec["U"]), XYZ(*rec["V"]), level)):
        def to(p, f=f):
            d = p - f.o
            return (round((d.X * f.X.X + d.Y * f.X.Y) / IN, 2), round((d.X * f.V.X + d.Y * f.V.Y) / IN, 2))
        cs = [f.pt(x, y) for x in (g.front[0], g.front[1]) for y in (g.D, g.D + REC.PROBE)]
        cs = [XYZ(p.X, p.Y, z) for p in cs for z in (z0, z1)]
        seen = []
        for sd, xf, li, view in sources:
            for o in _in_box(sd, xf, cs, view, z0, z1, own if li is None else ()):
                o["poly"] = [list(to(p)) for p in o["poly"]]
                if li is not None:
                    o["name"] += u" in the link {0}".format(MK.name_of(li) or u"")
                    o["id"] = eid_val(li.Id)
                seen.append(o)
        out[n] = sorted(seen, key=lambda o: (o["id"], o["name"]))
    return out


def _plan_view(doc, z):
    """A floor plan of `doc` at the level nearest elevation z (feet), not a template: where a door's swing is drawn.
    None when it has none."""
    from Autodesk.Revit.DB import ViewPlan, ViewType
    best = None
    for v in FilteredElementCollector(doc).OfClass(ViewPlan):
        try:
            if v.IsTemplate or v.ViewType != ViewType.FloorPlan or v.GenLevel is None:
                continue
            d = abs(v.GenLevel.Elevation - z)
        except Exception:
            continue
        if d < 4.0 and (best is None or d < best[0]):
            best = (d, v)
    return best[1] if best else None


def _in_box(sd, xf, cs, view, z0, z1, own):
    """[{"name", "kind", "poly": [XYZ in the host], "id"}] of the model elements of `sd` (the host or a linked
    model, placed by xf) in the box around the host points cs, between z0 and z1 in the host."""
    from Autodesk.Revit.DB import BoundingBoxIntersectsFilter, CategoryType, Outline
    inv = xf.Inverse
    ps = [inv.OfPoint(p) for p in cs]
    box = Outline(XYZ(min(p.X for p in ps), min(p.Y for p in ps), min(p.Z for p in ps)),
                  XYZ(max(p.X for p in ps), max(p.Y for p in ps), max(p.Z for p in ps)))
    flat = lambda p: XYZ(p.X, p.Y, 0.0)
    put = lambda p: flat(xf.OfPoint(p))
    out = []
    for e in FilteredElementCollector(sd).WhereElementIsNotElementType().WherePasses(BoundingBoxIntersectsFilter(box)):
        cat = e.Category
        if cat is None or eid_val(e.Id) in own or e.ViewSpecific:
            continue
        try:
            if cat.CategoryType != CategoryType.Model or str(cat.BuiltInCategory) in NOT_IN_THE_WAY:
                continue
        except Exception:
            continue
        if CL.is_zone(e):
            continue
        bb = e.get_BoundingBox(None)
        if bb is None:
            continue
        zs = [xf.OfPoint(p).Z for p in (bb.Min, bb.Max)]
        if max(zs) < z0 or min(zs) > z1:
            continue
        kind, poly = "object", None
        name = u"{0} ({1})".format(cat.Name, MK.name_of(e)) if MK.name_of(e) else cat.Name
        c = getattr(e.Location, "Curve", None)
        if isinstance(e, Wall) and isinstance(c, Line):
            a, b = put(c.GetEndPoint(0)), put(c.GetEndPoint(1))
            d = (b - a).Normalize()
            nrm = XYZ(-d.Y, d.X, 0.0) * (e.Width / 2.0)
            poly, kind = [a + nrm, b + nrm, b - nrm, a - nrm], "wall"
            name = u"the wall ({0})".format(MK.name_of(e))
        elif str(cat.BuiltInCategory) == "OST_Doors" and getattr(e, "Host", None) is not None and \
                getattr(e.Location, "Point", None) is not None:
            poly = _door(e, view, put)
            if poly is not None:
                kind, name = "door", u"the swing of a door ({0})".format(MK.name_of(e))
        if poly is None:
            a, b = bb.Min, bb.Max
            poly = [put(XYZ(a.X, a.Y, 0)), put(XYZ(b.X, a.Y, 0)), put(XYZ(b.X, b.Y, 0)), put(XYZ(a.X, b.Y, 0))]
        out.append({"name": name, "kind": kind, "poly": poly, "id": eid_val(e.Id)})
    return out


def _door(e, view, put):
    """The plan footprint (host points) of the space a door's leaf sweeps: as wide as the door, on the side its plan
    lines reach to (record.swing_side), as deep as they reach. None for a door in a wall that is not straight."""
    from Autodesk.Revit.DB import Arc, Curve, GeometryInstance, Options
    hc = getattr(e.Host.Location, "Curve", None)
    w = 0.0
    for el in (e, getattr(e, "Symbol", None)):
        p = el.get_Parameter(BuiltInParameter.DOOR_WIDTH) if el is not None else None
        if p is not None and p.HasValue and p.AsDouble() > w:
            w = p.AsDouble()
    if not isinstance(hc, Line) or w <= 0.0:
        return None
    o = put(e.Location.Point)
    d = (put(hc.GetEndPoint(1)) - put(hc.GetEndPoint(0))).Normalize()
    n = XYZ(-d.Y, d.X, 0.0)
    half = getattr(e.Host, "Width", 0.0) / 2.0
    offs = []
    if view is not None:
        try:
            opt = Options()
            opt.View = view
            todo = list(e.get_Geometry(opt) or [])
            while todo:
                g = todo.pop()
                if isinstance(g, GeometryInstance):
                    todo.extend(list(g.GetInstanceGeometry()))
                elif isinstance(g, Curve):
                    pts = list(g.Tessellate()) if isinstance(g, Arc) else [g.GetEndPoint(0), g.GetEndPoint(1)]
                    for p in pts:
                        q = put(p) - o
                        if abs(q.X * d.X + q.Y * d.Y) <= w:        # the door's own lines, not a tag or a frame
                            offs.append(q.X * n.X + q.Y * n.Y)
        except Exception:
            offs = []
    h = d * (w / 2.0)
    side = REC.swing_side(offs, half, w)
    lo = min(0.0, min(k * dep for k, dep in side))
    hi = max(0.0, max(k * dep for k, dep in side))
    return [o - h + n * hi, o + h + n * hi, o + h + n * lo, o - h + n * lo]


def default_wall(doc):
    types = [t for t in FilteredElementCollector(doc).OfClass(WallType) if t.Kind == WallKind.Basic]

    def rank(t):
        n = MK.name_of(t).lower()
        return (0 if "interior" in n or "partition" in n else 1 if "generic" in n else 2, abs(t.Width / IN - 5.0), n)
    return min(types, key=rank) if types else None


# ---------------------------------------------------------------------------------------------------------------------
# Wall and finish
# ---------------------------------------------------------------------------------------------------------------------
def _material(doc, name, rgb, tile=False):
    for m in FilteredElementCollector(doc).OfClass(Material):
        if m.Name == name:
            return m.Id
    m = doc.GetElement(Material.Create(doc, name))
    m.Color = Color(*rgb)
    if tile:
        try:
            from commkitchen import finishes as KF
            m.SurfaceForegroundPatternId = KF._pattern(doc)
            m.SurfaceForegroundPatternColor = Color(170, 170, 165)
        except Exception:
            pass
    return m.Id


def finish_type(doc, kind):
    name = C.FINISH_TYPE[kind]
    base = None
    for wt in FilteredElementCollector(doc).OfClass(WallType):
        if MK.name_of(wt) == name:
            return wt
        if base is None and wt.Kind == WallKind.Basic:
            base = wt
    if base is None:
        return None
    wt = base.Duplicate(name)
    mat = _material(doc, u"ODI - CS FRP White", (244, 244, 238)) if kind == "frp" else \
        _material(doc, u"ODI - CS Ceramic Wall Tile White", (238, 236, 228), True)
    layers = List[CompoundStructureLayer]()
    layers.Add(CompoundStructureLayer(C.FINISH_T[kind] * IN, MaterialFunctionAssignment.Structure, mat))
    wt.SetCompoundStructure(CompoundStructure.CreateSimpleCompoundStructure(layers))
    return wt


def _wall(doc, fr, x0, x1, y, wt, h, notes, what, bounding=True):
    """A wall with its centre line on y, from x0 to x1."""
    try:
        w = Wall.Create(doc, Line.CreateBound(fr.pt(x0, y), fr.pt(x1, y)), wt.Id, fr.level.Id, h * IN, 0.0, False, False)
        for k in (0, 1):
            WallUtils.DisallowWallJoinAtEnd(w, k)
        if not bounding:
            p = w.get_Parameter(BuiltInParameter.WALL_ATTR_ROOM_BOUNDING)
            if p is not None and not p.IsReadOnly:
                p.Set(0)
        p = w.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        if p is not None:
            p.Set(COMMENT + what)
        return w
    except Exception as ex:
        notes.append(u"{0} not made: {1}".format(what.capitalize(), ex))
        return None


def _walls(doc, st, fr, opts, notes):
    """The backing wall (when asked) and the finish on it. fr: its y = 0 is the finished face."""
    cfg = st.cfg
    made = []
    tf = C.FINISH_T[cfg.finish]
    if cfg.backing in ("new", "half"):
        wt = doc.GetElement(opts.wall_type_id) if opts.wall_type_id is not None else default_wall(doc)
        if wt is None:
            notes.append(u"No basic wall type in the project: the wall behind the station is not drawn.")
        else:
            t = wt.Width / IN
            h = cfg.half_h if cfg.backing == "half" else cfg.ceiling_h
            e = tf + t                     # at the corner of an L it meets, or stops at, the other run's wall
            w = _wall(doc, fr, st.wall[0] - st.wall_ext[0] * e, st.wall[1] + st.wall_ext[1] * e, -tf - t / 2.0, wt, h, notes,
                      u"half wall" if cfg.backing == "half" else u"wall", bounding=cfg.backing != "half")
            made.append(w)
    ft = finish_type(doc, cfg.finish)
    if ft is None:
        notes.append(u"No basic wall type in the project: the wall finish is not drawn.")
    else:
        made.append(_wall(doc, fr, st.wall[0], st.wall[1], -tf / 2.0, ft, cfg.wall_h, notes,
                          C.FINISH_NAMES[cfg.finish].split(u",")[0] + u" (FDA 6-101.11)", bounding=False))
    return [w for w in made if w is not None]


# ---------------------------------------------------------------------------------------------------------------------
# Families
# ---------------------------------------------------------------------------------------------------------------------
def ensure_families(doc, app, resources_dir, st, progress=None):
    """Every family the station places, generated when missing. Outside a transaction. ({name: Family}, [failures])."""
    from commkitchen import famgen as FG
    FG.BIC.setdefault("casework", BuiltInCategory.OST_Casework)
    fams, failed = {}, []
    items = [i for g in st.legs for i in g.items]
    all_cabs = [c for g in st.legs for c in g.cabs]
    for key in sorted(set(i.key for i in items)):             # your own families first: they need no generated one
        o = OWN.of(st.cfg, key) if C.EQUIP[key].mount == C.COUNTER else None
        if o:
            try:
                from coffeestation import ownrvt
                fams[OWN_PREFIX + key] = ownrvt.load(doc, o, OWN.equip(st.cfg, key, C.EQUIP[key]), failed)
            except Exception as ex:
                failed.append(u"{0} (your family for {1}): {2}. The generated one is used".format(
                    o.get("name", u"?"), C.EQUIP[key].short, ex))
    cabs = {}
    if resources_dir:
        try:
            from coffeestation import prepare as PR
            from odishared import prepfamily as PF
            for kind, rec in PR.cabinets(PF.load(resources_dir)).items():
                if any(c.kind == kind for c in all_cabs):
                    f = PF.load_family(doc, resources_dir, rec)
                    if f is not None:
                        cabs[kind] = (f, rec)
                    else:
                        failed.append(u"{0} (prepared {1}) is neither in the project nor in _Resources\\Standards. "
                                      u"The generated one is used".format(rec["family"], C.CAB_KINDS[kind]))
        except Exception as ex:
            failed.append(u"Prepared cabinets not read: {0}".format(ex))
    specs = F.specs_for(st, skip=set(k[len(OWN_PREFIX):] for k in fams), skip_cabs=set(cabs))
    for kind, v in cabs.items():
        fams[CAB_PREFIX + kind] = v
    tpl = FK.find_template(app)
    names = sorted(specs)
    for k, n in enumerate(names):
        if progress:
            progress(k, len(names), n)
        try:
            fams[n], _how = FG.ensure_family(doc, app, resources_dir, specs[n], tpl)
        except Exception as ex:
            failed.append(u"{0}: {1}".format(n, ex))
    bad = sorted(set(u"{0} ({1}: {2})".format(x[0], x[1], x[3]) for x in FG.CONN_ERRORS))
    del FG.CONN_ERRORS[:]
    return fams, failed + ([u"Connectors not made: " + u"; ".join(bad[:5])] if bad else [])


def _place(doc, fam, fr, x, y, z, face, turn=0):
    """An instance of the family's first type with its origin at (x, y, z), its local -Y turned to `face` (model),
    then `turn` quarter turns counter-clockwise."""
    sym = FK.first_symbol(doc, fam)
    if not sym.IsActive:
        sym.Activate()
        doc.Regenerate()
    p = fr.pt(x, y)
    inst = doc.Create.NewFamilyInstance(p, sym, fr.level, StructuralType.NonStructural)
    if abs(z) > 1e-6:
        for bip in (BuiltInParameter.INSTANCE_ELEVATION_PARAM, BuiltInParameter.INSTANCE_FREE_HOST_OFFSET_PARAM,
                    BuiltInParameter.FAMILY_BASE_LEVEL_OFFSET_PARAM):
            q = inst.get_Parameter(bip)
            if q is not None and not q.IsReadOnly:
                q.Set(z * IN)
                break
    ang = math.atan2(face.X, -face.Y) + turn * math.pi / 2.0
    if abs(ang) > 1e-9:
        ElementTransformUtils.RotateElement(doc, inst.Id, Line.CreateBound(p, XYZ(p.X, p.Y, p.Z + 1.0)), ang)
    return inst


def _symbol(doc, fam, type_name=None):
    first = None
    for sid in fam.GetFamilySymbolIds():
        s = doc.GetElement(sid)
        n = s.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
        if type_name and n is not None and n.AsString() == type_name:
            return s
        first = first or s
    return first


def _place_fit(doc, fam, rec, fr, x, y, z, size=None):
    """A prepared vendor family standing where a generated one would: the centre of its back at (x, y), its base at z,
    its front to the customer, whatever its origin. size (w, d, h): set through its ODI Width / Depth / Height where
    Prepare Family gave it those (a type of that size is made when they are type parameters).
    Returns (instance, its real width in inches)."""
    sym = _symbol(doc, fam, rec.get("type"))
    turn = int(rec.get("turn", 0) or 0)
    ctl = set(rec.get("controls") or ())
    want = {}
    if size is not None:
        w, d, h = size
        if turn in (90, 270):
            w, d = d, w
        want = dict((n, v) for n, v in ((u"ODI Width", w), (u"ODI Depth", d), (u"ODI Height", h)) if n in ctl)
    typed = [(n, v) for n, v in sorted(want.items()) if sym.LookupParameter(n) is not None]
    if typed and any(abs(sym.LookupParameter(n).AsDouble() - v * IN) > 1e-4 for n, v in typed):
        base = sym.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM).AsString()
        name = u"{0} {1}".format(base, u" ".join(u"{0}{1:g}".format(n[4], v) for n, v in typed))
        sym = _symbol(doc, fam, name) if _symbol(doc, fam, name) is not None and _symbol(
            doc, fam, name).get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM).AsString() == name else sym.Duplicate(name)
        for n, v in typed:
            p = sym.LookupParameter(n)
            if p is not None and not p.IsReadOnly:
                p.Set(v * IN)
    if not sym.IsActive:
        sym.Activate()
        doc.Regenerate()
    o = XYZ(0.0, 0.0, fr.level.Elevation)
    inst = doc.Create.NewFamilyInstance(o, sym, fr.level, StructuralType.NonStructural)
    for n, v in want.items():
        p = inst.LookupParameter(n)
        if p is not None and not p.IsReadOnly:
            p.Set(v * IN)
    axis = Line.CreateBound(o, XYZ(o.X, o.Y, o.Z + 1.0))
    if turn:
        ElementTransformUtils.RotateElement(doc, inst.Id, axis, math.radians(turn))
    doc.Regenerate()
    bb = inst.get_BoundingBox(None)
    lp = getattr(inst.Location, "Point", None) or o
    a, b = bb.Min - lp, bb.Max - lp                # its box about its own origin, front to -Y
    ang = math.atan2(fr.V.X, -fr.V.Y)
    if abs(ang) > 1e-9:
        ElementTransformUtils.RotateElement(doc, inst.Id, Line.CreateBound(lp, XYZ(lp.X, lp.Y, lp.Z + 1.0)), ang)
    p = fr.pt(x - (a.X + b.X) / 2.0 / IN, y + b.Y / IN, z - a.Z / IN)
    ElementTransformUtils.MoveElement(doc, inst.Id, p - lp)
    return inst, (b.X - a.X) / IN


def _length(inst, name, inches):
    p = inst.LookupParameter(name)
    if p is not None and not p.IsReadOnly:
        p.Set(inches * IN)


base_of = REC.base_of                  # (x, y, z, facing) of an item's family origin


def _place_all(doc, st, fr, fams, res):
    cfg = st.cfg
    notes = res["notes"]
    made, by_item = [], {}

    def put(name, x, y, z, key, facing=0):
        fam = fams.get(name)
        if fam is None:
            res["missing"].append(name)
            return None
        face = fr.V if facing == 0 else (fr.X if facing > 0 else fr.U)
        try:
            inst = _place(doc, fam, fr, x, y, z, face)
        except Exception as ex:
            notes.append(u"{0} not placed: {1}".format(name, ex))
            return None
        OP.stamp(inst, key, SOURCE)
        made.append(inst)
        return inst

    for c in st.cabs:
        v = fams.get(CAB_PREFIX + c.kind)
        if v is None:
            put(F.cabinet_name(c.kind, c.w, cfg.cab_mat, F.cab_depth(cfg, c), cfg.cab_h), c.x,
                0.0 if getattr(c, "deep", False) else cfg.chase, 0.0, "cabinet_" + c.kind)
            continue
        try:                                   # a prepared vendor cabinet, sized to the bay where it can be
            inst, w = _place_fit(doc, v[0], v[1], fr, c.x, cfg.chase, 0.0, (c.w, cfg.cab_d, cfg.cab_h))
            OP.stamp(inst, "cabinet_" + c.kind, SOURCE)
            made.append(inst)
            res["own"] = res.get("own", 0) + 1
            if abs(w - c.w) > 0.5:
                notes.append(u"{0} is {1:g}\" wide in a {2:g}\" bay: it has no width parameter the tool can set".format(
                    v[1]["family"], round(w, 1), c.w))
        except Exception as ex:
            notes.append(u"{0} not placed: {1}".format(v[1]["family"], ex))
    top = put(C.top_family(cfg.top_mat), st.L / 2.0, 0.0, 0.0, "countertop")
    if top is not None:
        _length(top, "Counter Length", st.L)
        _length(top, "Counter Depth", cfg.counter_d)
        _length(top, "Counter Thickness", cfg.top_t)
        _length(top, "Counter Top", cfg.counter_h)
    if cfg.splash_h > 0.0 and st.wall[1] > st.wall[0]:
        sp = put(C.splash_family(cfg.top_mat), (st.wall[0] + st.wall[1]) / 2.0, 0.0, 0.0, "backsplash")
        if sp is not None:
            _length(sp, "Splash Length", st.wall[1] - st.wall[0])
            _length(sp, "Splash Height", cfg.splash_h)
            _length(sp, "Splash Bottom", cfg.counter_h)
    for i in st.items:
        if i.eq.family is None:                # a clear stretch of counter
            continue
        x, y, z, facing = base_of(st, i)
        o = OWN.of(cfg, i.key) if OWN_PREFIX + i.key in fams else None
        if o:                                  # your own family: its box where the generated one would stand
            dx, dy, dz = OWN.offset(o)
            inst = None
            try:
                if o.get("rec"):               # prepared with Prepare Family: placed by its real box
                    inst = _place_fit(doc, fams[OWN_PREFIX + i.key], o["rec"], fr, x, y, z)[0]
                else:
                    inst = _place(doc, fams[OWN_PREFIX + i.key], fr, x + dx, y + dy, z + dz, fr.V, o.get("turn", 0))
                OP.stamp(inst, i.key, SOURCE)
                made.append(inst)
                res["own"] = res.get("own", 0) + 1
            except Exception as ex:
                notes.append(u"{0} not placed: {1}".format(o["name"], ex))
        else:
            inst = put(i.eq.family, x, y, z, i.key, facing)
        if inst is not None:
            by_item[id(i)] = inst
            res["placed"] += 1
    doc.Regenerate()
    return made, by_item


# ---------------------------------------------------------------------------------------------------------------------
# Pipes
# ---------------------------------------------------------------------------------------------------------------------
def pipe_setup(doc):
    """({system: PipeType}, {system: PipingSystemType}) for the indirect waste and the water."""
    from Autodesk.Revit.DB.Plumbing import PipeType, PipingSystemType
    pts = list(FilteredElementCollector(doc).OfClass(PipeType))
    if not pts:
        return {}, {}
    src = MK.pick(pts, ("Copper", "Domestic", "Standard"), MK.has_fittings)
    types = {"indirect": MK.copy_type(doc, src, WASTE_TYPE), "cw": MK.copy_type(doc, src, WATER_TYPE)}
    sts = list(FilteredElementCollector(doc).OfClass(PipingSystemType))
    syss = {}
    for key, cls in (("indirect", "Sanitary"), ("cw", "DomesticColdWater")):
        got = [s for s in sts if str(s.SystemClassification) == cls]
        syss[key] = got[0] if got else None
    return types, syss


def _unit(a, b):
    d = math.sqrt(sum((q - p) ** 2 for p, q in zip(a, b))) or 1.0
    return tuple((q - p) / d for p, q in zip(a, b))


def build_pipes(doc, st, fr, by_item, notes):
    """The planned nets as pipes with elbows and tees, joined to the machines. Returns (elements, stats)."""
    from Autodesk.Revit.DB.Plumbing import Pipe
    stats = {"pipes": 0, "fittings": 0, "joined": 0, "failed": 0}
    types, syss = pipe_setup(doc)
    out = []
    plan = []
    for n in st.nets:
        pt, sy = types.get(n.system), syss.get(n.system)
        if pt is None or sy is None:
            notes.append(u"No pipe type or piping system for {0}: not drawn.".format(n.label))
            continue
        at = {}
        for a, b, dia in n.edges:
            try:
                p = Pipe.Create(doc, sy.Id, pt.Id, fr.level.Id, fr.pt(*a), fr.pt(*b))
                p.get_Parameter(BuiltInParameter.RBS_PIPE_DIAMETER_PARAM).Set(dia * IN)
                c = p.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
                if c is not None:
                    c.Set(COMMENT + n.label)
                OP.stamp(p, n.system, SOURCE)
                out.append(p)
                stats["pipes"] += 1
                at.setdefault(a, []).append((p, b))
                at.setdefault(b, []).append((p, a))
            except Exception as ex:
                stats["failed"] += 1
                if stats["failed"] <= 4:
                    notes.append(u"{0}: pipe not drawn ({1})".format(n.label, ex))
        plan.append((n, at))
    doc.Regenerate()
    for n, at in plan:
        for node, ends in at.items():
            p = fr.pt(*node)
            cs = [MK.nearest(pipe, p, free=False)[0] for pipe, _o in ends]
            if None in cs:
                continue
            try:
                if len(cs) == 1:
                    item = n.ends.get(node)
                    elem = by_item.get(id(item)) if item is not None else None
                    if elem is None:
                        continue                          # an open end: the air gap over the floor sink
                    c, d = MK.nearest(elem, p)
                    if c is not None and d < 0.5 * IN:
                        cs[0].ConnectTo(c)
                        stats["joined"] += 1
                    elif OWN.of(st.cfg, item.key):                # your own family: its connector is elsewhere
                        h = hose(doc, cs[0], elem, n.system, sy, fr.level, notes)
                        if h is not None:
                            c2 = h.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
                            if c2 is not None:
                                c2.Set(COMMENT + n.label + u" (hose)")
                            OP.stamp(h, n.system, SOURCE)
                            out.append(h)
                            stats["hoses"] = stats.get("hoses", 0) + 1
                            stats["joined"] += 1
                        else:
                            stats["loose"] = stats.get("loose", 0) + 1
                    else:
                        notes.append(u"{0}: no connector on the {1} where the pipe ends".format(n.label, item.name))
                    continue
                dirs = [_model_dir(fr, node, o) for _pipe, o in ends]
                f = MK.join(doc, cs, dirs)
                if f is not None:
                    OP.stamp(f, n.system, SOURCE)
                    out.append(f)
                    stats["fittings"] += 1
            except Exception as ex:
                stats["failed"] += 1
                if stats["failed"] <= 6:
                    notes.append(u"{0}: fitting not made at {1} ({2})".format(
                        n.label, u", ".join(u"{0:.0f}".format(v) for v in node), str(ex).split(u"\n")[0][:90]))
    return out, stats


HOSE_MAX = 60.0                       # inches: a connector farther from the pipe's end than this is not this pipe's


def hose(doc, end, elem, system, sys_type, level, notes):
    """A flexible pipe from the open end of a planned pipe (its connector `end`) to the connector of a downloaded
    family that takes it: cold water to a domestic cold water connector, indirect waste to a sanitary one, or to a
    piping connector that says neither. Returns the flex pipe, or None when the family has no such connector free,
    the project has no flexible pipe type, or Revit refuses."""
    from Autodesk.Revit.DB import Domain
    from Autodesk.Revit.DB.Plumbing import FlexPipe, FlexPipeType, PipeSystemType
    want, other = ((PipeSystemType.DomesticColdWater, PipeSystemType.Sanitary) if system == "cw" else
                   (PipeSystemType.Sanitary, PipeSystemType.DomesticColdWater))
    exact, loose = [], []
    for c in MK.connectors(elem):
        try:
            if c.Domain != Domain.DomainPiping or c.IsConnected:
                continue
            kind = c.PipeSystemType
        except Exception:
            continue
        if kind == want:
            exact.append(c)
        elif kind not in (other, PipeSystemType.DomesticHotWater, PipeSystemType.Vent):
            loose.append(c)
    a = end.Origin
    got = sorted(exact or loose, key=lambda c: c.Origin.DistanceTo(a))
    if not got or got[0].Origin.DistanceTo(a) > HOSE_MAX * IN:
        return None
    to = got[0]
    b = to.Origin
    if a.DistanceTo(b) < 0.5 * IN:
        end.ConnectTo(to)
        return None
    ft = FilteredElementCollector(doc).OfClass(FlexPipeType).FirstElement()
    if ft is None:
        if not [t for t in notes if u"flexible pipe type" in t]:
            notes.append(u"No flexible pipe type in the project: the hoses to your own families are not drawn. "
                         u"Load one (Systems > Flex Pipe) and Update.")
        return None
    lead = min(3.0 * IN, a.DistanceTo(b) / 4.0)
    pts = List[XYZ]()
    for p in (a, a + end.CoordinateSystem.BasisZ * lead, b + to.CoordinateSystem.BasisZ * lead, b):
        if pts.Count == 0 or pts[pts.Count - 1].DistanceTo(p) > 0.25 * IN:
            pts.Add(p)
    fp = None
    try:
        fp = FlexPipe.Create(doc, sys_type.Id, ft.Id, level.Id, pts)
        try:
            fp.get_Parameter(BuiltInParameter.RBS_PIPE_DIAMETER_PARAM).Set(end.Radius * 2.0)
        except Exception:
            pass
        doc.Regenerate()
        ends = MK.connectors(fp)
        min(ends, key=lambda c: c.Origin.DistanceTo(a)).ConnectTo(end)
        min(ends, key=lambda c: c.Origin.DistanceTo(b)).ConnectTo(to)
        return fp
    except Exception as ex:
        if fp is not None:
            try:
                doc.Delete(fp.Id)
            except Exception:
                pass
        notes.append(u"A hose to {0} was not made ({1})".format(MK.name_of(elem), str(ex).split(u"\n")[0][:90]))
        return None


def _model_dir(fr, a, b):
    p, q = fr.pt(*a), fr.pt(*b)
    d = (q - p).Normalize()
    return (d.X, d.Y, d.Z)


# ---------------------------------------------------------------------------------------------------------------------
# Circuits
# ---------------------------------------------------------------------------------------------------------------------
def _set(elem, name, value, unit=None):
    p = elem.LookupParameter(name)
    if p is None or p.IsReadOnly:
        return
    try:
        p.Set(UnitUtils.ConvertToInternalUnits(float(value), unit) if unit is not None else value)
    except Exception:
        pass


def build_circuits(doc, st, by_item, panel_id, notes):
    from Autodesk.Revit.DB.Electrical import ElectricalSystem, ElectricalSystemType
    from commkitchen import elecbuild as EB
    cs = R.circuits(st)
    panel = doc.GetElement(eid(panel_id)) if panel_id else None
    stats = {"made": 0, "on_panel": 0, "failed": 0, "own": 0}
    todo = []
    for c in cs:
        els = [by_item.get(id(m)) for m in c.members]
        els = [e for e in els if e is not None and EB.has_power(e)]
        item = getattr(c, "item", None)
        mine = by_item.get(id(item)) if item is not None and OWN.of(st.cfg, item.key) else None
        if mine is not None and not EB.has_power(mine):
            mine = None
        says = mine is not None and "kw" in OWN.util(OWN.of(st.cfg, item.key))
        for e in els:
            _set(e, KFS.P_POLES, int(c.poles))
            _set(e, KFS.P_VOLT, c.volts, UnitTypeId.Volts)
            _set(e, KFS.P_VA, 0.0 if says else c.va / len(els), UnitTypeId.VoltAmperes)   # the family carries its own
            _set(e, KFS.P_BREAKER, u"{0} A {1}P".format(c.breaker, c.poles))
        if els or mine is not None:
            todo.append((c, els, mine, says))
    doc.Regenerate()
    refused = {}
    for c, els, mine, says in todo:
        s = None
        if mine is not None:                   # your own family's power connector, on its machine's circuit
            try:
                s = ElectricalSystem.Create(doc, List[ElementId]([e.Id for e in els + [mine]]),
                                            ElectricalSystemType.PowerCircuit)
                stats["own"] += 1
            except Exception as ex:
                notes.append(u"{0}: {1}'s power connector is not on the circuit ({2}); the receptacle is".format(
                    c.label, MK.name_of(mine), str(ex).split(u"\n")[0][:90]))
                if says:                       # the receptacle carries the load after all
                    for e in els:
                        _set(e, KFS.P_VA, c.va / len(els), UnitTypeId.VoltAmperes)
                    doc.Regenerate()
        if s is None and els:
            try:
                s = ElectricalSystem.Create(doc, List[ElementId]([e.Id for e in els]), ElectricalSystemType.PowerCircuit)
            except Exception as ex:
                notes.append(u"{0}: circuit not made ({1})".format(c.label, str(ex).split(u"\n")[0][:90]))
        if s is None:
            stats["failed"] += 1
            continue
        stats["made"] += 1
        p = s.get_Parameter(BuiltInParameter.RBS_ELEC_CIRCUIT_NAME)
        if p is not None and not p.IsReadOnly:
            p.Set(c.label)
        if panel is not None:
            try:
                s.SelectPanel(panel)
                stats["on_panel"] += 1
            except Exception as ex:
                refused.setdefault(str(ex).split("\n")[0][:110], []).append(c.volt_text)
        p = s.get_Parameter(BuiltInParameter.RBS_ELEC_CIRCUIT_RATING_PARAM)
        if p is not None and not p.IsReadOnly:
            try:
                p.Set(UnitUtils.ConvertToInternalUnits(float(c.breaker), UnitTypeId.Amperes))
            except Exception:
                pass
        num = u""
        try:
            if s.BaseEquipment is not None:
                num = u"{0}-{1}".format(s.PanelName, s.CircuitNumber)
        except Exception:
            pass
        for e in els + ([mine] if mine is not None else []):
            _set(e, KFS.P_CIRCUIT, num or u"(no panel)")
    for why, vs in refused.items():
        notes.append(u"{0} circuit(s) not taken by the panel ({1}): {2}".format(len(vs), u", ".join(sorted(set(vs))), why))
    return stats


# ---------------------------------------------------------------------------------------------------------------------
# Clearances
# ---------------------------------------------------------------------------------------------------------------------
def zone_list(st, fr, by_item):
    ang = math.atan2(fr.X.Y, fr.X.X)
    out = []
    for z in st.zones:
        c = fr.pt((z.x0 + z.x1) / 2.0, (z.y0 + z.y1) / 2.0)
        owner = by_item.get(id(z.of)) if z.of is not None else None
        out.append(CL.Zone(z.name, z.kind, (c.X, c.Y), z.x1 - z.x0, z.y1 - z.y0, angle=ang,
                           owner=z.of.name if z.of is not None else u"Coffee station",
                           owner_key=z.of.key if z.of is not None else u"",
                           owner_id=eid_val(owner.Id) if owner is not None else None, code=z.code, source=SOURCE))
    return out


# ---------------------------------------------------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------------------------------------------------
def where(e):
    """(x, y, z) of an element, in feet: its placing point, or the middle of its box."""
    p = getattr(getattr(e, "Location", None), "Point", None)
    if p is None:
        b = e.get_BoundingBox(None)
        if b is None:
            return None
        p = (b.Min + b.Max) * 0.5
    return (p.X, p.Y, p.Z)


def _record_schema(make=False):
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import AccessLevel, Schema, SchemaBuilder
    sc = Schema.Lookup(System.Guid(RECORD))
    if sc is not None or not make:
        return sc
    sb = SchemaBuilder(System.Guid(RECORD))
    sb.SetSchemaName("ODICoffeeStation")
    sb.SetReadAccessLevel(AccessLevel.Public)
    sb.SetWriteAccessLevel(AccessLevel.Public)
    sb.AddSimpleField("Data", System.String)
    return sb.Finish()


def _records(doc):
    """[(DataStorage, record dict)] of every station recorded in the model."""
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import DataStorage, ExtensibleStorageFilter
    if _record_schema() is None:
        return []
    out = []
    for e in FilteredElementCollector(doc).OfClass(DataStorage).WherePasses(ExtensibleStorageFilter(System.Guid(RECORD))):
        d = OU.record(e, RECORD)
        if REC.good(d):
            out.append((e, d))
    return out


def store_record(doc, rec):
    """Keep the record of a placed station in the model (in the caller's transaction); one per unit."""
    from odishared import jsontext as json
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import DataStorage, Entity
    for e, d in _records(doc):
        if d.get("unit") == rec["unit"]:
            doc.Delete(e.Id)
    ds = DataStorage.Create(doc)
    try:
        ds.Name = u"ODI Coffee Station {0}".format(rec["unit"])
    except Exception:
        pass
    ent = Entity(_record_schema(True))
    ent.Set[System.String]("Data", json.dumps(rec))
    ds.SetEntity(ent)
    return ds


def stations(doc, room=False):
    """The coffee stations placed in the model that can be opened again: [{"uid", "name", "rec", "ids", "now",
    "seen"}]. ids: every element of the unit; now: {element id: (x, y, z) or None} of the items the record names;
    seen: with room, what stands in front of it (around()). Reads only."""
    recs = dict((d.get("unit"), d) for _e, d in _records(doc))
    out = []
    if not recs:
        return out
    for u in OU.read(doc):
        d = recs.get(u.uid)
        if d is None:
            continue
        now = {}
        for v in REC.ids(d).values():
            e = doc.GetElement(eid(v))
            now[v] = where(e) if e is not None else None
        s = {"uid": u.uid, "name": u.name, "rec": d, "ids": [eid_val(i) for i in u.ids()], "now": now, "seen": None}
        if room:                           # and the room around it, for Check
            try:
                s["seen"] = around(doc, s, L.plan(REC.config(d)))
            except Exception:
                s["seen"] = None
        out.append(s)
    return out


LENGTHS = ("Counter Length", "Counter Depth", "Counter Top", "Counter Thickness", "Splash Height")


def unrecorded(doc):
    """[{"uid", "name"}] of the coffee stations in the model placed before the record was kept: they are read in with
    adopt(). Reads only."""
    have = set(d.get("unit") for _e, d in _records(doc))
    return [{"uid": u.uid, "name": u.name} for u in OU.read(doc) if u.uid.startswith(UNIT) and u.uid not in have]


def parts_of(doc, uid):
    """What record.adopt reads of a placed station's elements: [{"id", "key", "fam", "p", "pz", "dir", "params",
    "comment", "box", "conns", "level"}] (feet, the lengths in inches). Reads only."""
    from Autodesk.Revit.DB import FamilyInstance, Options as GOptions
    u = [x for x in OU.read(doc) if x.uid == uid]
    if not u:
        return []
    out = []
    boxes = {}
    for i in u[0].ids():
        e = doc.GetElement(i)
        if e is None:
            continue
        w = where(e)
        if w is None:
            continue
        d = {"id": eid_val(e.Id), "key": OP.get_text(e, OP.ITEM_KEY) or None, "fam": None, "p": (w[0], w[1]),
             "pz": w[2], "dir": (0.0, 1.0), "params": {}, "comment": u"", "box": None, "conns": 0, "level": None}
        c = e.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        d["comment"] = (c.AsString() if c is not None and c.HasValue else u"") or u""
        try:
            d["level"] = eid_val(e.LevelId)
        except Exception:
            pass
        if isinstance(e, FamilyInstance):
            sym = e.Symbol
            d["fam"] = sym.FamilyName
            y = e.GetTransform().BasisY
            d["dir"] = (y.X, y.Y)
            for n in LENGTHS:
                q = e.LookupParameter(n) or sym.LookupParameter(n)
                if q is not None and q.HasValue:
                    d["params"][n] = q.AsDouble() / IN
            d["conns"] = len(MK.connectors(e))
            if sym.Id not in boxes:
                bb = None
                try:
                    bb = sym.get_Geometry(GOptions()).GetBoundingBox()
                except Exception:
                    bb = None
                boxes[sym.Id] = None if bb is None else [v / IN for v in (bb.Min.X, bb.Min.Y, bb.Min.Z,
                                                                          bb.Max.X, bb.Max.Y, bb.Max.Z)]
            d["box"] = boxes[sym.Id]
        out.append(d)
    return out


def adopt(doc, uid, prepared=()):
    """Read in a station placed before the record: its design read back from what it placed (record.adopt), kept as
    its record in one transaction ("Read coffee station"). Nothing it placed is changed. Returns (record, notes);
    raises ValueError with the reason when it cannot be read."""
    parts = parts_of(doc, uid)
    got = REC.adopt(parts, prepared)
    st = L.plan(got["cfg"])
    items = REC.pair(st, got["frames"], parts)
    level = got["level"]
    if level is None or doc.GetElement(eid(level)) is None:
        raise ValueError(u"its level was not found")
    rec = REC.pack(got["cfg"], opts_of(Options()), got["origin"], got["U"], got["V"], level, st.L, uid, items)
    t = Transaction(doc, "Read coffee station")
    t.Start()
    try:
        store_record(doc, rec)
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    return rec, got["notes"]


def station_of(doc, ids):
    """The placed station any of these elements belongs to (as stations() gives it), or None."""
    want = set(eid_val(i) for i in ids)
    for s in stations(doc):
        if want & set(s["ids"]):
            return s
    return None


def update(doc, old, st, opts, fams):
    """The placed station `old` (one of stations()) is taken out and st built in its place: on the same line and
    level, with the same unit ID and name, as one undo step. Returns build()'s result dict."""
    rec = old["rec"]
    level = doc.GetElement(eid(rec["level"]))
    if level is None:
        raise ValueError(u"the level the station was placed on is no longer in the model")
    o = REC.origin_for(rec, st.cfg, st.L)
    tg = TransactionGroup(doc, "Update ODI Coffee Station")
    tg.Start()
    t = None
    try:
        t = Transaction(doc, "Coffee station: take out what was placed")
        t.Start()
        MK.quiet(t)
        every = OU.read(doc)
        mine = [u for u in every if u.uid == old["uid"]]
        if mine:
            UX.remove(doc, mine, clean=False, every=every)
        t.Commit()
        res = build(doc, st, XYZ(*o), XYZ(*rec["U"]), XYZ(*rec["V"]), level, opts, fams, uid=old["uid"],
                    name=old["name"])
        tg.Assimilate()
    except Exception:
        if t is not None and t.HasStarted() and not t.HasEnded():
            t.RollBack()
        if tg.HasStarted() and not tg.HasEnded():
            tg.RollBack()
        raise
    return res


def build(doc, st, origin, U, V, level, opts, fams, uid=None, name=None):
    """Place the station. origin, U, V: odishared.placing's frame of the wall line, st.L long. uid, name: of the
    placed station this one takes the place of (update). Returns a result dict."""
    cfg = st.cfg
    notes = []
    res = {"notes": notes, "placed": 0, "missing": [], "unit": None, "pipes": None, "circuits": None, "zones": 0,
           "ids": {}}
    # with a wall that is there the line is its face and the finish goes on it; a new wall stands behind the line
    runs = frames(st, origin, U, V, level)
    kit = CL.get_kit(doc, notes) if opts.clearances else None
    try:
        OP.ensure_item_params(doc, doc.Application)
        OP.ensure_unit_params(doc, doc.Application)
    except Exception as ex:
        notes.append(u"ODI Item and Unit parameters not bound: {0}".format(ex))
    uid = uid or UNIT + uuid.uuid4().hex[:6].upper()
    res["unit"] = uid
    placed = {}                            # {rules.tag: (element id, where it is)}: the record checks them later
    t = None
    tg = TransactionGroup(doc, "ODI Coffee Station")
    tg.Start()
    try:
        t = Transaction(doc, "Coffee station wall and finish")
        t.Start()
        made = []
        for g, f in runs:
            made += _walls(doc, g, f, opts, notes)
        t.Commit()

        t = Transaction(doc, "Coffee station casework and equipment")
        t.Start()
        by_item = {}
        for g, f in runs:
            insts, got = _place_all(doc, g, f, fams, res)
            made += insts
            by_item.update(got)
            for i in g.items:                  # {rules.tag: [element ids]}: the window zooms to them
                if id(i) in got:
                    res["ids"].setdefault(R.tag(i), []).append(got[id(i)].Id)
                    placed[R.tag(i)] = got[id(i)]
        t.Commit()

        if opts.pipes and any(g.nets for g, _f in runs):
            t = Transaction(doc, "Coffee station pipes")
            t.Start()
            MK.quiet(t)
            del MK.DROPPED[:]
            try:
                for g, f in runs:
                    if not g.nets:
                        continue
                    pipes, stats = build_pipes(doc, g, f, by_item, notes)
                    made += pipes
                    if res["pipes"] is None:
                        res["pipes"] = stats
                    else:
                        for k, v in stats.items():
                            res["pipes"][k] = res["pipes"].get(k, 0) + v
            except Exception as ex:
                notes.append(u"Pipes not drawn: {0}".format(ex))
            t.Commit()
            if MK.DROPPED:
                notes.append(u"{0} pipe piece(s) too short for their fittings were removed.".format(len(MK.DROPPED)))
                del MK.DROPPED[:]

        if opts.circuits:
            t = Transaction(doc, "Coffee station circuits")
            t.Start()
            MK.quiet(t)
            try:
                res["circuits"] = build_circuits(doc, st, by_item, opts.panel_id, notes)
                t.Commit()
            except Exception as ex:
                t.RollBack()
                notes.append(u"Circuits not made: {0}".format(ex))

        t = Transaction(doc, "Coffee station unit")
        t.Start()
        name = name or OU.default_name(uid)
        zones = []
        if kit is not None:
            res["zones"] = CL.place_all(doc, kit, level, [z for g, f in runs for z in zone_list(g, f, by_item)],
                                        notes, zones)
        bad = 0
        for e in made + zones:
            try:
                if e is not None and e.IsValidObject:
                    OU.mark(e, uid, name)
            except Exception:
                bad += 1
        if bad:
            notes.append(u"{0} element(s) could not be marked as part of the station.".format(bad))
        try:
            doc.Regenerate()
            items = dict((k, (eid_val(e.Id), where(e))) for k, e in placed.items() if e.IsValidObject and where(e))
            res["record"] = REC.pack(cfg, opts_of(opts), (origin.X, origin.Y, origin.Z), (U.X, U.Y, U.Z),
                                     (V.X, V.Y, V.Z), eid_val(level.Id), st.L, uid, items)
            store_record(doc, res["record"])
        except Exception as ex:
            notes.append(u"The station's record was not kept ({0}): it cannot be opened again for Update or "
                         u"Check.".format(str(ex).split(u"\n")[0][:90]))
        t.Commit()
        tg.Assimilate()
    except Exception:
        if t is not None and t.HasStarted() and not t.HasEnded():
            t.RollBack()
        if tg.HasStarted() and not tg.HasEnded():
            tg.RollBack()
        raise
    return res
