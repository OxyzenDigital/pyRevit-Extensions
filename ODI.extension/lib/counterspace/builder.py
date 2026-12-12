# -*- coding: utf-8 -*-
"""Place a planned counter space (layout.Space) in the Revit model. (Revit / IronPython.)

Frame: the base line is the face of the wall behind the back bar, drawn with odishared.placing. Space x runs from the
customer's left to their right, y out from that face toward the customers, z above the level.

    back wall (optional)     a new full-height wall behind the line
    casework                 the back bar's base cabinets, the front counter's showcases and cabinets, the tops set
                             to length, the shelving, the gate, the closed end
    equipment                registers, lottery terminal and dispensers, displays, the food case, the drive-through
                             window's marker, a receptacle for everything with a plug (its volts and load set)
    clearances (optional)    the cashiers' aisle, the customers' floor, the clear floor spaces (odishared.clearance)
    unit                     ODI Unit ID 'CT-...' on all of it (the Select Unit and Remove Unit buttons)

Circuits (optional): one power circuit per register and machine, on the panel picked.
Not made: data, the hand sink's pipes, the opening for a drive-through window.
"""

import math
import uuid

import System

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    ElementId,
    ElementTransformUtils,
    FilteredElementCollector,
    Line,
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

from counterspace import catalog as C
from counterspace import famspecs as F
from counterspace import record as REC
from commkitchen import famspecs as KFS
from odishared import clearance as CL
from odishared import famkit as FK
from odishared import params as OP
from odishared import units as OU

IN = 1.0 / 12.0
UNIT = u"CT-"
SOURCE = C.SOURCE
COMMENT = u"ODI Counter Space: "


def eid_val(i):
    try:
        return i.Value
    except AttributeError:
        return i.IntegerValue


class Options(object):
    def __init__(self, **kw):
        self.wall_type_id = None        # the new wall's type (None: an interior partition)
        self.clearances = True
        self.circuits = True            # one power circuit per receptacle
        self.panel_id = None            # the panel they go on (None: assign them in Revit)
        for k, v in kw.items():
            setattr(self, k, v)


class Frame(object):
    """Space (x, y, z inches) -> model XYZ (feet). origin, U, V as odishared.placing gives them for the wall line:
    V out of the wall, U x V up, so U runs from the customer's right to their left."""

    def __init__(self, origin, U, V, level, length):
        self.U = XYZ(U.X, U.Y, 0.0).Normalize()
        self.V = XYZ(V.X, V.Y, 0.0).Normalize()
        self.o = XYZ(origin.X, origin.Y, 0.0) + self.U * (length * IN)      # the customer's left end
        self.level = level
        self.X = self.U.Negate()

    def pt(self, x, y, z=0.0):
        p = self.o + self.X * (x * IN) + self.V * (y * IN)
        return XYZ(p.X, p.Y, self.level.Elevation + z * IN)

    def face(self, f):
        return {"+y": self.V, "-y": self.V.Negate(), "+x": self.X, "-x": self.U}[f]


def _name(e):
    p = e.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
    return (p.AsString() or u"") if p is not None else u""


def default_wall(doc):
    types = [t for t in FilteredElementCollector(doc).OfClass(WallType) if t.Kind == WallKind.Basic]

    def rank(t):
        n = _name(t).lower()
        return (0 if "interior" in n or "partition" in n else 1 if "generic" in n else 2, abs(t.Width / IN - 5.0), n)
    return min(types, key=rank) if types else None


def _wall(doc, sp, fr, opts, notes):
    wt = doc.GetElement(opts.wall_type_id) if opts.wall_type_id is not None else default_wall(doc)
    if wt is None:
        notes.append(u"No basic wall type in the project: the wall behind the counter is not drawn.")
        return []
    try:
        y = -wt.Width / IN / 2.0
        x0, x1 = 0.0, sp.L
        cfg = sp.cfg
        if cfg.is_l:                       # the two walls of an L meet on their centrelines at the corner
            reach = -y + (cfg.back_d if cfg.wing == "side" else 0.0)
            corner_right = (cfg.wing == "side") == (cfg.shape == "L")
            if corner_right:
                x1 += reach
            else:
                x0 -= reach
        w = Wall.Create(doc, Line.CreateBound(fr.pt(x0, y), fr.pt(x1, y)), wt.Id, fr.level.Id,
                        sp.cfg.ceiling_h * IN, 0.0, False, False)
        for k in (0, 1):
            WallUtils.DisallowWallJoinAtEnd(w, k)
        p = w.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        if p is not None:
            p.Set(COMMENT + u"wall behind the back bar")
        return [w]
    except Exception as ex:
        notes.append(u"Wall not made: {0}".format(ex))
        return []


def _ceiling_type(doc):
    from Autodesk.Revit.DB import CeilingType
    types = list(FilteredElementCollector(doc).OfClass(CeilingType))

    def rank(t):
        n = _name(t).lower()
        tile = ("acoustic" in n or "act " in n or n.startswith("act") or "tile" in n or "2' x 4'" in n or
                "600 x 1200" in n or "600 x 600" in n)
        return (0 if tile else 2 if ("plywood" in n or "stud" in n) else 1, n)
    return min(types, key=rank) if types else None


def _ceiling(doc, sp, fr, notes):
    """A ceiling over the counter space and the customers' floor, at cfg.clg_h."""
    from System.Collections.Generic import List
    from Autodesk.Revit.DB import Ceiling, CurveLoop
    ct = _ceiling_type(doc)
    if ct is None:
        notes.append(u"No ceiling type in the project: the ceiling is not drawn.")
        return []
    x0, x1, y0, y1 = sp.ceiling_box
    pts = [fr.pt(x0, y0), fr.pt(x1, y0), fr.pt(x1, y1), fr.pt(x0, y1)]
    loop = CurveLoop()
    for a, b in zip(pts, pts[1:] + pts[:1]):
        loop.Append(Line.CreateBound(a, b))
    loops = List[CurveLoop]()
    loops.Add(loop)
    try:
        c = Ceiling.Create(doc, loops, ct.Id, fr.level.Id)
    except Exception as ex:
        notes.append(u"Ceiling not made: {0}".format(str(ex).split(u"\n")[0][:120]))
        return []
    p = c.get_Parameter(BuiltInParameter.CEILING_HEIGHTABOVELEVEL_PARAM)
    if p is not None and not p.IsReadOnly:
        p.Set(sp.cfg.clg_h * IN)
    p = c.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
    if p is not None:
        p.Set(COMMENT + u"ceiling over the counter and the customers' floor")
    return [c]


# ---------------------------------------------------------------------------------------------------------------------
# Families
# ---------------------------------------------------------------------------------------------------------------------
def _spaces(sp):
    """[Space] of a Space, a Wing or a list of them."""
    if isinstance(sp, (list, tuple)):
        return [getattr(w, "sp", w) for w in sp]
    return [getattr(sp, "sp", sp)]


def ensure_families(doc, app, resources_dir, sp, progress=None):
    """Every family the space (or the wings) places, generated when missing. Outside a transaction.
    ({name: Family}, [failures])."""
    from commkitchen import famgen as FG
    FG.BIC.setdefault("casework", BuiltInCategory.OST_Casework)
    FG.BIC.setdefault("security", BuiltInCategory.OST_SecurityDevices)
    FG.BIC.setdefault("lightdev", BuiltInCategory.OST_LightingDevices)
    specs = {}
    for s in _spaces(sp):
        specs.update(F.specs_for(s))
    tpl = FK.find_template(app)
    fams, failed = {}, []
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


def _place(doc, fam, fr, x, y, z, face):
    """An instance of the family's first type with its origin at (x, y, z), its local -Y (its front) turned to `face`."""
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
    ang = math.atan2(face.X, -face.Y)
    if abs(ang) > 1e-9:
        ElementTransformUtils.RotateElement(doc, inst.Id, Line.CreateBound(p, XYZ(p.X, p.Y, p.Z + 1.0)), ang)
    return inst


def _length(inst, name, inches):
    p = inst.LookupParameter(name)
    if p is not None and not p.IsReadOnly:
        p.Set(inches * IN)


def _set(elem, name, value, unit=None):
    p = elem.LookupParameter(name)
    if p is None or p.IsReadOnly:
        return
    try:
        p.Set(UnitUtils.ConvertToInternalUnits(float(value), unit) if unit is not None else value)
    except Exception:
        pass


def _place_all(doc, sp, fr, fams, res, by_part, wing=0, cnt=None):
    """cnt: record.Counter shared by the wings; every piece placed goes in res["items"] under its record tag."""
    cfg = sp.cfg
    notes = res["notes"]
    made = []
    cnt = cnt if cnt is not None else REC.Counter()

    def put(name, x, y, z, key, face="+y"):
        t_ = cnt.next(wing, key)
        fam = fams.get(name)
        if fam is None:
            res["missing"].append(name)
            return None
        try:
            inst = _place(doc, fam, fr, x, y, z, fr.face(face))
        except Exception as ex:
            notes.append(u"{0} not placed: {1}".format(name, ex))
            return None
        OP.stamp(inst, key, SOURCE)
        made.append(inst)
        res.setdefault("items", {})[t_] = inst
        res["ids"].setdefault(key, []).append(inst.Id)
        res["placed"] += 1
        return inst

    for b in sp.bases:
        put(F.base_name(b), b.x, b.y0, 0.0, b.kind)
    for t in sp.tops:
        top = put(C.top_family(cfg.top_mat), (t.x0 + t.x1) / 2.0, t.y0, 0.0, "countertop")
        if top is not None:
            _length(top, "Counter Length", t.x1 - t.x0)
            _length(top, "Counter Depth", t.d)
            _length(top, "Counter Thickness", cfg.top_t)
            _length(top, "Counter Top", t.h)
    for p in sp.parts:
        x, y = p.origin
        inst = put(F.part_name(p), x, y, p.z0, p.key, p.face)
        if inst is None:
            continue
        by_part[id(p)] = inst
        load = p.item if p.powered else (p.of.item if p.key == "recept" and p.of is not None else None)
        if load is not None:
            _set(inst, KFS.P_POLES, 1)
            _set(inst, KFS.P_VOLT, 120.0, UnitTypeId.Volts)
            _set(inst, KFS.P_VA, load.kw * 1000.0, UnitTypeId.VoltAmperes)
            _set(inst, KFS.P_BREAKER, u"20 A 1P")
    doc.Regenerate()
    return made


# ---------------------------------------------------------------------------------------------------------------------
# Circuits
# ---------------------------------------------------------------------------------------------------------------------
def build_circuits(doc, cs, by_part, panel_id, notes):
    """One power circuit per rules.circuits(sp), from its receptacle; on the panel when one is given. Returns
    {"made", "on_panel", "failed"}."""
    from System.Collections.Generic import List
    from Autodesk.Revit.DB import ElementId
    from Autodesk.Revit.DB.Electrical import ElectricalSystem, ElectricalSystemType
    from commkitchen import elecbuild as EB
    from counterspace import rules as R
    panel = None
    if panel_id:
        try:
            panel = doc.GetElement(ElementId(System.Int64(panel_id)))
        except Exception:
            panel = doc.GetElement(ElementId(int(panel_id)))
    stats = {"made": 0, "on_panel": 0, "failed": 0}
    todo = []
    for c in cs:
        els = [by_part.get(id(m)) for m in c.members]
        els = [e for e in els if e is not None and EB.has_power(e)]
        for e in els:
            _set(e, KFS.P_POLES, int(c.poles))
            _set(e, KFS.P_VOLT, c.volts, UnitTypeId.Volts)
            _set(e, KFS.P_VA, c.va / len(els), UnitTypeId.VoltAmperes)     # lights: shared evenly
            _set(e, KFS.P_BREAKER, u"{0} A {1}P".format(max(c.breaker, 20), c.poles))
        if els:
            todo.append((c, els))
        else:
            stats["failed"] += 1
            notes.append(u"{0}: no receptacle with a power connector, so no circuit".format(c.label))
    doc.Regenerate()
    refused = {}
    for c, els in todo:
        try:
            s = ElectricalSystem.Create(doc, List[ElementId]([e.Id for e in els]), ElectricalSystemType.PowerCircuit)
        except Exception as ex:
            s = None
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
                refused.setdefault(str(ex).split("\n")[0][:110], []).append(c.label)
        p = s.get_Parameter(BuiltInParameter.RBS_ELEC_CIRCUIT_RATING_PARAM)
        if p is not None and not p.IsReadOnly:
            try:
                p.Set(UnitUtils.ConvertToInternalUnits(float(max(c.breaker, 20)), UnitTypeId.Amperes))
            except Exception:
                pass
        num = u""
        try:
            if s.BaseEquipment is not None:
                num = u"{0}-{1}".format(s.PanelName, s.CircuitNumber)
        except Exception:
            pass
        for e in els:
            _set(e, KFS.P_CIRCUIT, num or u"(no panel)")
    for why, vs in refused.items():
        notes.append(u"{0} circuit(s) not taken by the panel: {1}".format(len(vs), why))
    return stats


# ---------------------------------------------------------------------------------------------------------------------
# Clearances
# ---------------------------------------------------------------------------------------------------------------------
def zone_list(sp, fr):
    ang = math.atan2(fr.X.Y, fr.X.X)
    out = []
    for z in sp.zones:
        c = fr.pt((z.x0 + z.x1) / 2.0, (z.y0 + z.y1) / 2.0)
        out.append(CL.Zone(z.name, z.kind, (c.X, c.Y), z.x1 - z.x0, z.y1 - z.y0, angle=ang, owner=u"Counter space",
                           code=z.code, source=SOURCE))
    return out


# ---------------------------------------------------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------------------------------------------------
class _Opts(object):
    pass


def opts_of(opts):
    """What a record keeps of the build's options, under the window's names."""
    o = _Opts()
    o.circuits = bool(getattr(opts, "circuits", False))
    o.clearances = bool(getattr(opts, "clearances", False))
    o.panel = getattr(opts, "panel_id", None) or 0
    return o


def wing_frames(ws, origin, U, V, level):
    """[(Space, Frame)] of layout.Wing's placed from the main wing's frame (origin, U, V)."""
    out = []
    main = None
    for w in ws:
        sp = getattr(w, "sp", w)
        if main is None:
            main = Frame(origin, U, V, level, sp.L)
            out.append((sp, main))
            continue
        o, u, v = w.origin, w.u, w.v       # in the main wing's space: its x runs along main.X, its y along main.V
        X = main.X * u[0] + main.V * u[1]
        Uw = X.Negate()
        Vw = main.X * v[0] + main.V * v[1]
        x0 = main.pt(o[0], o[1])           # the wing's x = 0, its customers' left end
        wo = XYZ(x0.X, x0.Y, 0.0) - Uw * (sp.L * IN)
        out.append((sp, Frame(wo, Uw, Vw, level, sp.L)))
    return out


# ---------------------------------------------------------------------------------------------------------------------
# The record of a placed counter space, Check and Update
# ---------------------------------------------------------------------------------------------------------------------
RECORD = "b3d1c0a7-4e52-4f86-9a1d-6c2e8f0b7d35"       # the schema of a placed counter space's record (record.py)


def eid(v):
    try:
        return ElementId(System.Int64(int(v)))
    except Exception:
        return ElementId(int(v))


def eid_val(i):
    v = getattr(i, "Value", None)
    return int(v) if v is not None else int(i.IntegerValue)


def where(e):
    """(x, y, z) feet of an element: its location point, or the middle of its box."""
    loc = getattr(e, "Location", None)
    p = getattr(loc, "Point", None)
    if p is None:
        b = e.get_BoundingBox(None)
        if b is None:
            return None
        p = (b.Min + b.Max) * 0.5
    return (p.X, p.Y, p.Z)


def _record_schema(make=False):
    from Autodesk.Revit.DB.ExtensibleStorage import AccessLevel, Schema, SchemaBuilder
    sc = Schema.Lookup(System.Guid(RECORD))
    if sc is not None or not make:
        return sc
    sb = SchemaBuilder(System.Guid(RECORD))
    sb.SetSchemaName("ODICounterSpace")
    sb.SetReadAccessLevel(AccessLevel.Public)
    sb.SetWriteAccessLevel(AccessLevel.Public)
    sb.AddSimpleField("Data", System.String)
    return sb.Finish()


def _records(doc):
    """[(DataStorage, record dict)] of every counter space recorded in the model."""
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
    """Keep the record of a placed counter space in the model (in the caller's transaction); one per unit."""
    import json
    from Autodesk.Revit.DB.ExtensibleStorage import DataStorage, Entity
    for e, d in _records(doc):
        if d.get("unit") == rec["unit"]:
            doc.Delete(e.Id)
    ds = DataStorage.Create(doc)
    try:
        ds.Name = u"ODI Counter Space {0}".format(rec["unit"])
    except Exception:
        pass
    ent = Entity(_record_schema(True))
    ent.Set[System.String]("Data", json.dumps(rec))
    ds.SetEntity(ent)
    return ds


def spaces(doc, adopt=False):
    """The counter spaces placed in the model that can be opened again: [{"uid", "name", "rec", "ids", "now"}].
    ids: every element of the unit; now: {element id: (x, y, z) or None} of the pieces the record names. adopt: also
    those placed before records were kept, their design read back from their pieces (record.guess); nothing is
    written. Reads only."""
    recs = dict((d.get("unit"), d) for _e, d in _records(doc))
    out = []
    for u in OU.read(doc):
        d = recs.get(u.uid)
        if d is None:
            if not adopt:
                continue
            try:
                d = adopted(doc, u)
            except Exception:
                d = None
            if d is None:
                continue
        now = {}
        for v in REC.ids(d).values():
            e = doc.GetElement(eid(v))
            now[v] = where(e) if e is not None else None
        out.append({"uid": u.uid, "name": u.name, "rec": d, "ids": [eid_val(i) for i in u.ids()], "now": now,
                    "adopted": bool(d.get("adopted"))})
    return out


def space_of(doc, ids, adopt=False):
    """The placed counter space any of these elements belongs to (as spaces() gives it), or None."""
    want = set(eid_val(i) for i in ids)
    for s in spaces(doc, adopt):
        if want & set(s["ids"]):
            return s
    return None


def _key(e):
    from odishared import params as P
    src = e.LookupParameter(P.ITEM_SOURCE)
    if src is None or (src.AsString() or u"") != C.SOURCE:
        return None
    k = e.LookupParameter(P.ITEM_KEY)
    return (k.AsString() or None) if k is not None else None


def adopted(doc, unit):
    """The record of a counter space placed before records were kept, read back from its pieces (not stored), or
    None when the unit is not a counter space."""
    from Autodesk.Revit.DB import Ceiling, FamilyInstance
    pieces, clg, walls = [], [], 0
    for i in unit.ids():
        e = doc.GetElement(i)
        if isinstance(e, Ceiling):
            clg.append(e)
            continue
        if isinstance(e, Wall):
            walls += 1
            continue
        if not isinstance(e, FamilyInstance):
            continue
        fam = e.Symbol.Family.Name
        if fam.startswith(u"ODI - Clearance"):
            continue
        k = _key(e) or REC.key_of_family(fam)              # placed before the cameras could carry their key
        p = getattr(e.Location, "Point", None)
        if k and p is not None:
            pieces.append((k, e.Symbol.Family.Name, p, e))
    back = [q for q in pieces if q[0].startswith("back") and q[0] != "back_panel"]
    if not back:
        return None
    ups = []                                           # the directions the back bars face: a straight run one, an L two
    for q in back:
        b = q[3].GetTransform().BasisY.Negate()
        v = XYZ(b.X, b.Y, 0.0).Normalize()
        if not any(v.IsAlmostEqualTo(w, 0.05) for w in ups):
            ups.append(v)
    clg_h = None
    if clg:
        hp = clg[0].get_Parameter(BuiltInParameter.CEILING_HEIGHTABOVELEVEL_PARAM)
        clg_h = hp.AsDouble() / IN if hp is not None else None
    shapes = ["island"] if any(q[0] == "back_panel" for q in pieces) else (
        list(C.L_SHAPES) if len(ups) > 1 else ["straight"])
    best = None
    for V in ups:
        X = XYZ(V.Y, -V.X, 0.0).Negate()                # X = -U, U = V x Z
        mine = [q for q in back if (q[3].GetTransform().BasisY.Negate()).IsAlmostEqualTo(V, 0.05)]
        ref = min(mine, key=lambda q: q[2].X * X.X + q[2].Y * X.Y)[2]
        model = [(k, n, ((p - ref).X * X.X + (p - ref).Y * X.Y) / IN, ((p - ref).X * V.X + (p - ref).Y * V.Y) / IN)
                 for k, n, p, _e in pieces]
        for shape in shapes:
            cfg, ws, cost, match = REC.guess(model, shape, bool(clg), clg_h)
            if ws is not None and (best is None or cost < best[0]):
                best = (cost, cfg, ws, match, V, X, ref)
    if best is None:
        return None
    cost, cfg, ws, match, V, X, ref = best
    if walls:
        cfg.backing = "new"                            # the walls behind were drawn with it
    a = REC.anchor(REC.expected(ws))
    p0 = XYZ(ref.X, ref.Y, 0.0) - X * (a[0] * IN) - V * (a[1] * IN)
    sp = ws[0].sp
    origin = p0 + X * (sp.L * IN)
    U = X.Negate()
    level = back[0][3].LevelId
    items = {}
    for t, i in match.items():
        e = pieces[i][3]
        items[t] = (eid_val(e.Id), where(e))
    zones = CL.zones(doc, C.SOURCE) if hasattr(CL, "zones") else []
    opts = _Opts()
    opts.circuits = True
    opts.clearances = bool(zones)
    opts.panel = 0
    rec = REC.pack(cfg, opts, (origin.X, origin.Y, 0.0), (U.X, U.Y, 0.0), (V.X, V.Y, 0.0), eid_val(level), sp.L,
                   unit.uid, items)
    rec["adopted"] = {"matched": len(match), "placed": len(pieces), "design": len(REC.expected(ws))}
    return rec


def update(doc, old, wings, opts, fams):
    """The placed counter space `old` (one of spaces()) is taken out and the wings built in its place: on the same
    line and level, with the same unit ID and name, as one undo step. Returns build()'s result dict."""
    from odishared import mepkit as MK
    from odishared import unitremove as UX
    rec = old["rec"]
    level = doc.GetElement(eid(rec["level"]))
    if level is None:
        raise ValueError(u"the level the counter space was placed on is no longer in the model")
    sp = wings[0].sp if hasattr(wings[0], "sp") else wings[0]
    o = REC.origin_for(rec, sp.L)
    tg = TransactionGroup(doc, "Update ODI Counter Space")
    tg.Start()
    t = None
    try:
        t = Transaction(doc, "Counter space: take out what was placed")
        t.Start()
        MK.quiet(t)
        every = OU.read(doc)
        mine = [u for u in every if u.uid == old["uid"]]
        if mine:
            UX.remove(doc, mine, clean=False, every=every)
        t.Commit()
        res = build(doc, wings, XYZ(*o), XYZ(*rec["U"]), XYZ(*rec["V"]), level, opts, fams, uid=old["uid"],
                    name=old["name"])
        tg.Assimilate()
    except Exception:
        if t is not None and t.HasStarted() and not t.HasEnded():
            t.RollBack()
        if tg.HasStarted() and not tg.HasEnded():
            tg.RollBack()
        raise
    return res


def build(doc, sp, origin, U, V, level, opts, fams, uid=None, name=None):
    """Place the space: a Space, or the [Wing] of layout.plan_all, as one unit. origin, U, V: odishared.placing's
    frame of the main wing's wall line, its sp.L long. Returns a result dict."""
    from counterspace import rules as R
    wings = sp if isinstance(sp, (list, tuple)) else [sp]
    frames = wing_frames(wings, origin, U, V, level)
    sp, fr = frames[0]
    cfg = sp.cfg
    notes = []
    res = {"notes": notes, "placed": 0, "missing": [], "unit": None, "zones": 0, "ids": {}, "circuits": None}   # ids: {key: [ElementId]}
    kit = CL.get_kit(doc, notes) if opts.clearances else None
    try:
        OP.ensure_item_params(doc, doc.Application)
        OP.bind_params(doc, doc.Application, OP.ITEM_PARAMS,            # the cameras' category too: its pieces
                       OP.item_categories(doc, ["OST_SecurityDevices"]))  # are known by their key
        OP.ensure_unit_params(doc, doc.Application)
    except Exception as ex:
        notes.append(u"ODI Item and Unit parameters not bound: {0}".format(ex))
    uid = uid or (UNIT + uuid.uuid4().hex[:6].upper())
    res["unit"] = uid
    t = None
    tg = TransactionGroup(doc, "ODI Counter Space")
    tg.Start()
    try:
        made = []
        if cfg.backing == "new" and cfg.shape != "island":
            t = Transaction(doc, "Counter space wall")
            t.Start()
            for s_, f_ in frames:
                made += _wall(doc, s_, f_, opts, notes)
            t.Commit()

        if cfg.ceiling:
            t = Transaction(doc, "Counter space ceiling")
            t.Start()
            for s_, f_ in frames:
                if s_.ceiling_box is not None:
                    made += _ceiling(doc, s_, f_, notes)
            t.Commit()

        t = Transaction(doc, "Counter space casework and equipment")
        t.Start()
        by_part = {}
        cnt = REC.Counter()
        for k_, (s_, f_) in enumerate(frames):
            made += _place_all(doc, s_, f_, fams, res, by_part, k_, cnt)
        t.Commit()

        if getattr(opts, "circuits", False) and any(s_.of("recept") or s_.lights for s_, _f in frames):
            t = Transaction(doc, "Counter space circuits")
            t.Start()
            try:
                res["circuits"] = build_circuits(doc, R.circuits_all(wings) if len(wings) > 1 else R.circuits(sp),
                                                 by_part, getattr(opts, "panel_id", None), notes)
                t.Commit()
            except Exception as ex:
                if t.HasStarted() and not t.HasEnded():
                    t.RollBack()
                notes.append(u"Circuits not made: {0}".format(str(ex).split(u"\n")[0][:120]))

        t = Transaction(doc, "Counter space unit")
        t.Start()
        name = name or OU.default_name(uid)
        zones = []
        if kit is not None:
            zl = []
            for s_, f_ in frames:
                zl += zone_list(s_, f_)
            res["zones"] = CL.place_all(doc, kit, level, zl, notes, zones)
        bad = 0
        for e in made + zones:
            try:
                if e is not None and e.IsValidObject:
                    OU.mark(e, uid, name)
            except Exception:
                bad += 1
        if bad:
            notes.append(u"{0} element(s) could not be marked as part of the counter space.".format(bad))
        items = {}
        for t_, inst in (res.get("items") or {}).items():
            try:
                if inst.IsValidObject:
                    p = where(inst)
                    if p is not None:
                        items[t_] = (eid_val(inst.Id), p)
            except Exception:
                pass
        store_record(doc, REC.pack(cfg, opts_of(opts), (origin.X, origin.Y, origin.Z), (U.X, U.Y, U.Z),
                                   (V.X, V.Y, V.Z), eid_val(level.Id), sp.L, uid, items))
        res["items"] = dict((k, v[0]) for k, v in items.items())
        t.Commit()
        tg.Assimilate()
    except Exception:
        if t is not None and t.HasStarted() and not t.HasEnded():
            t.RollBack()
        if tg.HasStarted() and not tg.HasEnded():
            tg.RollBack()
        raise
    if sp.of("dt_window"):
        notes.append(u"The drive-through window is a marker: cut the wall and place the window unit yourself.")
    if any(b.kind == "back_sink" for s_, _f in frames for b in s_.bases):
        notes.append(u"The hand sink's water, waste and vent are not drawn.")
    return res
