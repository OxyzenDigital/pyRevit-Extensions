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

Not made: circuits, data, the hand sink's pipes, the opening for a drive-through window.
"""

import math
import uuid

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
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
        w = Wall.Create(doc, Line.CreateBound(fr.pt(0.0, y), fr.pt(sp.L, y)), wt.Id, fr.level.Id,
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


# ---------------------------------------------------------------------------------------------------------------------
# Families
# ---------------------------------------------------------------------------------------------------------------------
def ensure_families(doc, app, resources_dir, sp, progress=None):
    """Every family the space places, generated when missing. Outside a transaction. ({name: Family}, [failures])."""
    from commkitchen import famgen as FG
    FG.BIC.setdefault("casework", BuiltInCategory.OST_Casework)
    specs = F.specs_for(sp)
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


def _place_all(doc, sp, fr, fams, res):
    cfg = sp.cfg
    notes = res["notes"]
    made = []

    def put(name, x, y, z, key, face="+y"):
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
        load = p.item if p.powered else (p.of.item if p.key == "recept" and p.of is not None else None)
        if load is not None:
            _set(inst, KFS.P_POLES, 1)
            _set(inst, KFS.P_VOLT, 120.0, UnitTypeId.Volts)
            _set(inst, KFS.P_VA, load.kw * 1000.0, UnitTypeId.VoltAmperes)
            _set(inst, KFS.P_BREAKER, u"20 A 1P")
    doc.Regenerate()
    return made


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
def build(doc, sp, origin, U, V, level, opts, fams):
    """Place the space. origin, U, V: odishared.placing's frame of the wall line, sp.L long. Returns a result dict."""
    cfg = sp.cfg
    notes = []
    res = {"notes": notes, "placed": 0, "missing": [], "unit": None, "zones": 0, "ids": {}}   # ids: {key: [ElementId]}
    fr = Frame(origin, U, V, level, sp.L)
    kit = CL.get_kit(doc, notes) if opts.clearances else None
    try:
        OP.ensure_item_params(doc, doc.Application)
        OP.ensure_unit_params(doc, doc.Application)
    except Exception as ex:
        notes.append(u"ODI Item and Unit parameters not bound: {0}".format(ex))
    uid = UNIT + uuid.uuid4().hex[:6].upper()
    res["unit"] = uid
    t = None
    tg = TransactionGroup(doc, "ODI Counter Space")
    tg.Start()
    try:
        made = []
        if cfg.backing == "new":
            t = Transaction(doc, "Counter space wall")
            t.Start()
            made += _wall(doc, sp, fr, opts, notes)
            t.Commit()

        t = Transaction(doc, "Counter space casework and equipment")
        t.Start()
        made += _place_all(doc, sp, fr, fams, res)
        t.Commit()

        t = Transaction(doc, "Counter space unit")
        t.Start()
        name = OU.default_name(uid)
        zones = []
        if kit is not None:
            res["zones"] = CL.place_all(doc, kit, level, zone_list(sp, fr), notes, zones)
        bad = 0
        for e in made + zones:
            try:
                if e is not None and e.IsValidObject:
                    OU.mark(e, uid, name)
            except Exception:
                bad += 1
        if bad:
            notes.append(u"{0} element(s) could not be marked as part of the counter space.".format(bad))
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
    if any(b.kind == "back_sink" for b in sp.bases):
        notes.append(u"The hand sink's water, waste and vent are not drawn.")
    return res
