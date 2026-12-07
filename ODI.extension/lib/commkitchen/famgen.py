# -*- coding: utf-8 -*-
"""Generate the basic ODI commercial kitchen families from the Generic Model template.

Every family is built in memory from a small spec (boxes, cylinders, one parametric box for the hood),
saved to the Kitchens pulldown's _Resources folder, and loaded into the project. The next run (or another
project) loads the saved .rfa instead of rebuilding. A family of the same name whose Manufacturer is not
'ODI Generic' is yours and is used as-is - drop your manufacturer families in _Resources under the ODI
name (or rename them in the project) to have the tool place them.

Same generator as the ADA Restroom families (copied here so the two tools evolve independently).

Conventions (all families):
    against a wall: wall face on y = 0, the item projects toward -Y, centred on x = 0
    in the floor / on the ceiling: centred on the origin
    heights are modelled above the placement level (ceiling items: below their own origin)
Revit 2022+ (ForgeTypeId API). Runs only outside a transaction on the project.
"""

import math
import os

from Autodesk.Revit.DB import (
    Arc,
    BuiltInCategory,
    BuiltInParameter,
    Category,
    Color,
    CurveArray,
    CurveArrArray,
    Family,
    FilteredElementCollector,
    GroupTypeId,
    IFamilyLoadOptions,
    Level,
    Line,
    Material,
    Options,
    PlanarFace,
    Plane,
    ReferenceArray,
    ReferencePlane,
    SaveAsOptions,
    SketchPlane,
    Solid,
    SpecTypeId,
    Transaction,
    TransactionStatus,
    ViewPlan,
    UnitTypeId,
    UnitUtils,
    ViewType,
    XYZ,
)


IN = 1.0 / 12.0

BIC = {
    "plumbing": BuiltInCategory.OST_PlumbingFixtures,
    "specialty": BuiltInCategory.OST_SpecialityEquipment,
    "generic": BuiltInCategory.OST_GenericModel,
    "mech": BuiltInCategory.OST_MechanicalEquipment,
    "airterm": BuiltInCategory.OST_DuctTerminal,
    "firealarm": BuiltInCategory.OST_FireAlarmDevices,
    "light": BuiltInCategory.OST_LightingFixtures,
    "elec": BuiltInCategory.OST_ElectricalFixtures,
    "pipeacc": BuiltInCategory.OST_PipeAccessory,
}

from commkitchen.famspecs import (  # noqa: F401  (re-exported)
    DUCT_SYSTEMS, FAMILY_VERSION, GENERATED_MAKER, MATS, P_POLES, P_VA, P_VOLT, POWER, VERSION_PARAM, build_specs,
)


# ---- spec builders: see build_specs() at the end ----

def find_template(app):
    root = app.FamilyTemplatePath
    wanted = ("generic model.rft", "metric generic model.rft")
    found = {}
    if root and os.path.isdir(root):
        for r, _d, files in os.walk(root):
            for n in files:
                low = n.lower()
                if low in wanted and low not in found:
                    found[low] = os.path.join(r, n)
    for w in wanted:
        if w in found:
            return found[w]
    return None


def _plan_view(fdoc):
    views = [v for v in FilteredElementCollector(fdoc).OfClass(ViewPlan) if not v.IsTemplate]
    for v in views:
        if v.ViewType == ViewType.FloorPlan:
            return v
    return views[0] if views else None


def _rect_loop(x0, y0, x1, y1, z=0.0):
    pts = [XYZ(x0, y0, z), XYZ(x1, y0, z), XYZ(x1, y1, z), XYZ(x0, y1, z)]
    arr = CurveArray()
    for i in range(4):
        arr.Append(Line.CreateBound(pts[i], pts[(i + 1) % 4]))
    return arr


def _circle_loop(center, r, xdir, ydir):
    arr = CurveArray()
    arr.Append(Arc.Create(center, r, 0.0, math.pi, xdir, ydir))
    arr.Append(Arc.Create(center, r, math.pi, 2.0 * math.pi, xdir, ydir))
    return arr


def _profile(loop):
    prof = CurveArrArray()
    prof.Append(loop)
    return prof


def _material(fdoc, key):
    name, rgb, transp = MATS[key]
    for m in FilteredElementCollector(fdoc).OfClass(Material):
        if m.Name == name:
            return m
    m = fdoc.GetElement(Material.Create(fdoc, name))
    m.Color = Color(rgb[0], rgb[1], rgb[2])
    if transp:
        m.Transparency = transp
    return m


def _add_param(fm, name, kind, instance):
    spec = {
        "length": SpecTypeId.Length,
        "number": SpecTypeId.Number,
        "text": SpecTypeId.String.Text,
        "yesno": SpecTypeId.Boolean.YesNo,
        "volt": SpecTypeId.ElectricalPotential,
        "poles": SpecTypeId.Int.NumberOfPoles,
        "va": SpecTypeId.ApparentPower,
    }[kind]
    group = GroupTypeId.Geometry if kind == "length" else (
        GroupTypeId.Visibility if kind == "yesno" else
        GroupTypeId.Electrical if kind in ("volt", "poles", "va") else GroupTypeId.Data)
    return fm.AddParameter(name, group, spec, instance)


def _set_param_value(fm, p, kind, value):
    if kind == "length":
        fm.Set(p, float(value) * IN)
    elif kind == "number":
        fm.Set(p, float(value))
    elif kind in ("yesno", "poles"):
        fm.Set(p, int(value))
    elif kind in ("volt", "va"):
        fm.Set(p, UnitUtils.ConvertToInternalUnits(
            float(value), UnitTypeId.Volts if kind == "volt" else UnitTypeId.VoltAmperes))
    else:
        fm.Set(p, value if value is not None else "")


def _set_extrusion_range(ext, z0, z1):
    pe = ext.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM)
    ps = ext.get_Parameter(BuiltInParameter.EXTRUSION_START_PARAM)
    pe.Set(max(z1, pe.AsDouble(), z0 + 1e-3) + 1.0)
    ps.Set(z0)
    pe.Set(z1)


CONN_ERRORS = []                 # (family, system, prim, why) of connectors not made: shown by the build


def _face_ref(fdoc, elem, normal):
    opt = Options()
    opt.ComputeReferences = True
    want = XYZ(normal[0], normal[1], normal[2])
    for g in elem.get_Geometry(opt):
        if isinstance(g, Solid) and g.Volume > 1e-9:
            for f in g.Faces:
                if isinstance(f, PlanarFace) and f.FaceNormal.IsAlmostEqualTo(want):
                    return f.Reference
    return None


def _new_plane(fdoc, view, name, axis, offset, span=6.0):
    if axis == "x":
        a, b = XYZ(offset, -span, 0.0), XYZ(offset, span, 0.0)
    else:
        a, b = XYZ(-span, offset, 0.0), XYZ(span, offset, 0.0)
    rp = fdoc.FamilyCreate.NewReferencePlane(a, b, XYZ.BasisZ, view)
    rp.Name = name
    return rp


def _center_plane(fdoc, axis):
    for rp in FilteredElementCollector(fdoc).OfClass(ReferencePlane):
        n = rp.Normal
        p = rp.BubbleEnd
        if axis == "x" and abs(abs(n.X) - 1.0) < 1e-6 and abs(p.X) < 1e-6:
            return rp
        if axis == "y" and abs(abs(n.Y) - 1.0) < 1e-6 and abs(p.Y) < 1e-6:
            return rp
    return None


def _dim(fdoc, view, planes, axis, at, label=None, equal=False):
    refs = ReferenceArray()
    for p in planes:
        refs.Append(p.GetReference())
    if axis == "x":
        line = Line.CreateBound(XYZ(-10.0, at, 0.0), XYZ(10.0, at, 0.0))
    else:
        line = Line.CreateBound(XYZ(at, -10.0, 0.0), XYZ(at, 10.0, 0.0))
    d = fdoc.FamilyCreate.NewDimension(view, line, refs)
    if label is not None:
        d.FamilyLabel = label
    if equal:
        d.AreSegmentsEqual = True
    return d


def _vertical_faces(elem, view):
    opt = Options()
    opt.ComputeReferences = True
    opt.View = view
    out = []
    for g in elem.get_Geometry(opt):
        if isinstance(g, Solid) and g.Volume > 1e-9:
            for f in g.Faces:
                if isinstance(f, PlanarFace) and abs(f.FaceNormal.Z) < 1e-6:
                    out.append(f)
    return out


def _face_key(f):
    n, o = f.FaceNormal, f.Origin
    if abs(abs(n.X) - 1.0) < 1e-6:
        return "x", round(o.X, 6)
    if abs(abs(n.Y) - 1.0) < 1e-6:
        return "y", round(o.Y, 6)
    return None


def _lock_faces(fdoc, view, elem, planes_by_axis):
    keys = [k for k in (_face_key(f) for f in _vertical_faces(elem, view)) if k]
    for key in keys:
        axis, pos = key
        plane = None
        for rp, rp_pos in planes_by_axis[axis]:
            if abs(rp_pos - pos) < 1e-6:
                plane = rp
        if plane is None:
            continue
        face = None
        for f in _vertical_faces(elem, view):
            if _face_key(f) == key:
                face = f
        if face is None:
            continue
        al = fdoc.FamilyCreate.NewAlignment(view, plane.GetReference(), face.Reference)
        al.IsLocked = True
        fdoc.Regenerate()


def _build_param_box(fdoc, fm, P, sp, prim, subcat):
    """Parametric box (see 'pbox' above): locked faces, labelled dims, extrusion ends on parameters."""
    _k, mode, w, d, z0, z1, mat, w_name, d_name, start_name, end_name = prim
    view = _plan_view(fdoc)
    W, D = w * IN, d * IN
    cx = _center_plane(fdoc, "x")
    cy = _center_plane(fdoc, "y")
    left = _new_plane(fdoc, view, "Left", "x", -W / 2.0)
    right = _new_plane(fdoc, view, "Right", "x", W / 2.0)
    if mode == "wall":
        front = _new_plane(fdoc, view, "Front", "y", -D)
        y0, y1 = -D, 0.0
        yplanes = [(front, -D), (cy, 0.0)]
    else:
        front = _new_plane(fdoc, view, "Front", "y", -D / 2.0)
        back = _new_plane(fdoc, view, "Back", "y", D / 2.0)
        y0, y1 = -D / 2.0, D / 2.0
        yplanes = [(front, y0), (back, y1)]
    fdoc.Regenerate()
    _dim(fdoc, view, [left, right], "x", 2.0, label=P[w_name])
    _dim(fdoc, view, [left, cx, right], "x", 2.5, equal=True)
    if mode == "wall":
        _dim(fdoc, view, [front, cy], "y", 3.0, label=P[d_name])
    else:
        _dim(fdoc, view, [front, back], "y", 3.0, label=P[d_name])
        _dim(fdoc, view, [front, cy, back], "y", 3.5, equal=True)
    fdoc.Regenerate()
    ext = fdoc.FamilyCreate.NewExtrusion(True, _profile(_rect_loop(-W / 2.0, y0, W / 2.0, y1)), sp, (z1 - z0) * IN)
    _set_extrusion_range(ext, z0 * IN, z1 * IN)
    fdoc.Regenerate()
    _lock_faces(fdoc, view, ext, {"x": [(left, -W / 2.0), (right, W / 2.0)], "y": yplanes})
    if end_name:
        fm.AssociateElementParameterToFamilyParameter(ext.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM),
                                                      P[end_name])
    if start_name:
        fm.AssociateElementParameterToFamilyParameter(ext.get_Parameter(BuiltInParameter.EXTRUSION_START_PARAM),
                                                      P[start_name])
    ext.get_Parameter(BuiltInParameter.MATERIAL_ID_PARAM).Set(_material(fdoc, mat).Id)
    if subcat is not None:
        ext.Subcategory = subcat
    return ext


def _tie_power(fdoc, fm, P, ce):
    """The power connector takes its volts, poles and load from the family's instance parameters, so one receptacle
    family serves a 120 V and a 208 V circuit."""
    for bip, name in ((BuiltInParameter.RBS_ELEC_NUMBER_OF_POLES, P_POLES), (BuiltInParameter.RBS_ELEC_VOLTAGE, P_VOLT),
                      (BuiltInParameter.RBS_ELEC_APPARENT_LOAD, P_VA)):
        p = ce.get_Parameter(bip)
        if p is None or P.get(name) is None:
            CONN_ERRORS.append((str(fdoc.Title), "Power", 0, "no " + name))
            continue
        try:
            fm.AssociateElementParameterToFamilyParameter(p, P[name])
        except Exception as ex:
            CONN_ERRORS.append((str(fdoc.Title), "Power", 0, "{0}: {1}".format(name, ex)))


def build_family_document(app, spec, template_path=None):
    """Create the family document for `spec` (unsaved). Caller saves/loads/closes it."""
    from Autodesk.Revit.DB.Plumbing import PipeSystemType
    from Autodesk.Revit.DB.Mechanical import DuctSystemType
    from Autodesk.Revit.DB import ConnectorElement, ConnectorProfileType
    from Autodesk.Revit.DB.Electrical import ElectricalSystemType

    template_path = template_path or find_template(app)
    if not template_path:
        raise Exception("Generic Model family template not found under {0}".format(app.FamilyTemplatePath))
    fdoc = app.NewFamilyDocument(template_path)
    t = Transaction(fdoc, "Build " + spec.name)
    try:
        t.Start()
        fam = fdoc.OwnerFamily
        try:
            fam.FamilyCategory = Category.GetCategory(fdoc, BIC[spec.cat])
        except Exception:
            fam.FamilyCategory = Category.GetCategory(fdoc, BIC["specialty"])
        fdoc.Regenerate()

        subcat = None
        if spec.subcat:
            cats = fdoc.Settings.Categories
            parent = fam.FamilyCategory
            for sc in parent.SubCategories:
                if sc.Name == spec.subcat:
                    subcat = sc
            if subcat is None:
                subcat = cats.NewSubcategory(parent, spec.subcat)
                try:
                    subcat.LineColor = Color(40, 110, 200)
                except Exception:
                    pass

        fm = fdoc.FamilyManager
        if fm.CurrentType is None:
            fm.NewType(spec.name.replace("ODI - ", ""))
        P = {}
        for (name, kind, inst, _val, _f) in spec.params:
            P[name] = _add_param(fm, name, kind, inst)
        for (name, kind, inst, val, formula) in spec.params:
            if formula:
                continue
            _set_param_value(fm, P[name], kind, val)
        for (name, kind, inst, val, formula) in spec.params:
            if formula:
                fm.SetFormula(P[name], formula)
        for bip, val in ((BuiltInParameter.ALL_MODEL_DESCRIPTION, spec.desc),
                         (BuiltInParameter.ALL_MODEL_MANUFACTURER, GENERATED_MAKER)):
            try:
                p = fm.get_Parameter(bip)
                if p is not None:
                    fm.Set(p, val)
            except Exception:
                pass


        level = FilteredElementCollector(fdoc).OfClass(Level).FirstElement()
        sp_level = SketchPlane.Create(fdoc, level.GetPlaneReference())
        sp_x = SketchPlane.Create(fdoc, Plane.CreateByNormalAndOrigin(XYZ.BasisX, XYZ.Zero))

        made = []
        for prim in spec.prims:
            kind = prim[0]
            if kind == "pbox":
                made.append(_build_param_box(fdoc, fm, P, sp_level, prim, subcat))
                fdoc.Regenerate()
                continue
            if kind == "box":
                _k, x0, x1, y0, y1, z0, z1, mat, vis = prim
                ext = fdoc.FamilyCreate.NewExtrusion(True, _profile(_rect_loop(x0 * IN, y0 * IN, x1 * IN, y1 * IN)),
                                                     sp_level, (z1 - z0) * IN)
                _set_extrusion_range(ext, z0 * IN, z1 * IN)
            elif kind == "cylz":
                _k, cx, cy, r, z0, z1, mat, vis = prim
                ext = fdoc.FamilyCreate.NewExtrusion(True, _profile(_circle_loop(XYZ(cx * IN, cy * IN, 0.0), r * IN,
                                                                                 XYZ.BasisX, XYZ.BasisY)),
                                                     sp_level, (z1 - z0) * IN)
                _set_extrusion_range(ext, z0 * IN, z1 * IN)
            else:
                _k, prof, start_p, end_p, mat = prim
                vis = None
                if prof[0] == "circle":
                    _c, cy, cz, r = prof
                    loop = _circle_loop(XYZ(0.0, cy * IN, cz * IN), r * IN, XYZ.BasisY, XYZ.BasisZ)
                else:
                    _c, y0, y1, z0, z1 = prof
                    pts = [XYZ(0.0, y0 * IN, z0 * IN), XYZ(0.0, y1 * IN, z0 * IN),
                           XYZ(0.0, y1 * IN, z1 * IN), XYZ(0.0, y0 * IN, z1 * IN)]
                    loop = CurveArray()
                    for i in range(4):
                        loop.Append(Line.CreateBound(pts[i], pts[(i + 1) % 4]))
                ext = fdoc.FamilyCreate.NewExtrusion(True, _profile(loop), sp_x, 1.0)
                fdoc.Regenerate()
                fm.AssociateElementParameterToFamilyParameter(ext.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM), P[end_p])
                fm.AssociateElementParameterToFamilyParameter(ext.get_Parameter(BuiltInParameter.EXTRUSION_START_PARAM), P[start_p])
            ext.get_Parameter(BuiltInParameter.MATERIAL_ID_PARAM).Set(_material(fdoc, mat).Id)
            if vis:
                fm.AssociateElementParameterToFamilyParameter(ext.get_Parameter(BuiltInParameter.IS_VISIBLE_PARAM), P[vis])
            if subcat is not None:
                ext.Subcategory = subcat
            made.append(ext)
        fdoc.Regenerate()

        for (system, dia, idx, normal) in spec.connectors:
            if dia is None and system != POWER:
                continue
            try:
                ref = _face_ref(fdoc, made[idx], normal)
                if ref is None:
                    CONN_ERRORS.append((spec.name, system, idx, "no face"))
                    continue
                if system == POWER:
                    # balanced power: the plain PowerCircuit type has no volts, poles or load to tie
                    ce = ConnectorElement.CreateElectricalConnector(fdoc, ElectricalSystemType.PowerBalanced, ref)
                    fdoc.Regenerate()
                    _tie_power(fdoc, fm, P, ce)
                    continue
                if system in DUCT_SYSTEMS:
                    ce = ConnectorElement.CreateDuctConnector(fdoc, getattr(DuctSystemType, system),
                                                              ConnectorProfileType.Round, ref)
                else:
                    ce = ConnectorElement.CreatePipeConnector(fdoc, getattr(PipeSystemType, system), ref)
                p = ce.get_Parameter(BuiltInParameter.CONNECTOR_RADIUS)
                if p is not None and not p.IsReadOnly:
                    p.Set(dia * IN / 2.0)
                else:
                    p = ce.get_Parameter(BuiltInParameter.CONNECTOR_DIAMETER)
                    if p is not None and not p.IsReadOnly:
                        p.Set(dia * IN)
            except Exception as ex:
                CONN_ERRORS.append((spec.name, system, idx, str(ex)))
        t.Commit()
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        fdoc.Close(False)
        raise
    return fdoc


# ---------------------------------------------------------------------------
# Load / ensure
# ---------------------------------------------------------------------------
class _OverwriteLoadOptions(IFamilyLoadOptions):
    def OnFamilyFound(self, familyInUse, overwriteParameterValues):
        overwriteParameterValues.Value = True
        return True

    def OnSharedFamilyFound(self, sharedFamily, familyInUse, source, overwriteParameterValues):
        overwriteParameterValues.Value = True
        return True


def find_family(doc, name):
    for f in FilteredElementCollector(doc).OfClass(Family):
        if f.Name == name:
            return f
    return None


def first_symbol(doc, family):
    if family is None:
        return None
    for sid in family.GetFamilySymbolIds():
        return doc.GetElement(sid)
    return None


def family_version(doc, family):
    sym = first_symbol(doc, family)
    p = sym.LookupParameter(VERSION_PARAM) if sym is not None else None
    return p.AsString() if p is not None else None


def is_generated(doc, family):
    """True for families this tool made (Manufacturer 'ODI Generic'). Anything else with the same
    name - a manufacturer family, or an ODI family whose Manufacturer you changed - is yours and is
    used as-is, never rebuilt or overwritten."""
    sym = first_symbol(doc, family)
    if sym is None:
        return False
    p = sym.get_Parameter(BuiltInParameter.ALL_MODEL_MANUFACTURER)
    return p is not None and (p.AsString() or "") == GENERATED_MAKER


def _status(doc, family):
    """'current' | 'stale' (older ODI-generated) | 'user'."""
    if not is_generated(doc, family):
        return "user"
    return "current" if family_version(doc, family) == FAMILY_VERSION else "stale"


def _remove_backups(folder, name):
    """Delete Revit's 'name.0001.rfa' backup copies left by overwriting a generated family."""
    import re
    pat = re.compile(re.escape(name) + r"\.\d{4}\.rfa$", re.I)
    try:
        for n in os.listdir(folder):
            if pat.match(n):
                try:
                    os.remove(os.path.join(folder, n))
                except Exception:
                    pass
    except Exception:
        pass


def _load_rfa(doc, rfa):
    t = Transaction(doc, "Load " + os.path.basename(rfa))
    t.Start()
    try:
        doc.LoadFamily(rfa, _OverwriteLoadOptions())
        t.Commit()
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()



def ensure_family(doc, app, resources_dir, spec, template_path=None):
    """Make sure the family named spec.name is in doc, doing as little as possible:

      1. already in the project      -> used as-is (no reload), unless it is an older ODI-generated version
      2. .rfa in _Resources          -> loaded once; a file you put there yourself is never overwritten
      3. otherwise                   -> generated, saved to _Resources, loaded
    Families you own (Manufacturer is not 'ODI Generic') are always used as-is. Returns (family, how).
    """
    fam = find_family(doc, spec.name)
    if fam is not None:
        st = _status(doc, fam)
        if st == "current":
            return fam, "loaded"
        if st == "user":
            return fam, "yours (project)"
    stale = fam is not None
    rfa = os.path.join(resources_dir, spec.name + ".rfa") if resources_dir else None
    if rfa and os.path.isfile(rfa):
        _load_rfa(doc, rfa)
        fam = find_family(doc, spec.name)
        if fam is not None:
            st = _status(doc, fam)
            if st == "user":
                return fam, "yours (_Resources)"
            if st == "current":
                return fam, ("updated from _Resources" if stale else "from _Resources")

    fdoc = build_family_document(app, spec, template_path)
    upd = u" (replaced older version)" if (stale or fam is not None) else u""
    how = "built" + upd
    try:
        if rfa:
            try:
                if not os.path.isdir(resources_dir):
                    os.makedirs(resources_dir)
                opts = SaveAsOptions()
                opts.OverwriteExistingFile = True
                fdoc.SaveAs(rfa, opts)
                _remove_backups(resources_dir, spec.name)
                how = "built + saved to _Resources" + upd
            except Exception:
                how = "built (not saved)" + upd
        if os.path.splitext(fdoc.Title)[0] != spec.name:
            # Unsaved documents load as "FamilyNN" and would not replace an older loaded version:
            # save a temp copy under the real name first.
            try:
                import tempfile
                opts = SaveAsOptions()
                opts.OverwriteExistingFile = True
                fdoc.SaveAs(os.path.join(tempfile.gettempdir(), spec.name + ".rfa"), opts)
            except Exception:
                pass
        title = os.path.splitext(fdoc.Title)[0]
        fdoc.LoadFamily(doc, _OverwriteLoadOptions())
    finally:
        fdoc.Close(False)
    fam = find_family(doc, spec.name)
    if fam is None:
        fam = find_family(doc, title)
        if fam is not None:
            t = Transaction(doc, "Name " + spec.name)
            t.Start()
            fam.Name = spec.name
            t.Commit()
    if fam is None:
        raise Exception("{0} did not load".format(spec.name))
    return fam, how




def ensure_families(doc, app, resources_dir, names, progress=None):
    """Ensure every named family exists. Returns ({name: Family}, {name: how or error})."""
    specs = build_specs()
    tpl = find_template(app)
    fams, notes = {}, {}
    for i, n in enumerate(names):
        if progress:
            progress(i, len(names), n)
        sp = specs.get(n)
        if sp is None:
            continue
        try:
            fams[n], notes[n] = ensure_family(doc, app, resources_dir, sp, tpl)
        except Exception as ex:
            notes[n] = "failed: {0}".format(ex)
    return fams, notes
