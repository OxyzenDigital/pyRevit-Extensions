# -*- coding: utf-8 -*-
"""Parametric stationary shelving family modelled on Cambro Camshelving Premium.

Builds a Specialty Equipment family from the Generic Model template:
four square posts and 4 or 5 shelf plates, driven by type parameters

    Length  (along the front: 24, 30, 36, 42, 48, 54, 60, 72")
    Depth   (front to back: 18, 21, 24")   <- Cambro calls this "Width"
    Height  (post height: 64, 72, 84")
    Shelf Count (4 or 5)

Origin: centre of the footprint at floor level; front face toward -Y.
Type names follow Cambro's starter-unit model numbers, e.g. CPU243072V4 =
24" deep x 30" long x 72" high, 4 vented shelves. Post and plate sizes are
approximations (Cambro publishes no section sizes); adjust the type values.
"""

import os

from Autodesk.Revit.DB import (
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
    ReferenceArray,
    ReferencePlane,
    SaveAsOptions,
    SketchPlane,
    Solid,
    SpecTypeId,
    Transaction,
    TransactionStatus,
    ViewPlan,
    ViewType,
    XYZ,
)

FAMILY_NAME = "ODI - Camshelving Premium Stationary"
IN = 1.0 / 12.0

DEPTHS_IN = (18, 21, 24)
LENGTHS_IN = (24, 30, 36, 42, 48, 54, 60, 72)
HEIGHTS_IN = (64, 72, 84)
# Cambro shelf codes: V = all vented, VS = one solid top shelf
SHELF_CODES = (
    ("V4", 4, "4 Vented"),
    ("VS4", 4, "3 Vented + 1 Solid"),
    ("V5", 5, "5 Vented"),
    ("VS5", 5, "4 Vented + 1 Solid"),
)

DEFAULT_POST_IN = 1.5
DEFAULT_SHELF_THK_IN = 1.5
DEFAULT_BOTTOM_SHELF_IN = 8.0  # bottom of the lowest plate; keeps the floor cleanable

# Types written into the family; the cooler tool duplicates others on demand.
SEED_TYPES = (
    (24, 30, 72, "V4"),
    (24, 36, 72, "V4"),
    (24, 48, 72, "V4"),
    (18, 36, 72, "V4"),
    (24, 30, 84, "V5"),
)


def model_number(depth_in, length_in, height_in, code):
    return "CPU{0:02d}{1:02d}{2:02d}{3}".format(int(depth_in), int(length_in), int(height_in), code)


def shelf_count_for(code):
    for c, n, _label in SHELF_CODES:
        if c == code:
            return n
    return 4


def shelf_label_for(code):
    for c, _n, label in SHELF_CODES:
        if c == code:
            return label
    return code


_templates = {}          # template folder -> path: the folder tree is searched once


def find_template(app):
    root = app.FamilyTemplatePath
    if not _templates.get(root):
        _templates[root] = _search_template(root)
    return _templates[root]


def _search_template(root):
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


# -------------------------------------------------------------------------
# Family document helpers
# -------------------------------------------------------------------------

def _plan_view(fdoc):
    for v in FilteredElementCollector(fdoc).OfClass(ViewPlan):
        if not v.IsTemplate and v.ViewType == ViewType.FloorPlan:
            return v
    return None


def _center_plane(fdoc, axis):
    """Template centre plane: axis 'x' -> plane with normal X through x=0."""
    for rp in FilteredElementCollector(fdoc).OfClass(ReferencePlane):
        n = rp.Normal
        p = rp.BubbleEnd
        if axis == "x" and abs(abs(n.X) - 1.0) < 1e-6 and abs(p.X) < 1e-6:
            return rp
        if axis == "y" and abs(abs(n.Y) - 1.0) < 1e-6 and abs(p.Y) < 1e-6:
            return rp
    return None


def _new_plane(fdoc, view, name, axis, offset, span=6.0):
    if axis == "x":  # plane at x = offset (normal X)
        a, b = XYZ(offset, -span, 0.0), XYZ(offset, span, 0.0)
    else:            # plane at y = offset (normal Y)
        a, b = XYZ(-span, offset, 0.0), XYZ(span, offset, 0.0)
    rp = fdoc.FamilyCreate.NewReferencePlane(a, b, XYZ.BasisZ, view)
    rp.Name = name
    return rp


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


def _rect_profile(x0, y0, x1, y1):
    pts = [XYZ(x0, y0, 0.0), XYZ(x1, y0, 0.0), XYZ(x1, y1, 0.0), XYZ(x0, y1, 0.0)]
    arr = CurveArray()
    for i in range(4):
        arr.Append(Line.CreateBound(pts[i], pts[(i + 1) % 4]))
    prof = CurveArrArray()
    prof.Append(arr)
    return prof


def _vertical_faces(fdoc, elem, view):
    opt = Options()
    opt.ComputeReferences = True
    opt.View = view
    faces = []
    for g in elem.get_Geometry(opt):
        if isinstance(g, Solid) and g.Volume > 1e-9:
            for f in g.Faces:
                if isinstance(f, PlanarFace) and abs(f.FaceNormal.Z) < 1e-6:
                    faces.append(f)
    return faces


def _face_key(f):
    n = f.FaceNormal
    o = f.Origin
    if abs(abs(n.X) - 1.0) < 1e-6:
        return "x", round(o.X, 6), n.X > 0
    if abs(abs(n.Y) - 1.0) < 1e-6:
        return "y", round(o.Y, 6), n.Y > 0
    return None


def _lock_faces(fdoc, view, elem, planes_by_axis):
    """Align + lock each vertical face of elem to the reference plane it lies on.
    Geometry is re-read after every alignment: an alignment invalidates the
    face objects read before it."""
    keys = [k for k in (_face_key(f) for f in _vertical_faces(fdoc, elem, view)) if k]
    for key in keys:
        axis, pos, _pos_dir = key
        plane = None
        for rp, rp_pos in planes_by_axis[axis]:
            if abs(rp_pos - pos) < 1e-6:
                plane = rp
                break
        if plane is None:
            continue
        face = None
        for f in _vertical_faces(fdoc, elem, view):
            if _face_key(f) == key:
                face = f
                break
        if face is None:
            continue
        al = fdoc.FamilyCreate.NewAlignment(view, plane.GetReference(), face.Reference)
        al.IsLocked = True
        fdoc.Regenerate()


def _set_text(fm, bip, value):
    try:
        p = fm.get_Parameter(bip)
        if p is not None:
            fm.Set(p, value)
    except Exception:
        pass


def _apply_type_values(fm, P, depth_in, length_in, height_in, code):
    fm.Set(P["Length"], length_in * IN)
    fm.Set(P["Depth"], depth_in * IN)
    fm.Set(P["Height"], height_in * IN)
    fm.Set(P["Shelf Count"], shelf_count_for(code))
    _set_text(fm, BuiltInParameter.ALL_MODEL_MODEL, model_number(depth_in, length_in, height_in, code))
    _set_text(fm, BuiltInParameter.ALL_MODEL_MANUFACTURER, "Cambro")
    _set_text(fm, BuiltInParameter.ALL_MODEL_DESCRIPTION, "Camshelving Premium starter unit, {0}\" D x {1}\" L x {2}\" H, {3}".format(
        depth_in, length_in, height_in, shelf_label_for(code)))


def build_family_document(app, template_path=None):
    """Create the shelving family in memory. Returns the (unsaved) family document.

    The caller saves and/or loads it, then closes it with Close(False).
    """
    template_path = template_path or find_template(app)
    if not template_path:
        raise Exception("Generic Model family template not found under {0}".format(app.FamilyTemplatePath))

    fdoc = app.NewFamilyDocument(template_path)
    t = Transaction(fdoc, "Build Camshelving")
    try:
        t.Start()
        fam = fdoc.OwnerFamily
        try:
            fam.FamilyCategory = Category.GetCategory(fdoc, BuiltInCategory.OST_SpecialityEquipment)
        except Exception:
            pass
        try:
            fam.get_Parameter(BuiltInParameter.FAMILY_ALWAYS_VERTICAL).Set(1)
        except Exception:
            pass

        fm = fdoc.FamilyManager
        G = GroupTypeId
        P = {}
        for name in ("Length", "Depth", "Height"):
            P[name] = fm.AddParameter(name, G.Geometry, SpecTypeId.Length, False)
        P["Shelf Count"] = fm.AddParameter("Shelf Count", G.Geometry, SpecTypeId.Int.Integer, False)
        for name in ("Post Size", "Shelf Thickness", "Bottom Shelf Elevation", "Shelf Spacing"):
            P[name] = fm.AddParameter(name, G.Constraints, SpecTypeId.Length, False)
        for i in range(1, 6):
            P["Shelf %d Bottom" % i] = fm.AddParameter("Shelf %d Bottom" % i, G.Constraints, SpecTypeId.Length, False)
            P["Shelf %d Top" % i] = fm.AddParameter("Shelf %d Top" % i, G.Constraints, SpecTypeId.Length, False)
        P["Show Shelf 5"] = fm.AddParameter("Show Shelf 5", G.Visibility, SpecTypeId.Boolean.YesNo, False)
        P["Material"] = fm.AddParameter("Shelving Material", G.Materials, SpecTypeId.Reference.Material, False)

        d0, l0, h0, c0 = SEED_TYPES[0]
        fm.NewType(model_number(d0, l0, h0, c0))
        _apply_type_values(fm, P, d0, l0, h0, c0)
        fm.Set(P["Post Size"], DEFAULT_POST_IN * IN)
        fm.Set(P["Shelf Thickness"], DEFAULT_SHELF_THK_IN * IN)
        fm.Set(P["Bottom Shelf Elevation"], DEFAULT_BOTTOM_SHELF_IN * IN)

        fm.SetFormula(P["Shelf Spacing"], "(Height - Shelf Thickness - Bottom Shelf Elevation) / (Shelf Count - 1)")
        fm.SetFormula(P["Shelf 1 Bottom"], "Bottom Shelf Elevation")
        for i in range(2, 5):
            fm.SetFormula(P["Shelf %d Bottom" % i], "Bottom Shelf Elevation + %d * Shelf Spacing" % (i - 1))
        # When hidden, shelf 5 sits on shelf 4 so it never pokes above the posts.
        fm.SetFormula(P["Shelf 5 Bottom"], "Bottom Shelf Elevation + if(Shelf Count > 4, 4, 3) * Shelf Spacing")
        for i in range(1, 6):
            fm.SetFormula(P["Shelf %d Top" % i], "Shelf %d Bottom + Shelf Thickness" % i)
        fm.SetFormula(P["Show Shelf 5"], "Shelf Count > 4")

        mat_name = "Camshelving - Speckled Gray"
        mat = None
        for m in FilteredElementCollector(fdoc).OfClass(Material):
            if m.Name == mat_name:
                mat = m
        if mat is None:
            mat = fdoc.GetElement(Material.Create(fdoc, mat_name))
            mat.Color = Color(150, 152, 156)
        fm.Set(P["Material"], mat.Id)

        view = _plan_view(fdoc)
        cx = _center_plane(fdoc, "x")
        cy = _center_plane(fdoc, "y")
        L, D, ps = l0 * IN, d0 * IN, DEFAULT_POST_IN * IN

        left = _new_plane(fdoc, view, "Left", "x", -L / 2)
        right = _new_plane(fdoc, view, "Right", "x", L / 2)
        front = _new_plane(fdoc, view, "Front", "y", -D / 2)
        back = _new_plane(fdoc, view, "Back", "y", D / 2)
        left_in = _new_plane(fdoc, view, "Left Post", "x", -L / 2 + ps)
        right_in = _new_plane(fdoc, view, "Right Post", "x", L / 2 - ps)
        front_in = _new_plane(fdoc, view, "Front Post", "y", -D / 2 + ps)
        back_in = _new_plane(fdoc, view, "Back Post", "y", D / 2 - ps)
        fdoc.Regenerate()

        _dim(fdoc, view, [left, right], "x", -3.0, label=P["Length"])
        _dim(fdoc, view, [left, cx, right], "x", -3.5, equal=True)
        _dim(fdoc, view, [front, back], "y", -5.0, label=P["Depth"])
        _dim(fdoc, view, [front, cy, back], "y", -5.5, equal=True)
        _dim(fdoc, view, [left, left_in], "x", 3.0, label=P["Post Size"])
        _dim(fdoc, view, [right_in, right], "x", 3.0, label=P["Post Size"])
        _dim(fdoc, view, [front, front_in], "y", 5.0, label=P["Post Size"])
        _dim(fdoc, view, [back_in, back], "y", 5.0, label=P["Post Size"])
        fdoc.Regenerate()

        planes = {
            "x": [(left, -L / 2), (right, L / 2), (left_in, -L / 2 + ps), (right_in, L / 2 - ps)],
            "y": [(front, -D / 2), (back, D / 2), (front_in, -D / 2 + ps), (back_in, D / 2 - ps)],
        }

        level = FilteredElementCollector(fdoc).OfClass(Level).FirstElement()
        sp = SketchPlane.Create(fdoc, level.GetPlaneReference())

        def assoc(elem, bip, param):
            fm.AssociateElementParameterToFamilyParameter(elem.get_Parameter(bip), param)

        # Posts
        for (x0, x1) in ((-L / 2, -L / 2 + ps), (L / 2 - ps, L / 2)):
            for (y0, y1) in ((-D / 2, -D / 2 + ps), (D / 2 - ps, D / 2)):
                post = fdoc.FamilyCreate.NewExtrusion(True, _rect_profile(x0, y0, x1, y1), sp, h0 * IN)
                fdoc.Regenerate()
                _lock_faces(fdoc, view, post, planes)
                assoc(post, BuiltInParameter.EXTRUSION_END_PARAM, P["Height"])
                assoc(post, BuiltInParameter.MATERIAL_ID_PARAM, P["Material"])

        # Shelf plates
        for i in range(1, 6):
            plate = fdoc.FamilyCreate.NewExtrusion(True, _rect_profile(-L / 2, -D / 2, L / 2, D / 2), sp, 0.1)
            fdoc.Regenerate()
            _lock_faces(fdoc, view, plate, planes)
            assoc(plate, BuiltInParameter.EXTRUSION_END_PARAM, P["Shelf %d Top" % i])
            assoc(plate, BuiltInParameter.EXTRUSION_START_PARAM, P["Shelf %d Bottom" % i])
            assoc(plate, BuiltInParameter.MATERIAL_ID_PARAM, P["Material"])
            if i == 5:
                assoc(plate, BuiltInParameter.IS_VISIBLE_PARAM, P["Show Shelf 5"])
        fdoc.Regenerate()

        # Remaining seed types
        for d, l, h, c in SEED_TYPES[1:]:
            fm.NewType(model_number(d, l, h, c))
            _apply_type_values(fm, P, d, l, h, c)
            fdoc.Regenerate()
        t.Commit()
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        fdoc.Close(False)
        raise
    return fdoc


class _OverwriteLoadOptions(IFamilyLoadOptions):
    def OnFamilyFound(self, familyInUse, overwriteParameterValues):
        overwriteParameterValues.Value = True
        return True

    def OnSharedFamilyFound(self, sharedFamily, familyInUse, source, overwriteParameterValues):
        overwriteParameterValues.Value = True
        return True


def find_loaded_family(doc):
    return find_family_named(doc, FAMILY_NAME)


def find_family_named(doc, name):
    for fam in FilteredElementCollector(doc).OfClass(Family):
        if fam.Name == name:
            return fam
    return None


def ensure_family(doc, app, resources_dir):
    """Return the shelving Family in doc: already loaded, loaded from resources_dir,
    or built from scratch (and saved to resources_dir when possible).

    Must run outside any open transaction on doc. Returns (family, how).
    """
    return ensure_built_family(doc, app, resources_dir, FAMILY_NAME, build_family_document)


def ensure_built_family(doc, app, resources_dir, family_name, build_fn):
    """Generic: family_name loaded in doc, else loaded from resources_dir/<name>.rfa, else built with
    build_fn(app) (and saved to resources_dir when possible). Outside any transaction. (family, how)."""
    fam = find_family_named(doc, family_name)
    if fam is not None:
        return fam, "loaded"
    rfa_path = os.path.join(resources_dir, family_name + ".rfa") if resources_dir else None
    if rfa_path and os.path.isfile(rfa_path):
        t = Transaction(doc, "Load " + family_name)
        t.Start()
        try:
            doc.LoadFamily(rfa_path)
            t.Commit()
        except Exception:
            if t.GetStatus() == TransactionStatus.Started:
                t.RollBack()
        fam = find_family_named(doc, family_name)
        if fam is not None:
            return fam, "from _Resources"

    fdoc = build_fn(app)
    how = "built"
    try:
        if rfa_path:
            try:
                opts = SaveAsOptions()
                opts.OverwriteExistingFile = True
                fdoc.SaveAs(rfa_path, opts)
                how = "built and saved to _Resources"
            except Exception:
                how = "built (not saved)"
        title = os.path.splitext(fdoc.Title)[0]
        fdoc.LoadFamily(doc, _OverwriteLoadOptions())
    finally:
        fdoc.Close(False)
    fam = find_family_named(doc, family_name)
    if fam is None:
        # An unsaved family loads under its document title (Family1...); rename it.
        for f in FilteredElementCollector(doc).OfClass(Family):
            if f.Name == title:
                t = Transaction(doc, "Name " + family_name)
                t.Start()
                f.Name = family_name
                t.Commit()
                fam = f
                break
    if fam is None:
        raise Exception(family_name + " did not load")
    return fam, how


def _type_name(sym):
    p = sym.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
    if p is not None and p.HasValue:
        return p.AsString()
    return getattr(sym, "Name", "")


def get_or_create_type(doc, family, depth_in, length_in, height_in, code):
    """FamilySymbol for one Cambro size, duplicated from any type in the family.
    Must run inside a transaction on doc."""
    name = model_number(depth_in, length_in, height_in, code)
    base = None
    for sid in family.GetFamilySymbolIds():
        sym = doc.GetElement(sid)
        if sym is None:
            continue
        if _type_name(sym) == name:
            return sym
        base = base or sym
    if base is None:
        return None
    sym = base.Duplicate(name)
    for pname, val in (("Length", length_in * IN), ("Depth", depth_in * IN), ("Height", height_in * IN)):
        p = sym.LookupParameter(pname)
        if p is not None and not p.IsReadOnly:
            p.Set(val)
    p = sym.LookupParameter("Shelf Count")
    if p is not None and not p.IsReadOnly:
        p.Set(shelf_count_for(code))
    for bip, val in (
        (BuiltInParameter.ALL_MODEL_MODEL, name),
        (BuiltInParameter.ALL_MODEL_DESCRIPTION, "Camshelving Premium starter unit, {0}\" D x {1}\" L x {2}\" H, {3}".format(
            depth_in, length_in, height_in, shelf_label_for(code))),
    ):
        p = sym.get_Parameter(bip)
        if p is not None and not p.IsReadOnly:
            p.Set(val)
    return sym
