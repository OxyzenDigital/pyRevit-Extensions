# -*- coding: utf-8 -*-
"""Generated DWV pipe fittings (Revit family documents), shared by the ODI tools that build drainage: ADA Restroom
and Commercial Kitchen.

ODI - Wye - DWV : 45 degree wye (Part Type Wye). Run along X: inlet C1 at -Length 1, outlet C2 at
+Length 2; branch C3 at 45 degrees back toward the inlet side (+Y), so flow from the branch enters in the
direction of flow (IPC 706.3: wye / combination wye and 1/8 bend for horizontal-to-horizontal and
vertical-to-horizontal changes of direction).

Body: round run (extrusion along X, diameter labelled) + round branch (revolution in the plan view,
radius labelled); all lengths follow Nominal Diameter, so the fitting fits every pipe size. Run connector
sizes follow Nominal Diameter; the branch connector follows its own Branch Diameter (a reducing wye,
e.g. 3" x 2"). The fitting is placed by the DWV builder, which sets both.
"""

import math
import os

from Autodesk.Revit.DB import (
    Arc, BuiltInCategory, BuiltInParameter, Category, ConnectorElement, CurveArray, CurveArrArray, ElementTransformUtils,
    FilteredElementCollector, GroupTypeId, Line, Options, PartType, PlanarFace, Plane, ReferenceArray,
    SketchPlane, Solid, SpecTypeId, Transaction, TransactionStatus, View, ViewPlan, ViewType,
    XYZ,
)

from odishared import famkit as FK

IN = 1.0 / 12.0
WYE_NAME = "ODI - Wye - DWV"
FITTING_VERSION = "2"
C45 = math.cos(math.radians(45.0))


def _view(fdoc, direction):
    for v in FilteredElementCollector(fdoc).OfClass(View):
        if v.IsTemplate:
            continue
        d = v.ViewDirection
        if d.IsAlmostEqualTo(direction):
            if direction.IsAlmostEqualTo(XYZ.BasisZ) and not (isinstance(v, ViewPlan) and v.ViewType == ViewType.FloorPlan):
                continue
            return v
    return None


def _plane(fdoc, view, a, b, name):
    rp = fdoc.FamilyCreate.NewReferencePlane(a, b, XYZ.BasisZ, view)
    rp.Name = name
    return rp


def _end_face(elem, normal):
    opt = Options()
    opt.ComputeReferences = True
    for g in elem.get_Geometry(opt):
        if isinstance(g, Solid) and g.Volume > 1e-9:
            for f in g.Faces:
                if isinstance(f, PlanarFace) and f.FaceNormal.IsAlmostEqualTo(normal, 1e-4):
                    return f
    return None


def build_wye_document(app, template_path=None):
    template_path = template_path or FK.find_template(app)
    if not template_path:
        raise Exception("Generic Model family template not found under {0}".format(app.FamilyTemplatePath))
    fdoc = app.NewFamilyDocument(template_path)
    t = Transaction(fdoc, "Build " + WYE_NAME)
    try:
        t.Start()
        fam = fdoc.OwnerFamily
        fam.FamilyCategory = Category.GetCategory(fdoc, BuiltInCategory.OST_PipeFitting)
        fdoc.Regenerate()
        pt = fam.get_Parameter(BuiltInParameter.FAMILY_CONTENT_PART_TYPE)
        pt.Set(int(PartType.Wye))
        fm = fdoc.FamilyManager
        if fm.CurrentType is None:
            fm.NewType("Standard")

        def lp(name, inst=True):
            return fm.AddParameter(name, GroupTypeId.Geometry, SpecTypeId.Length, inst)

        nr = lp("Nominal Radius")
        nd = lp("Nominal Diameter")
        od = lp("Fitting Outside Diameter")
        orad = lp("Fitting Outside Radius")
        l1 = lp("Length 1")
        l1n = lp("Length 1 Neg")
        l2 = lp("Length 2")
        l3 = lp("Length 3")
        bd = lp("Branch Diameter")
        bor = lp("Branch Outside Radius")
        ang = fm.AddParameter("Angle", GroupTypeId.Geometry, SpecTypeId.Angle, True)
        ver = fm.AddParameter(FK.VERSION_PARAM, GroupTypeId.Data, SpecTypeId.String.Text, False)
        fm.Set(nr, 1.5 * IN)
        fm.Set(bd, 3.0 * IN)
        fm.Set(ang, math.radians(45.0))
        fm.Set(ver, FITTING_VERSION)
        fm.SetFormula(nd, "Nominal Radius * 2")
        fm.SetFormula(od, "Nominal Diameter * 1.15 + 0.25\"")
        fm.SetFormula(orad, "Fitting Outside Diameter / 2")
        fm.SetFormula(bor, "Branch Diameter * 0.575 + 0.125\"")
        # Lengths follow typical DWV wye laying lengths (centre to socket bottom ~ 1.1 x ND on the run).
        fm.SetFormula(l1, "Nominal Diameter * 1.1 + 0.5\"")
        fm.SetFormula(l1n, "-Length 1")
        fm.SetFormula(l2, "Nominal Diameter * 0.6 + 0.5\"")
        fm.SetFormula(l3, "Nominal Diameter * 1.3 + 0.5\"")
        for bip, val in ((BuiltInParameter.ALL_MODEL_DESCRIPTION, "45 deg wye, DWV (generated)"),
                         (BuiltInParameter.ALL_MODEL_MANUFACTURER, FK.GENERATED_MAKER)):
            try:
                fm.Set(fm.get_Parameter(bip), val)
            except Exception:
                pass
        fdoc.Regenerate()

        plan = _view(fdoc, XYZ.BasisZ)
        side = _view(fdoc, XYZ.BasisX) or _view(fdoc, XYZ.BasisX.Negate())
        R0 = 1.15 * 1.5 * IN + 0.125 * IN
        L1, L2, L3 = 3.8 * IN, 2.3 * IN, 4.4 * IN

        # Run: extrusion along X, circle in the YZ plane, diameter labelled; ends on Length 1 / Length 2.
        sp_x = SketchPlane.Create(fdoc, Plane.CreateByNormalAndOrigin(XYZ.BasisX, XYZ.Zero))
        run = fdoc.FamilyCreate.NewExtrusion(True, FK.profile(FK.circle_loop(XYZ.Zero, R0, XYZ.BasisY, XYZ.BasisZ)),
                                             sp_x, L2)
        fdoc.Regenerate()
        arc = [c for ca in run.Sketch.Profile for c in ca if isinstance(c, Arc)][0]
        dd = fdoc.FamilyCreate.NewDiameterDimension(side, arc.Reference, XYZ(0.0, 0.3, 0.3))
        dd.FamilyLabel = od
        fm.AssociateElementParameterToFamilyParameter(run.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM), l2)
        fm.AssociateElementParameterToFamilyParameter(run.get_Parameter(BuiltInParameter.EXTRUSION_START_PARAM), l1n)
        fdoc.Regenerate()

        # Branch: revolution in the plan, axis at 45 deg toward (-X, +Y), end cap locked to a plane at Length 3.
        d = XYZ(-C45, C45, 0.0)
        n = XYZ(-C45, -C45, 0.0)                     # in-plane normal to the branch axis
        base = _plane(fdoc, plan, XYZ.Zero.Add(n.Multiply(-1.0)), XYZ.Zero.Add(n.Multiply(1.0)), "Branch Base")
        endp = _plane(fdoc, plan, d.Multiply(L3).Add(n.Multiply(-1.0)), d.Multiply(L3).Add(n.Multiply(1.0)),
                      "Branch End")
        axp = _plane(fdoc, plan, d.Multiply(-1.0), d.Multiply(1.0), "Branch Axis")
        fdoc.Regenerate()
        base.Pinned = True
        axp.Pinned = True
        refs = ReferenceArray()
        refs.Append(base.GetReference())
        refs.Append(endp.GetReference())
        dl = fdoc.FamilyCreate.NewDimension(plan, Line.CreateBound(n.Multiply(0.6), n.Multiply(0.6).Add(d.Multiply(L3))),
                                            refs)
        dl.FamilyLabel = l3
        fdoc.Regenerate()

        p0 = XYZ.Zero
        p1 = d.Multiply(L3)
        q = XYZ(C45, C45, 0.0).Multiply(R0)          # radius side (perpendicular in plan)
        prof = CurveArray()
        prof.Append(Line.CreateBound(p0, p1))
        prof.Append(Line.CreateBound(p1, p1.Add(q)))
        prof.Append(Line.CreateBound(p1.Add(q), p0.Add(q)))
        prof.Append(Line.CreateBound(p0.Add(q), p0))
        loops = CurveArrArray()
        loops.Append(prof)
        sp_z = SketchPlane.Create(fdoc, Plane.CreateByNormalAndOrigin(XYZ.BasisZ, XYZ.Zero))
        axis = Line.CreateBound(p0, p1)
        br = fdoc.FamilyCreate.NewRevolution(True, loops, sp_z, axis, 0.0, 2.0 * math.pi)
        fdoc.Regenerate()
        # radius: dimension between the profile's axis edge and its parallel outer edge
        lines = [c for ca in br.Sketch.Profile for c in ca if isinstance(c, Line)]
        par = [c for c in lines if abs(abs(c.Direction.DotProduct(d)) - 1.0) < 1e-6]
        par.sort(key=lambda c: c.GetEndPoint(0).Add(c.GetEndPoint(1)).DotProduct(XYZ(C45, C45, 0.0)))
        # Hold the profile on the axis and at the base, so only the outer edge / end move.
        perp = [c for c in lines if abs(c.Direction.DotProduct(d)) < 1e-6]
        perp.sort(key=lambda c: c.GetEndPoint(0).Add(c.GetEndPoint(1)).DotProduct(d))
        for plane_ref, edge in ((axp.GetReference(), par[0]), (base.GetReference(), perp[0])):
            try:
                a = fdoc.FamilyCreate.NewAlignment(plan, plane_ref, edge.Reference)
                a.IsLocked = True
            except Exception:
                pass
        fdoc.Regenerate()
        refs = ReferenceArray()
        refs.Append(par[0].Reference)
        refs.Append(par[-1].Reference)
        mid = d.Multiply(L3 / 2.0)
        dr = fdoc.FamilyCreate.NewDimension(plan, Line.CreateBound(mid, mid.Add(XYZ(C45, C45, 0.0))), refs)
        dr.FamilyLabel = bor
        fdoc.Regenerate()
        cap = _end_face(br, d)
        al = fdoc.FamilyCreate.NewAlignment(plan, endp.GetReference(), cap.Reference)
        al.IsLocked = True
        fdoc.Regenerate()

        # Connectors on the end caps.
        from Autodesk.Revit.DB.Plumbing import PipeSystemType
        made = []
        for elem, normal, dia in ((run, XYZ.BasisX.Negate(), nd), (run, XYZ.BasisX, nd), (br, d, bd)):
            f = _end_face(elem, normal)
            ce = ConnectorElement.CreatePipeConnector(fdoc, PipeSystemType.Fitting, f.Reference)
            done = False
            pairs = ((BuiltInParameter.CONNECTOR_DIAMETER, dia),) if dia is bd else                 ((BuiltInParameter.CONNECTOR_RADIUS, nr), (BuiltInParameter.CONNECTOR_DIAMETER, nd))
            for bip, fp in pairs:
                p = ce.get_Parameter(bip)
                if done or p is None:
                    continue
                try:
                    fm.AssociateElementParameterToFamilyParameter(p, fp)
                    done = True
                except Exception:
                    pass
            if not done:
                raise Exception("Wye connector size could not be tied to the nominal size")
            made.append(ce)
        try:
            fm.AssociateElementParameterToFamilyParameter(made[2].get_Parameter(BuiltInParameter.CONNECTOR_ANGLE), ang)
        except Exception:
            pass
        fdoc.Regenerate()
        t.Commit()
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        fdoc.Close(False)
        raise
    return fdoc


def _fam_status(doc, fam):
    sym = FK.first_symbol(doc, fam)
    if sym is None:
        return "user"
    mk = sym.get_Parameter(BuiltInParameter.ALL_MODEL_MANUFACTURER)
    if mk is None or (mk.AsString() or "") != FK.GENERATED_MAKER:
        return "user"
    p = sym.LookupParameter(FK.VERSION_PARAM)
    return "current" if (p is not None and p.AsString() == FITTING_VERSION) else "stale"


def ensure_wye(doc, app, resources_dir=None, template_path=None):
    """The ODI wye in doc: used as-is when current (or yours), else loaded from _Resources, else generated,
    saved there and loaded. Call outside a transaction. Returns (Family, how)."""
    from Autodesk.Revit.DB import SaveAsOptions
    fam = FK.find_family(doc, WYE_NAME)
    if fam is not None:
        st = _fam_status(doc, fam)
        if st != "stale":
            return fam, ("loaded" if st == "current" else "yours (project)")
    rfa = os.path.join(resources_dir, WYE_NAME + ".rfa") if resources_dir else None
    if rfa and os.path.isfile(rfa):
        FK.load_rfa(doc, rfa)
        fam = FK.find_family(doc, WYE_NAME)
        if fam is not None and _fam_status(doc, fam) != "stale":
            return fam, "from _Resources"
    fdoc = build_wye_document(app, template_path)
    how = "built"
    try:
        import tempfile
        target = rfa or os.path.join(tempfile.gettempdir(), WYE_NAME + ".rfa")
        try:
            if rfa and not os.path.isdir(resources_dir):
                os.makedirs(resources_dir)
            o = SaveAsOptions()
            o.OverwriteExistingFile = True
            fdoc.SaveAs(target, o)
            FK.remove_backups(os.path.dirname(target), WYE_NAME)
            if rfa:
                how = "built + saved to _Resources"
        except Exception:
            pass
        title = os.path.splitext(fdoc.Title)[0]
        fdoc.LoadFamily(doc, FK.OverwriteLoadOptions())
    finally:
        fdoc.Close(False)
    fam = FK.find_family(doc, WYE_NAME) or FK.find_family(doc, title)
    if fam is None:
        raise Exception(WYE_NAME + " did not load")
    if fam.Name != WYE_NAME:
        t = Transaction(doc, "Name " + WYE_NAME)
        t.Start()
        fam.Name = WYE_NAME
        t.Commit()
    return fam, how


def orient(doc, inst, origin, x, y):
    """(Inside a transaction.) Rotate inst about origin so its X / Y axes point along x / y (XYZ, orthonormal)."""
    z = x.CrossProduct(y)
    for _ in range(3):
        tr = inst.GetTransform()
        cb = (tr.BasisX, tr.BasisY, tr.BasisZ)
        db = (x, y, z)
        M = [[sum(_c(db[k], i) * _c(cb[k], j) for k in range(3)) for j in range(3)] for i in range(3)]
        tr_ = M[0][0] + M[1][1] + M[2][2]
        ang = math.acos(max(-1.0, min(1.0, (tr_ - 1.0) / 2.0)))
        if ang < 1e-7:
            return
        if abs(ang - math.pi) < 1e-4:
            ax = [math.sqrt(max(0.0, (M[i][i] + 1.0) / 2.0)) for i in range(3)]
            k = ax.index(max(ax))
            for i in range(3):
                if i != k:
                    ax[i] = math.copysign(ax[i], M[k][i] + M[i][k])
        else:
            s = 2.0 * math.sin(ang)
            ax = [(M[2][1] - M[1][2]) / s, (M[0][2] - M[2][0]) / s, (M[1][0] - M[0][1]) / s]
        axis = XYZ(ax[0], ax[1], ax[2]).Normalize()
        ElementTransformUtils.RotateElement(doc, inst.Id, Line.CreateBound(origin, origin.Add(axis)), ang)
        doc.Regenerate()


def _c(v, i):
    return (v.X, v.Y, v.Z)[i]
