# -*- coding: utf-8 -*-
"""Liquid-line accessories of a walk-in's refrigerant lines, built when the project has none: the filter-drier, the
sight glass and the liquid solenoid valve. Each is a plain generic pipe accessory, a body along the family's X axis
with a pipe connector on each end; its Nominal Radius follows the pipe it is placed on. (Revit / IronPython.)

Flow order from the condensing unit: filter-drier, sight glass, solenoid valve (then the unit cooler's expansion
valve, part of the unit cooler)."""
from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    Category,
    CurveArrArray,
    CurveArray,
    GroupTypeId,
    Line,
    Plane,
    SketchPlane,
    SpecTypeId,
    Transaction,
    TransactionStatus,
    XYZ,
)
from Autodesk.Revit.DB import ConnectorElement
from Autodesk.Revit.DB.Plumbing import PipeSystemType

from walkincooler import camshelving_family as _cf

IN = 1.0 / 12.0
DRIER_FAMILY = "ODI - Filter Drier"
SIGHT_FAMILY = "ODI - Sight Glass"
SOLENOID_FAMILY = "ODI - Liquid Solenoid Valve"
GAP_IN = 3.0                    # straight pipe between two accessories
START_IN = 12.0                 # from the end of the run toward the condensing unit to the first one

# name: (type name, length, body width, body height in inches, colour), in flow order
ACCESSORIES = (
    (DRIER_FAMILY, u"Filter-drier, typical", 6.0, 2.0, 2.0, (70, 110, 170)),
    (SIGHT_FAMILY, u"Sight glass with moisture indicator, typical", 3.0, 1.25, 1.25, (90, 170, 90)),
    (SOLENOID_FAMILY, u"Liquid solenoid valve, normally closed, typical", 3.5, 2.0, 3.0, (170, 90, 60)),
)


def run_length_in():
    """Pipe the three take, with their gaps, from the first one's start."""
    return sum(a[2] for a in ACCESSORIES) + GAP_IN * (len(ACCESSORIES) - 1)


def _profile_yz(x, w, h):
    pts = [XYZ(x, -w / 2, -h / 2), XYZ(x, w / 2, -h / 2), XYZ(x, w / 2, h / 2), XYZ(x, -w / 2, h / 2)]
    arr = CurveArray()
    for i in range(4):
        arr.Append(Line.CreateBound(pts[i], pts[(i + 1) % 4]))
    prof = CurveArrArray()
    prof.Append(arr)
    return prof


def _builder(spec):
    name, type_name, length, w, h, rgb = spec

    def build(app):
        template = _cf.find_template(app)
        if not template:
            raise Exception("Generic Model family template not found under {0}".format(app.FamilyTemplatePath))
        fdoc = app.NewFamilyDocument(template)
        t = Transaction(fdoc, "Build " + name)
        t.Start()
        try:
            fam = fdoc.OwnerFamily
            fam.FamilyCategory = Category.GetCategory(fdoc, BuiltInCategory.OST_PipeAccessory)
            fm = fdoc.FamilyManager
            fm.NewType(type_name)
            radius = fm.AddParameter("Nominal Radius", GroupTypeId.Geometry, SpecTypeId.Length, True)
            dia = fm.AddParameter("Nominal Diameter", GroupTypeId.Geometry, SpecTypeId.Length, True)
            fm.Set(radius, 0.1875 * IN)
            fm.SetFormula(dia, "Nominal Radius * 2")
            L = length * IN
            sp = SketchPlane.Create(fdoc, Plane.CreateByNormalAndOrigin(XYZ.BasisX, XYZ(-L / 2, 0.0, 0.0)))
            body = fdoc.FamilyCreate.NewExtrusion(True, _profile_yz(-L / 2, w * IN, h * IN), sp, L)
            from walkincooler.equipment_family import _material, face_with_normal
            body.get_Parameter(BuiltInParameter.MATERIAL_ID_PARAM).Set(_material(fdoc, name, rgb).Id)
            fdoc.Regenerate()
            for normal in (XYZ(-1.0, 0.0, 0.0), XYZ(1.0, 0.0, 0.0)):
                con = ConnectorElement.CreatePipeConnector(fdoc, PipeSystemType.Global,
                                                           face_with_normal(body, normal).Reference)
                done = False                    # a round connector sizes by radius or by diameter (as in dwvfit)
                for bip, fp in ((BuiltInParameter.CONNECTOR_RADIUS, radius), (BuiltInParameter.CONNECTOR_DIAMETER, dia)):
                    cp = con.get_Parameter(bip)
                    if done or cp is None:
                        continue
                    try:
                        fm.AssociateElementParameterToFamilyParameter(cp, fp)
                        done = True
                    except Exception:
                        pass
                if not done:
                    raise Exception("the connector size could not be tied to the nominal size")
            t.Commit()
        except Exception:
            if t.GetStatus() == TransactionStatus.Started:
                t.RollBack()
            fdoc.Close(False)
            raise
        return fdoc
    return build


def ensure(doc, app, resources_dir):
    """The three families loaded in doc: from _Resources, else built (outside any transaction). Returns notes."""
    notes = []
    for spec in ACCESSORIES:
        try:
            _cf.ensure_built_family(doc, app, resources_dir, spec[0], _builder(spec))
        except Exception as ex:
            notes.append(u"{0} not built ({1})".format(spec[0], ex))
    return notes
