# -*- coding: utf-8 -*-
"""Linear LED door light for walk-in cooler display-door mullions, built as a work-plane-based family.

Lighting Fixture category, work-plane based: the cooler tool hosts every light on one reference plane
against the inside face of the door mullions, so the lights stay on that plane and move with it.

Family geometry (family coordinates, before hosting):
    X  along the strip; the origin is the TOP end and the strip runs toward -X (Length)
    Y  across the strip (Width), centred on the origin
    Z  out of the host plane (Depth)
Placed with reference direction +Z (world up), a light inserted at the door head hangs down the
mullion from the head, centred on the mullion, standing proud of the plane by Depth.

One electrical power connector (120 V, 1 pole, 24 VA) on the back face, so the lights can be circuited.
Type names: "ODI Door LED 72in"; the tool picks the longest standard length that fits the door.
"""

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    Category,
    Color,
    FilteredElementCollector,
    GroupTypeId,
    Level,
    Material,
    Options,
    PlanarFace,
    SketchPlane,
    Solid,
    SpecTypeId,
    Transaction,
    TransactionStatus,
    UnitTypeId,
    UnitUtils,
)
from Autodesk.Revit.DB.Electrical import ElectricalSystemType

from walkincooler import camshelving_family as _cf

FAMILY_NAME = "ODI - Cooler Door Light"
IN = 1.0 / 12.0
LENGTHS_IN = (48, 60, 66, 72)
DEFAULT_LENGTH_IN = 60
WIDTH_IN = 1.0
DEPTH_IN = 1.25
CONNECTOR_VA = 24.0           # per strip, on the connector (the API can't link it to a type parameter); 72" strip
VOLTAGE = 120.0
HEAD_CLEARANCE_IN = 4.0       # the strip stops this far short of the door height, at most


def type_name(length_in):
    return "ODI Door LED {0}in".format(int(length_in))


def length_for_door(door_h_ft):
    """Longest standard strip that fits the door opening (door height less the head clearance)."""
    room = door_h_ft * 12.0 - HEAD_CLEARANCE_IN
    fits = [l for l in LENGTHS_IN if l <= room + 1e-6]
    return float(max(fits) if fits else min(LENGTHS_IN))


def _internal(value, unit):
    return UnitUtils.ConvertToInternalUnits(value, unit)


def _back_face(elem):
    """The extrusion face lying on the host plane (normal -Z), with a reference."""
    opt = Options()
    opt.ComputeReferences = True
    for g in elem.get_Geometry(opt):
        if isinstance(g, Solid) and g.Volume > 1e-9:
            for f in g.Faces:
                if isinstance(f, PlanarFace) and f.FaceNormal.Z < -0.99 and f.Reference is not None:
                    return f
    return None


def _apply_type(fm, P, length_in):
    fm.Set(P["Length"], length_in * IN)
    _cf._set_text(fm, BuiltInParameter.ALL_MODEL_DESCRIPTION,
                  "LED door strip for walk-in cooler mullions, {0}\" long".format(int(length_in)))
    _cf._set_text(fm, BuiltInParameter.ALL_MODEL_MODEL, type_name(length_in))


def build_family_document(app, template_path=None):
    """Create the door-light family in memory; the caller saves / loads and closes it."""
    template_path = template_path or _cf.find_template(app)
    if not template_path:
        raise Exception("Generic Model family template not found under {0}".format(app.FamilyTemplatePath))
    fdoc = app.NewFamilyDocument(template_path)
    t = Transaction(fdoc, "Build Cooler Door Light")
    try:
        t.Start()
        fam = fdoc.OwnerFamily
        fam.FamilyCategory = Category.GetCategory(fdoc, BuiltInCategory.OST_LightingFixtures)
        for bip, val in ((BuiltInParameter.FAMILY_WORK_PLANE_BASED, 1),
                         (BuiltInParameter.FAMILY_ALWAYS_VERTICAL, 0)):
            try:
                fam.get_Parameter(bip).Set(val)
            except Exception:
                pass

        fm = fdoc.FamilyManager
        G = GroupTypeId
        P = {}
        P["Length"] = fm.AddParameter("Length", G.Geometry, SpecTypeId.Length, False)
        P["Width"] = fm.AddParameter("Width", G.Geometry, SpecTypeId.Length, False)
        P["Depth"] = fm.AddParameter("Depth", G.Geometry, SpecTypeId.Length, False)
        P["Material"] = fm.AddParameter("Lens Material", G.Materials, SpecTypeId.Reference.Material, False)

        fm.NewType(type_name(DEFAULT_LENGTH_IN))
        _apply_type(fm, P, DEFAULT_LENGTH_IN)
        fm.Set(P["Width"], WIDTH_IN * IN)
        fm.Set(P["Depth"], DEPTH_IN * IN)

        mat_name = "Door Light - LED Lens"
        mat = None
        for m in FilteredElementCollector(fdoc).OfClass(Material):
            if m.Name == mat_name:
                mat = m
        if mat is None:
            mat = fdoc.GetElement(Material.Create(fdoc, mat_name))
            mat.Color = Color(250, 248, 230)
        fm.Set(P["Material"], mat.Id)

        view = _cf._plan_view(fdoc)
        top = _cf._center_plane(fdoc, "x")          # x = 0: the top end of the strip
        cy = _cf._center_plane(fdoc, "y")
        L, W, D = DEFAULT_LENGTH_IN * IN, WIDTH_IN * IN, DEPTH_IN * IN
        bottom = _cf._new_plane(fdoc, view, "Bottom", "x", -L)
        side_a = _cf._new_plane(fdoc, view, "Side A", "y", -W / 2)
        side_b = _cf._new_plane(fdoc, view, "Side B", "y", W / 2)
        fdoc.Regenerate()
        _cf._dim(fdoc, view, [bottom, top], "x", -1.0, label=P["Length"])
        _cf._dim(fdoc, view, [side_a, side_b], "y", 1.0, label=P["Width"])
        _cf._dim(fdoc, view, [side_a, cy, side_b], "y", 1.5, equal=True)
        fdoc.Regenerate()

        level = FilteredElementCollector(fdoc).OfClass(Level).FirstElement()
        sp = SketchPlane.Create(fdoc, level.GetPlaneReference())
        body = fdoc.FamilyCreate.NewExtrusion(True, _cf._rect_profile(-L, -W / 2, 0.0, W / 2), sp, D)
        fdoc.Regenerate()
        _cf._lock_faces(fdoc, view, body, {
            "x": [(bottom, -L), (top, 0.0)],
            "y": [(side_a, -W / 2), (side_b, W / 2)],
        })
        fm.AssociateElementParameterToFamilyParameter(body.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM),
                                                      P["Depth"])
        fm.AssociateElementParameterToFamilyParameter(body.get_Parameter(BuiltInParameter.MATERIAL_ID_PARAM),
                                                      P["Material"])
        fdoc.Regenerate()

        face = _back_face(body)
        if face is not None:
            from Autodesk.Revit.DB import ConnectorElement
            con = ConnectorElement.CreateElectricalConnector(fdoc, ElectricalSystemType.PowerCircuit, face.Reference)
            for bip, val in ((BuiltInParameter.RBS_ELEC_APPARENT_LOAD, _internal(CONNECTOR_VA, UnitTypeId.VoltAmperes)),
                             (BuiltInParameter.RBS_ELEC_VOLTAGE, _internal(VOLTAGE, UnitTypeId.Volts)),
                             (BuiltInParameter.RBS_ELEC_NUMBER_OF_POLES, 1)):
                try:
                    con.get_Parameter(bip).Set(val)
                except Exception:
                    pass

        for length_in in LENGTHS_IN:
            if length_in == DEFAULT_LENGTH_IN:
                continue
            fm.NewType(type_name(length_in))
            _apply_type(fm, P, length_in)
            fdoc.Regenerate()
        t.Commit()
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        fdoc.Close(False)
        raise
    return fdoc


def find_loaded_family(doc):
    return _cf.find_family_named(doc, FAMILY_NAME)


def ensure_family(doc, app, resources_dir):
    """(family, how): loaded, from _Resources, or built. Outside any transaction on doc."""
    return _cf.ensure_built_family(doc, app, resources_dir, FAMILY_NAME, build_family_document)


def get_or_create_type(doc, family, length_in):
    """FamilySymbol for one strip length (duplicated from any type when missing). Inside a transaction."""
    name = type_name(length_in)
    base = None
    for sid in family.GetFamilySymbolIds():
        sym = doc.GetElement(sid)
        if sym is None:
            continue
        if _cf._type_name(sym) == name:
            return sym
        base = base or sym
    if base is None:
        return None
    sym = base.Duplicate(name)
    p = sym.LookupParameter("Length")
    if p is not None and not p.IsReadOnly:
        p.Set(length_in * IN)
    return sym
