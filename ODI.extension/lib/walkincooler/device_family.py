# -*- coding: utf-8 -*-
"""Small wall devices of a walk-in cooler, built when the project has none: the ambient thermometer inside by the door
and the light switch with a pilot light outside. Each is a plain box that stands against a wall: the family's y = 0 is
the wall face and +y points away from the wall, its origin is the middle of the box's height."""
from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    Category,
    FilteredElementCollector,
    Level,
    SketchPlane,
    Transaction,
    TransactionStatus,
)

from walkincooler import camshelving_family as _cf

IN = 1.0 / 12.0
THERMOMETER_FAMILY = "ODI - Cooler Thermometer"
SWITCH_FAMILY = "ODI - Cooler Light Switch"
THERMOMETER_AFF_FT = 5.0        # read standing, above the shelving's top shelf line of sight
SWITCH_AFF_FT = 4.0

# name: (category, type name, width, depth, height in inches, colour)
DEVICES = {
    THERMOMETER_FAMILY: (BuiltInCategory.OST_SpecialityEquipment, u"Dial 2 in, -40 to 60 F", 3.0, 1.5, 3.0,
                         (240, 240, 240)),
    SWITCH_FAMILY: (BuiltInCategory.OST_LightingDevices, u"Pilot light, wet location cover", 3.0, 1.0, 5.0,
                    (200, 60, 50)),
}


def _builder(name):
    cat, type_name, w, d, h, rgb = DEVICES[name]

    def build(app):
        template = _cf.find_template(app)
        if not template:
            raise Exception("Generic Model family template not found under {0}".format(app.FamilyTemplatePath))
        fdoc = app.NewFamilyDocument(template)
        t = Transaction(fdoc, "Build " + name)
        t.Start()
        try:
            fam = fdoc.OwnerFamily
            fam.FamilyCategory = Category.GetCategory(fdoc, cat)
            for bip, val in ((BuiltInParameter.FAMILY_WORK_PLANE_BASED, 0), (BuiltInParameter.FAMILY_ALWAYS_VERTICAL, 1)):
                try:
                    fam.get_Parameter(bip).Set(val)
                except Exception:
                    pass
            fdoc.FamilyManager.NewType(type_name)
            level = FilteredElementCollector(fdoc).OfClass(Level).FirstElement()
            sp = SketchPlane.Create(fdoc, level.GetPlaneReference())
            body = fdoc.FamilyCreate.NewExtrusion(True, _cf._rect_profile(-w * IN / 2, 0.0, w * IN / 2, d * IN), sp,
                                                  h * IN / 2)
            body.get_Parameter(BuiltInParameter.EXTRUSION_START_PARAM).Set(-h * IN / 2)
            from walkincooler.equipment_family import _material
            body.get_Parameter(BuiltInParameter.MATERIAL_ID_PARAM).Set(_material(fdoc, name, rgb).Id)
            t.Commit()
        except Exception:
            if t.GetStatus() == TransactionStatus.Started:
                t.RollBack()
            fdoc.Close(False)
            raise
        return fdoc
    return build


def ensure(doc, app, resources_dir, name):
    """The family loaded in doc: from _Resources, else built (outside any transaction). (family, how)."""
    return _cf.ensure_built_family(doc, app, resources_dir, name, _builder(name))
