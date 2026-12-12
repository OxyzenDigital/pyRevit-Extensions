# -*- coding: utf-8 -*-
"""Small wall devices of a walk-in cooler, built when the project has none: the ambient thermometer inside by the door
and the light switch with a pilot light outside. Each is a plain box that stands against a wall: the family's y = 0 is
the wall face and +y points away from the wall, its origin is the middle of the box's height.

The safety devices are built the same way: the high-temperature alarm outside above the switch, and for a freezer the
lighted alarm button inside by the door and the heated pressure-relief port high on the panel; one emergency light
inside over the way out. The alarm, the port heater and the emergency light have a 120 V power connector."""
SAFETY = ("ALARM", "BUTTON", "RELIEF_PORT", "EMERGENCY_LIGHT")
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
ALARM_FAMILY = "ODI - Cooler Temperature Alarm"
BUTTON_FAMILY = "ODI - Freezer Alarm Button"
RELIEF_FAMILY = "ODI - Pressure Relief Port"
EMERGENCY_FAMILY = "ODI - Emergency Light"
ALARM_AFF_FT = 5.5              # above the switch
BUTTON_AFF_FT = 4.0             # inside beside the door, 48 in
EMERGENCY_BELOW_CEILING_FT = 0.75
RELIEF_BELOW_CEILING_FT = 1.25
THERMOMETER_AFF_FT = 5.0        # read standing, above the shelving's top shelf line of sight
SWITCH_AFF_FT = 4.0

# name: (category, type name, width, depth, height in inches, colour[, (VA, volts): a 1-pole power connector])
DEVICES = {
    ALARM_FAMILY: (BuiltInCategory.OST_SecurityDevices, u"High-temperature alarm, remote contact, 120 V", 6.0, 2.0,
                   4.0, (230, 140, 30), (10.0, 120.0)),
    BUTTON_FAMILY: (BuiltInCategory.OST_SecurityDevices, u"Lighted alarm button, low voltage to the alarm", 3.0, 1.5,
                    4.5, (220, 40, 40)),
    RELIEF_FAMILY: (BuiltInCategory.OST_MechanicalEquipment, u"Heated pressure-relief port, 120 V", 6.0, 3.0, 6.0,
                    (150, 150, 160), (40.0, 120.0)),
    EMERGENCY_FAMILY: (BuiltInCategory.OST_LightingFixtures, u"Emergency light, battery, 120 V", 10.0, 3.0, 4.0,
                       (250, 250, 250), (5.0, 120.0)),
    THERMOMETER_FAMILY: (BuiltInCategory.OST_SpecialityEquipment, u"Dial 2 in, -40 to 60 F", 3.0, 1.5, 3.0,
                         (240, 240, 240)),
    SWITCH_FAMILY: (BuiltInCategory.OST_LightingDevices, u"Pilot light, wet location cover", 3.0, 1.0, 5.0,
                    (200, 60, 50)),
}


def _builder(name):
    cat, type_name, w, d, h, rgb = DEVICES[name][:6]
    power = DEVICES[name][6] if len(DEVICES[name]) > 6 else None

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
            if power:                           # on its back face, against the wall
                from Autodesk.Revit.DB import XYZ
                from walkincooler import equipment_family as EF
                fm = fdoc.FamilyManager
                P = EF.add_power_parameters(fm)
                EF.set_power(fm, P, power[0], power[1], 1)
                fdoc.Regenerate()
                EF.add_power_connector(fdoc, fm, EF.face_with_normal(body, XYZ(0.0, -1.0, 0.0)), P)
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
