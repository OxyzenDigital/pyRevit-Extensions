# -*- coding: utf-8 -*-
"""Read-only, preliminary checks of modeled restroom power circuits."""

from adarestroom import rules as R


def _device_check(record, ok, text, severity="fail"):
    result = R.Check(ok, "Power", text, severity, keys=(record["key"],))
    result.element_id = record.get("element_id")
    return result


def checks(records):
    """Report modeled circuit state without claiming electrical design or code compliance."""
    out = []
    kinds = set()
    for record in records:
        kinds.add(record["kind"])
        name = record["name"]
        if record.get("error"):
            out.append(_device_check(record, False, u"{0}: circuit data could not be read: {1}".format(
                name, record["error"]), "warn"))
            continue
        circuits = record["circuits"]
        if not circuits:
            out.append(_device_check(record, False, u"{0}: no power circuit found; verify the family and wiring."
                                     .format(name), "warn"))
            continue
        for circuit in circuits:
            label = circuit["number"] or u"unnumbered circuit"
            if not circuit["panel"]:
                out.append(_device_check(record, False, u"{0}: {1} has no assigned panel.".format(name, label)))
            if circuit["rating"] <= 0 or circuit["current"] <= 0:
                out.append(_device_check(record, False, u"{0}: {1} has no usable modeled rating or load; "
                                         u"verify circuit sizing.".format(name, label), "warn"))
            elif circuit["current"] > circuit["rating"] + 1e-6:
                out.append(_device_check(record, False, u"{0}: {1} modeled current {2:.1f} A exceeds its {3:.1f} A "
                                         u"rating.".format(name, label, circuit["current"], circuit["rating"])))
            elif circuit["panel"]:
                out.append(_device_check(record, True, u"{0}: {1} modeled current {2:.1f} A / {3:.1f} A; "
                                         u"design requires further review.".format(
                                             name, label, circuit["current"], circuit["rating"])))
    for kind, label in (("receptacle", u"receptacle"), ("light", u"light"), ("fan", u"exhaust fan")):
        if kind not in kinds:
            out.append(R.Check(False, "Power", u"No {0} recognized in the host room; check equipment, naming and "
                               u"linked models.".format(label), "warn"))
    out.append(R.Check(False, "Power", u"Preliminary modeled-circuit check only: verify equipment loads, GFCI, "
                       u"wiring, protection and applicable electrical code; circuits are not created.", "warn"))
    return out


def room_checks(doc, room):
    from Autodesk.Revit.DB import (BoundingBoxIntersectsFilter, BuiltInCategory, ElementMulticategoryFilter,
                                   FamilyInstance, FilteredElementCollector, Outline, XYZ)
    from Autodesk.Revit.DB.Electrical import ElectricalSystemType
    from System.Collections.Generic import List
    from adarestroom import builder as B
    from adarestroom import track as TR

    box = room.get_BoundingBox(None)
    if box is None:
        raise ValueError(u"The room has no bounding box; electrical equipment cannot be checked.")
    cats = List[BuiltInCategory]([BuiltInCategory.OST_ElectricalFixtures, BuiltInCategory.OST_LightingFixtures,
                                 BuiltInCategory.OST_MechanicalEquipment, BuiltInCategory.OST_SpecialityEquipment])
    outline = Outline(XYZ(box.Min.X - 0.25, box.Min.Y - 0.25, box.Min.Z - 0.25),
                      XYZ(box.Max.X + 0.25, box.Max.Y + 0.25, box.Max.Z + 0.25))
    phase = TR.phase_of(room)
    records = []
    elements = (FilteredElementCollector(doc).OfClass(FamilyInstance)
                .WherePasses(ElementMulticategoryFilter(cats)).WherePasses(BoundingBoxIntersectsFilter(outline)))
    for elem in elements:
        if elem.SuperComponent is not None or not TR.stands(elem, phase):
            continue
        sym = elem.Symbol
        name = u"{0}: {1}".format(sym.FamilyName, B.elem_name(sym))
        category = B.eid_val(elem.Category.Id)
        lower = name.lower()
        if category == int(BuiltInCategory.OST_LightingFixtures):
            kind = "light"
        elif category == int(BuiltInCategory.OST_ElectricalFixtures) and any(
                word in lower for word in ("receptacle", "outlet", "duplex", "gfci")):
            kind = "receptacle"
        elif category == int(BuiltInCategory.OST_MechanicalEquipment) and any(
                word in lower for word in ("exhaust", "ventilator", "fan")):
            kind = "fan"
        elif category == int(BuiltInCategory.OST_MechanicalEquipment) and any(
                word in lower for word in ("water heater", "waterheater")):
            kind = "heater"
        elif category == int(BuiltInCategory.OST_SpecialityEquipment) and "dryer" in lower:
            kind = "dryer"
        else:
            continue
        eb = elem.get_BoundingBox(None)
        if eb is None:
            records.append({"kind": kind, "name": name, "key": name, "element_id": B.eid_val(elem.Id),
                            "error": u"element has no bounding box", "circuits": []})
            continue
        point = XYZ((eb.Min.X + eb.Max.X) / 2.0, (eb.Min.Y + eb.Max.Y) / 2.0,
                    (box.Min.Z + box.Max.Z) / 2.0)
        if not room.IsPointInRoom(point):
            continue
        record = {"kind": kind, "name": name, "key": name, "element_id": B.eid_val(elem.Id), "circuits": []}
        try:
            model = elem.MEPModel
            if model is not None:
                for system in model.GetElectricalSystems():
                    if system.SystemType == ElectricalSystemType.PowerCircuit:
                        number = system.CircuitNumber or u""
                        if system.PanelName:
                            number = u"{0} / {1}".format(system.PanelName, number or u"unnumbered")
                        record["circuits"].append({"number": number, "panel": system.BaseEquipment is not None,
                                                   "rating": system.Rating, "current": system.ApparentCurrent})
        except Exception as ex:
            record["error"] = u"{0}".format(ex)
        records.append(record)
    return checks(records)
